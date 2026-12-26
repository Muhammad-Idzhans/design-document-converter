import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";
import { generateKeyPairSync, createSign } from "node:crypto";

const require = createRequire(import.meta.url);

// Mocked, unsigned tokens only; nothing here contacts Microsoft.
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", TEAMS_COLLECTION_ENABLED: "1", EXCHANGE_PROBE_TENANT_ID: tenant,
  EXCHANGE_PROBE_OPERATOR_ID: operator, NEXT_PUBLIC_AZURE_CLIENT_ID: client };
function load(overrides = {}, platform = "win32") {
  const source = ts.transpileModule(fs.readFileSync(new URL("../app/api/m365/teams/delegation.ts", import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const logs = [];
  const context = { exports: {}, Buffer, Date, AbortSignal, console: { warn: line => logs.push(line) },
    require: name => name === "../runtime" ? runtimeModule(context.process) : require(name),
    process: { env: { ...env, ...overrides }, platform } };
  vm.runInNewContext(source, context);
  return Object.assign(context.exports, { logs });
}
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const exp = Math.floor(Date.now() / 1000) + 600;
const claims = { tid: tenant, oid: operator, azp: client, exp, idtyp: "user", iss: `https://sts.windows.net/${tenant}/`,
  upn: "operator@example.invalid" };
const token = (extra, header = { alg: "RS256" }) => `${b64(header)}.${b64({ ...claims, ...extra })}.signature`;
const graph = (extra = {}) => token({ aud: "https://graph.microsoft.com", scp: "Organization.Read.All User.Read.All", ...extra });
const teams = (extra = {}) => token({ aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation", ...extra });

test("Teams token pair is accepted only for the approved operator, tenant, client, audiences and read scopes", () => {
  const { verifyTeamsDelegation, TEAMS_SCOPES } = load();
  assert.equal(verifyTeamsDelegation(graph(), teams(), tenant, tenant, operator), true);
  assert.equal(TEAMS_SCOPES.teams, "48ac35b8-9aa8-4d74-927d-1f4a14a0b239/user_impersonation");
  assert.equal(verifyTeamsDelegation(graph(), teams({ aud: "https://api.interfaces.records.teams.microsoft.com" }),
    tenant, tenant, operator), true);
});

test("Teams token pair fails closed for identity, audience, scope, expiry and format mismatches", () => {
  const { verifyTeamsDelegation } = load();
  const other = "44444444-4444-4444-4444-444444444444";
  const cases = {
    "graph other operator": [graph({ oid: other }), teams()],
    "teams other operator": [graph(), teams({ oid: other })],
    "teams other tenant": [graph(), teams({ tid: other })],
    "teams other client": [graph(), teams({ azp: other })],
    "swapped audiences": [teams(), graph()],
    "same token twice": [graph(), graph()],
    "graph missing Organization.Read.All": [graph({ scp: "User.Read.All" }), teams()],
    "graph write scope present": [graph({ scp: "Organization.Read.All Group.ReadWrite.All" }), teams()],
    "graph delete scope present": [graph({ scp: "Organization.Read.All Channel.Delete.All" }), teams()],
    "teams missing user_impersonation": [graph(), teams({ scp: "other" })],
    "teams expired": [graph(), teams({ exp: Math.floor(Date.now() / 1000) - 1 })],
    "application token": [graph(), teams({ idtyp: "app" })],
    "unsigned alg none": [graph(), token({ aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation" }, { alg: "none" })],
    "malformed": [graph(), "not-a-jwt"],
    "missing": [graph(), undefined],
    "oversized": [graph(), "a".repeat(16001)],
    "teams wrong issuer": [graph(), teams({ iss: "https://sts.windows.net/44444444-4444-4444-4444-444444444444/" })],
    "graph v2 issuer mismatch": [graph({ ver: "2.0" }), teams()],
    "teams not yet valid": [graph(), teams({ nbf: Math.floor(Date.now() / 1000) + 3600 })],
  };
  for (const [name, [g, t]] of Object.entries(cases)) {
    assert.equal(verifyTeamsDelegation(g, t, tenant, tenant, operator), false, name);
  }
  assert.equal(verifyTeamsDelegation(graph(), teams(), tenant, tenant, other), false, "selected operator header");
  assert.equal(verifyTeamsDelegation(graph(), teams(), tenant, other, operator), false, "selected tenant header");
  assert.equal(verifyTeamsDelegation(graph(), teams(), other, tenant, operator), false, "report tenant");
});

test("Teams token pair is refused outside the approved local development runtime", () => {
  for (const overrides of [{ NODE_ENV: "production" }, { NEXTAUTH_URL: "https://example.invalid" },
    { TEAMS_COLLECTION_ENABLED: "" }, { TEAMS_COLLECTION_ENABLED: undefined, NEXT_PUBLIC_TEAMS_COLLECTION: "1" },
    { EXCHANGE_PROBE_OPERATOR_ID: "" }, { NEXT_PUBLIC_AZURE_CLIENT_ID: "not-a-guid" }]) {
    assert.equal(load(overrides).verifyTeamsDelegation(graph(), teams(), tenant, tenant, operator), false,
      JSON.stringify(overrides));
  }
});

// Signed mocked Teams tokens: a locally generated RSA key stands in for Microsoft's published signing key.
const { publicKey, privateKey } = generateKeyPairSync("rsa", { modulusLength: 2048 });
const jwk = { ...publicKey.export({ format: "jwk" }), kid: "synthetic-kid", use: "sig" };
function signed(extra = {}, header = { alg: "RS256", kid: "synthetic-kid", typ: "JWT" }, key = privateKey) {
  const body = `${b64(header)}.${b64({ ...claims, aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation", ...extra })}`;
  return `${body}.${createSign("RSA-SHA256").update(body).sign(key).toString("base64url")}`;
}
function microsoft({ keys = [jwk], graphStatus = 200, organizations = [{ id: tenant }],
  me = { id: operator, userPrincipalName: "operator@example.invalid" }, meStatus = 200 } = {}) {
  const calls = [];
  const fetch = async (url, init) => {
    calls.push({ url, authorization: init.headers.Authorization, redirect: init.redirect });
    if (url === `https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`) return Response.json({ keys });
    if (url === "https://graph.microsoft.com/v1.0/organization?$select=id") {
      return graphStatus === 200 ? Response.json({ value: organizations }) : new Response("{}", { status: graphStatus });
    }
    if (url === "https://graph.microsoft.com/v1.0/me?$select=id,userPrincipalName") {
      return meStatus === 200 ? Response.json(me) : new Response("{}", { status: meStatus });
    }
    return new Response("{}", { status: 404 });
  };
  return { fetch, calls };
}

test("Graph validates its own token and supplies the operator; the Teams token awaits service-side validation", async () => {
  const { authenticateTeamsDelegation, logs } = load();
  const service = microsoft({ me: { id: operator.toUpperCase(), userPrincipalName: "Operator@Example.invalid" } });
  const identity = await authenticateTeamsDelegation(graph(), signed(), tenant, tenant, operator, service.fetch);
  assert.deepEqual({ ...identity }, { tenant, operator, upn: "Operator@Example.invalid" }, "Graph-validated values are returned");
  // No local signing-key fetch: local validation of this Microsoft-owned token is unsupported.
  assert.deepEqual(service.calls.map(call => call.url.split("?")[0]), [
    "https://graph.microsoft.com/v1.0/organization", "https://graph.microsoft.com/v1.0/me"]);
  assert.ok(service.calls.every(call => call.redirect === "error"));
  assert.ok(service.calls.every(call => call.authorization.startsWith("Bearer ")), "Graph validates its own token");
  assert.equal(JSON.parse(logs[0].replace("[teams-auth] ", "")).claims.teamsTokenServiceValidation, "pending");
});

test("Teams signature and header shape are not decided locally; they are left to the Teams service", async () => {
  const other = generateKeyPairSync("rsa", { modulusLength: 2048 }).privateKey;
  for (const [name, token] of [["other signing key", signed({}, undefined, other)], ["unknown kid", signed({}, { alg: "RS256", kid: "x" })],
    ["header nonce", signed({}, { alg: "RS256", kid: "synthetic-kid", nonce: "n" })]]) {
    const loaded = load();
    const service = microsoft();
    assert.ok(await loaded.authenticateTeamsDelegation(graph(), token, tenant, tenant, operator, service.fetch), name);
    assert.equal(service.calls.some(call => call.url.includes("discovery")), false, name);
    assert.equal(JSON.parse(loaded.logs[0].replace("[teams-auth] ", "")).claims.teamsTokenServiceValidation, "pending");
  }
  // alg "none" is still refused by the reject-only format check.
  const loaded = load();
  assert.equal(await loaded.authenticateTeamsDelegation(graph(), signed({}, { alg: "none" }), tenant, tenant, operator,
    microsoft().fetch), null);
});

test("authenticated Teams pair fails closed for claim, Graph and identity failures", async () => {
  const { authenticateTeamsDelegation } = load();
  const tampered = (() => { const [h, , sig] = signed().split("."); return `${h}.${b64({ ...claims, aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation", oid: "55555555-5555-5555-5555-555555555555" })}.${sig}`; })();
  const cases = {
    "tampered claims": [graph(), tampered, microsoft()],
    "Graph rejects token": [graph(), signed(), microsoft({ graphStatus: 401 })],
    "Graph denies": [graph(), signed(), microsoft({ graphStatus: 403 })],
    "Graph other organization": [graph(), signed(), microsoft({ organizations: [{ id: "44444444-4444-4444-4444-444444444444" }] })],
    "Graph several organizations": [graph(), signed(), microsoft({ organizations: [{ id: tenant }, { id: tenant }] })],
    "expired Teams token": [graph(), signed({ exp: Math.floor(Date.now() / 1000) - 5 }), microsoft()],
    "wrong tenant": [graph({ tid: "44444444-4444-4444-4444-444444444444" }), signed(), microsoft()],
    "wrong operator": [graph(), signed({ oid: "44444444-4444-4444-4444-444444444444" }), microsoft()],
    "missing UPN": [graph(), signed({ upn: undefined, unique_name: undefined }), microsoft()],
    "Graph token belongs to another user": [graph(), signed(), microsoft({ me: { id: "44444444-4444-4444-4444-444444444444",
      userPrincipalName: "operator@example.invalid" } })],
    "Graph user has another UPN": [graph(), signed(), microsoft({ me: { id: operator, userPrincipalName: "other@example.invalid" } })],
    "Graph denies /me": [graph(), signed(), microsoft({ meStatus: 403 })],
    "Graph /me without id": [graph(), signed(), microsoft({ me: { userPrincipalName: "operator@example.invalid" } })],
  };
  const stages = {
    "tampered claims": "teams-claims",
    "Graph rejects token": "graph-organization", "Graph denies": "graph-organization",
    "Graph other organization": "graph-organization", "Graph several organizations": "graph-organization",
    "expired Teams token": "teams-claims", "wrong tenant": "graph-claims", "wrong operator": "teams-claims",
    "missing UPN": "teams-upn", "Graph token belongs to another user": "identity-match",
    "Graph user has another UPN": "identity-match", "Graph denies /me": "graph-me", "Graph /me without id": "graph-me",
  };
  for (const [name, [g, t, service]] of Object.entries(cases)) {
    const logs = [];
    assert.equal(await authenticateTeamsDelegation(g, t, tenant, tenant, operator, service.fetch, line => logs.push(line)),
      null, name);
    assert.equal(logs.length, 1, name);
    const entry = JSON.parse(logs[0].replace("[teams-auth] ", ""));
    assert.equal(entry.outcome, "rejected", name);
    assert.equal(entry.stage, stages[name], name);
    assert.equal(entry.teamsPowerShellReached, false, name);
  }
  const failing = async () => { throw new Error("network"); };
  assert.equal(await authenticateTeamsDelegation(graph(), signed(), tenant, tenant, operator, failing), null, "network failure");
  const untouched = microsoft();
  assert.equal(await authenticateTeamsDelegation(graph(), signed(), tenant, tenant,
    "44444444-4444-4444-4444-444444444444", untouched.fetch), null);
  assert.equal(untouched.calls.length, 0, "claim failures stop before any network request");
});

test("sanitized diagnostics name the failed stage without tokens, identifiers or UPNs", async () => {
  const other = "44444444-4444-4444-4444-444444444444";
  const scenarios = [
    // Observed live message reproduced for each claim-gate stage; no request reaches Microsoft.
    [{}, [graph(), signed(), tenant, tenant, other], "request-binding", { selectedOperatorApproved: false }],
    [{}, [graph(), signed(), tenant, other, operator], "request-binding", { selectedTenantApproved: false }],
    [{ EXCHANGE_PROBE_OPERATOR_ID: "" }, [graph(), signed(), tenant, tenant, operator], "server-config",
      { approvedIdentityConfigured: false }],
    [{}, [graph({ scp: "Organization.Read.All User.Read Sites.Read.All Group.ReadWrite.All" }), signed(), tenant, tenant, operator],
      "graph-claims", { graphNoWriteScope: false, graphOrganizationScope: true }],
    [{}, [graph(), signed({ aud: "https://example.invalid" }), tenant, tenant, operator], "teams-claims", { teamsAudienceAccepted: false }],
    [{}, [graph(), signed({ ver: "2.0", iss: `https://login.microsoftonline.com/${tenant}/v2.0`, upn: undefined }), tenant, tenant, operator],
      "teams-upn", { teamsUpnValid: false }],
  ];
  for (const [overrides, args, stage, expected] of scenarios) {
    const loaded = load(overrides);
    const service = microsoft();
    assert.equal(await loaded.authenticateTeamsDelegation(...args, service.fetch), null, stage);
    assert.equal(service.calls.length, 0, `${stage} makes no request`);
    assert.equal(loaded.logs.length, 1);
    const entry = JSON.parse(loaded.logs[0].replace("[teams-auth] ", ""));
    assert.equal(entry.stage, stage);
    for (const [key, value] of Object.entries(expected)) assert.equal(entry.checks[key], value, `${stage} ${key}`);
  }
  // Graph rejects its token: the failure is reported by stage and HTTP status only.
  const nonce = load();
  const headerNonce = signed({}, { alg: "RS256", kid: "synthetic-kid", nonce: "secret-nonce" });
  assert.equal(await nonce.authenticateTeamsDelegation(graph(), headerNonce, tenant, tenant, operator,
    microsoft({ graphStatus: 401 }).fetch), null);
  const entry = JSON.parse(nonce.logs[0].replace("[teams-auth] ", ""));
  assert.deepEqual([entry.stage, entry.http.graphOrganization], ["graph-organization", 401]);
  assert.equal(nonce.logs[0].includes("secret-nonce"), false);
  // A verified pair logs only the outcome; the log never contains a token, identifier or UPN.
  const ok = load();
  const g = graph(), t = signed();
  assert.ok(await ok.authenticateTeamsDelegation(g, t, tenant, tenant, operator, microsoft().fetch));
  const verified = JSON.parse(ok.logs[0].replace("[teams-auth] ", ""));
  assert.deepEqual([verified.outcome, verified.stage, verified.http.graphMe], ["verified", "verified", 200]);
  for (const line of [...ok.logs, ...nonce.logs]) {
    for (const secret of [g, t, tenant, operator, client, "operator@example.invalid", "Bearer", "synthetic-kid"]) {
      assert.equal(line.includes(secret), false, "diagnostic line leaks a sensitive value");
    }
  }
});

// Every read-only Graph permission this app requests or has recorded consent for, plus the OIDC scopes Graph tokens carry.
const READ_ONLY = ["Organization.Read.All", "User.Read", "Policy.Read.All", "User.Read.All", "Domain.Read.All",
  "DeviceManagementConfiguration.Read.All", "DeviceManagementApps.Read.All", "DeviceManagementManagedDevices.Read.All",
  "DeviceManagementServiceConfig.Read.All", "DeviceManagementRBAC.Read.All", "Sites.Read.All", "Group.ReadBasic.All",
  "Group.Read.All", "Directory.Read.All", "Reports.Read.All", "AuditLog.Read.All", "RoleManagement.Read.Directory",
  "SharePointTenantSettings.Read.All", "openid", "profile", "email", "offline_access"];
const scopeEntry = async scp => {
  const loaded = load();
  const service = microsoft();
  const identity = await loaded.authenticateTeamsDelegation(graph({ scp }), signed(), tenant, tenant, operator, service.fetch);
  return { identity, entry: JSON.parse(loaded.logs[0].replace("[teams-auth] ", "")), calls: service.calls.length };
};

test("Graph scope gate accepts every read-only permission and names only rejected write permissions", async () => {
  const { verifyTeamsDelegation } = load();
  assert.equal(verifyTeamsDelegation(graph({ scp: READ_ONLY.join(" ") }), teams(), tenant, tenant, operator), true);
  for (const scope of READ_ONLY.filter(scope => scope !== "Organization.Read.All")) {
    assert.equal(verifyTeamsDelegation(graph({ scp: `Organization.Read.All ${scope}` }), teams(), tenant, tenant, operator), true, scope);
  }
  const accepted = await scopeEntry(READ_ONLY.join(" "));
  assert.ok(accepted.identity);
  assert.deepEqual([...accepted.entry.claims.graphNonReadOnlyScopes], []);

  for (const [extra, names] of [
    ["User.ReadWrite.All", ["User.ReadWrite.All"]],
    ["Directory.AccessAsUser.All", ["Directory.AccessAsUser.All"]],
    ["Group.ReadWrite.All TeamSettings.ReadWrite.All", ["Group.ReadWrite.All", "TeamSettings.ReadWrite.All"]],
    ["Channel.Delete.All", ["Channel.Delete.All"]],
    ["Sites.FullControl.All", ["Sites.FullControl.All"]],
    ["Sites.Manage.All", ["Sites.Manage.All"]],
    // Observed live (2026-12-08). Not allow-listed: a management-capable permission in the Teams Graph token is refused.
    ["Exchange.Manage", ["Exchange.Manage"]],
    // A malformed write-like entry is reported without echoing its value.
    ["User.ReadWrite.All;<x>", ["malformed"]],
  ]) {
    const { identity, entry, calls } = await scopeEntry(`${READ_ONLY.join(" ")} ${extra}`);
    assert.equal(identity, null, extra);
    assert.equal(calls, 0, `${extra} stops before any request`);
    assert.deepEqual([entry.stage, entry.checks.graphNoWriteScope, entry.checks.graphOrganizationScope],
      ["graph-claims", false, true], extra);
    assert.deepEqual([...entry.claims.graphNonReadOnlyScopes], names, extra);
  }
});

test("Graph scope gate rejects missing, malformed or absent required scopes", async () => {
  for (const [scp, check] of [
    ["User.Read Sites.Read.All", "graphOrganizationScope"],
    ["Organization.Read.All,User.Read", "graphOrganizationScope"],
    ["organization.read.all User.Read", "graphOrganizationScope"],
    ["", "graphOrganizationScope"],
    [undefined, "graphScopeClaimPresent"],
    [42, "graphScopeClaimPresent"],
  ]) {
    const { identity, entry, calls } = await scopeEntry(scp);
    assert.equal(identity, null, String(scp));
    assert.equal(calls, 0);
    assert.deepEqual([entry.stage, entry.checks[check]], ["graph-claims", false], String(scp));
    assert.deepEqual([...entry.claims.graphNonReadOnlyScopes], []);
  }
});

test("Graph token is compared with the portal grant reference by permission name only", async () => {
  const portal = ["DeviceManagementApps.Read.All", "DeviceManagementConfiguration.Read.All", "Domain.Read.All",
    "Group.ReadBasic.All", "Organization.Read.All", "Policy.Read.All", "Sites.Read.All", "User.Read", "User.Read.All"];
  // Live shape reproduced: the nine portal grants plus Exchange.Manage in a Graph-audience token.
  for (const [aud, form] of [["00000003-0000-0000-c000-000000000000", "graph-app-id"], ["https://graph.microsoft.com", "graph-uri"]]) {
    const loaded = load();
    const service = microsoft();
    assert.equal(await loaded.authenticateTeamsDelegation(graph({ aud, scp: [...portal, "Exchange.Manage"].join(" ") }), signed(),
      tenant, tenant, operator, service.fetch), null);
    assert.equal(service.calls.length, 0);
    const entry = JSON.parse(loaded.logs[0].replace("[teams-auth] ", ""));
    assert.deepEqual([entry.stage, entry.checks.graphAudienceAccepted, entry.claims.graphAudienceForm,
      [...entry.claims.graphScopesOutsideGrantReference], [...entry.claims.graphGrantReferenceMissing]],
    ["graph-claims", true, form, ["Exchange.Manage"], []]);
  }
  // A subset token reports which portal grants are absent; a non-Graph audience is classified, not echoed.
  const loaded = load();
  await loaded.authenticateTeamsDelegation(graph({ aud: "https://outlook.office365.com", scp: "Organization.Read.All Exchange.Manage" }),
    signed(), tenant, tenant, operator, microsoft().fetch);
  const entry = JSON.parse(loaded.logs[0].replace("[teams-auth] ", ""));
  assert.equal(entry.claims.graphAudienceForm, "other");
  assert.equal(entry.checks.graphAudienceAccepted, false);
  assert.deepEqual([...entry.claims.graphGrantReferenceMissing], portal.filter(scope => scope !== "Organization.Read.All"));
  assert.equal(loaded.logs[0].includes("outlook.office365.com"), false);
});

// Temporary development compatibility exception: the exact Exchange.Manage value in the Teams Graph token.
const PORTAL_GRAPH = ["DeviceManagementApps.Read.All", "DeviceManagementConfiguration.Read.All", "Domain.Read.All",
  "Group.ReadBasic.All", "Organization.Read.All", "Policy.Read.All", "Sites.Read.All", "User.Read", "User.Read.All"];
const LIVE_SCP = [...PORTAL_GRAPH, "Exchange.Manage"].join(" ");
const ALLOW = { TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: "1" };
const ON_HOLD = { skip: "Exchange.Manage exception on hold since 2026-12-09; kept for reference" };
async function attempt(overrides, graphClaims, { platform = "win32", teamsToken = signed(), service = microsoft(),
  selectedOperator = operator } = {}) {
  const loaded = load(overrides, platform);
  const identity = await loaded.authenticateTeamsDelegation(graph(graphClaims), teamsToken, tenant, tenant, selectedOperator,
    service.fetch);
  return { identity, entry: JSON.parse(loaded.logs[0].replace("[teams-auth] ", "")), calls: service.calls.length };
}

test("Exchange.Manage is rejected for every switch value, including 1, while the exception is on hold", async () => {
  for (const value of [undefined, "", "0", "true", "yes", " 1", "1 ", "1"]) {
    const { identity, entry, calls } = await attempt({ TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: value }, { scp: LIVE_SCP });
    assert.equal(identity, null, String(value));
    assert.equal(calls, 0);
    assert.deepEqual([entry.stage, entry.checks.graphNoWriteScope, entry.claims.exchangeManageExceptionApplied],
      ["graph-claims", false, false], String(value));
  }
});

test("with the switch, the exact live scope set passes the scope gate and every later check still runs", ON_HOLD, async () => {
  const service = microsoft();
  const { identity, entry } = await attempt(ALLOW, { scp: LIVE_SCP }, { service });
  assert.deepEqual({ ...identity }, { tenant, operator, upn: "operator@example.invalid" });
  assert.deepEqual(service.calls.map(call => call.url.split("?")[0]), [
    "https://graph.microsoft.com/v1.0/organization", "https://graph.microsoft.com/v1.0/me"]);
  assert.equal(entry.stage, "verified");
  assert.deepEqual([entry.claims.exchangeManageExceptionApplied, entry.claims.graphTokenStrictlyReadOnly,
    [...entry.claims.graphToleratedScopes], [...entry.claims.graphNonReadOnlyScopes]],
  [true, false, ["Exchange.Manage"], ["Exchange.Manage"]]);
  assert.deepEqual([entry.checks.graphRequiredScopesPresent, entry.checks.graphScopesWithinExceptionAllowlist], [true, true]);
  // A read-only token is unaffected by the switch and the allowlist is not applied to it.
  const plain = await attempt(ALLOW, { scp: "Organization.Read.All User.Read Mail.Read" });
  assert.ok(plain.identity);
  assert.equal(plain.entry.claims.exchangeManageExceptionApplied, false);
});

test("the exception is refused outside the approved local Teams runtime", async () => {
  for (const [overrides, platform] of [[{ NODE_ENV: "production" }, "win32"], [{ NEXTAUTH_URL: "https://example.invalid" }, "win32"],
    [{ NEXTAUTH_URL: "http://localhost:3001" }, "win32"], [{ TEAMS_COLLECTION_ENABLED: "" }, "win32"], [{}, "linux"]]) {
    const { identity, entry, calls } = await attempt({ ...ALLOW, ...overrides }, { scp: LIVE_SCP }, { platform });
    assert.equal(identity, null, JSON.stringify(overrides) + platform);
    assert.equal(calls, 0);
    assert.equal(entry.stage, "server-config");
  }
});

test("case variants, other write scopes, unexpected scopes and missing required scopes stay rejected", ON_HOLD, async () => {
  for (const [scp, check] of [
    [[...PORTAL_GRAPH, "exchange.manage"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "EXCHANGE.MANAGE"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "Exchange.ManageAsApp"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "Exchange.Manage.All"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "Exchange.Manage", "Exchange.ManageAsApp"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "Exchange.Manage", "User.ReadWrite.All"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "Exchange.Manage", "Directory.AccessAsUser.All"], "graphNoWriteScope"],
    [[...PORTAL_GRAPH, "Exchange.Manage", "Mail.Send"], "graphScopesWithinExceptionAllowlist"],
    [[...PORTAL_GRAPH, "Exchange.Manage", "Mail.Read"], "graphScopesWithinExceptionAllowlist"],
    [[...PORTAL_GRAPH, "Exchange.Manage", "Directory.Read.All"], "graphScopesWithinExceptionAllowlist"],
    [["Exchange.Manage", ...PORTAL_GRAPH, ""], "graphScopesWithinExceptionAllowlist"],
    [[...PORTAL_GRAPH.filter(scope => scope !== "User.Read"), "Exchange.Manage"], "graphRequiredScopesPresent"],
    [[...PORTAL_GRAPH.filter(scope => scope !== "Organization.Read.All"), "Exchange.Manage"], "graphOrganizationScope"],
  ]) {
    const { identity, entry, calls } = await attempt(ALLOW, { scp: scp.join(" ") });
    assert.equal(identity, null, scp.join(" "));
    assert.equal(calls, 0);
    assert.deepEqual([entry.stage, entry.checks[check]], ["graph-claims", false], scp.slice(-2).join(" "));
  }
});

test("with the exception applied, every identity, token and Graph check remains mandatory", ON_HOLD, async () => {
  const other = "44444444-4444-4444-4444-444444444444";
  for (const [name, graphClaims, options, stage] of [
    ["graph other operator", { oid: other }, {}, "graph-claims"],
    ["graph other tenant", { tid: other }, {}, "graph-claims"],
    ["graph other client", { azp: other }, {}, "graph-claims"],
    ["graph expired", { exp: Math.floor(Date.now() / 1000) - 1 }, {}, "graph-claims"],
    ["graph wrong issuer", { iss: `https://sts.windows.net/${other}/` }, {}, "graph-claims"],
    ["graph Exchange audience", { aud: "https://outlook.office365.com" }, {}, "graph-claims"],
    ["graph application token", { idtyp: "app" }, {}, "graph-claims"],
    ["selected operator header", {}, { selectedOperator: other }, "request-binding"],
    ["teams other operator", {}, { teamsToken: signed({ oid: other }) }, "teams-claims"],
    ["teams expired", {}, { teamsToken: signed({ exp: Math.floor(Date.now() / 1000) - 1 }) }, "teams-claims"],
    ["teams wrong audience", {}, { teamsToken: signed({ aud: "https://graph.microsoft.com" }) }, "teams-claims"],
    ["teams missing UPN", {}, { teamsToken: signed({ upn: undefined, unique_name: undefined }) }, "teams-upn"],
    ["Graph rejects token", {}, { service: microsoft({ graphStatus: 401 }) }, "graph-organization"],
    ["Graph other organization", {}, { service: microsoft({ organizations: [{ id: other }] }) }, "graph-organization"],
    ["Graph denies /me", {}, { service: microsoft({ meStatus: 403 }) }, "graph-me"],
    ["Graph /me other user", {}, { service: microsoft({ me: { id: other, userPrincipalName: "operator@example.invalid" } }) }, "identity-match"],
    ["Graph /me other UPN", {}, { service: microsoft({ me: { id: operator, userPrincipalName: "x@example.invalid" } }) }, "identity-match"],
  ]) {
    const { identity, entry } = await attempt(ALLOW, { scp: LIVE_SCP, ...graphClaims }, options);
    assert.equal(identity, null, name);
    assert.equal(entry.stage, stage, name);
  }
});

// Native interactive sign-in (2026-12-14): the expected identity comes only from approved server-side settings.
test("interactive identity is the approved identity, only inside the local Teams gate, with Boolean-only logging", () => {
  const upn = "operator@example.invalid";
  const other = "44444444-4444-4444-4444-444444444444";
  const on = { TEAMS_INTERACTIVE_SIGNIN: "1", EXCHANGE_PROBE_OPERATOR_UPN: upn };
  const loaded = load(on);
  assert.deepEqual({ ...loaded.approvedTeamsInteractiveIdentity(tenant, tenant.toUpperCase(), operator.toUpperCase()) },
    { tenant, operator, upn });
  for (const args of [[other, tenant, operator], [tenant, other, operator], [tenant, tenant, other], [tenant, null, operator],
    [tenant, tenant, null], [undefined, tenant, operator], [tenant, upn, operator]]) {
    assert.equal(loaded.approvedTeamsInteractiveIdentity(...args), null, JSON.stringify(args));
  }
  for (const [overrides, platform] of [[{ ...on, TEAMS_COLLECTION_ENABLED: "0" }, "win32"], [on, "linux"],
    [{ ...on, NODE_ENV: "production" }, "win32"], [{ ...on, NEXTAUTH_URL: "http://localhost:3001" }, "win32"],
    [{ EXCHANGE_PROBE_OPERATOR_UPN: upn }, "win32"], [{ ...on, TEAMS_INTERACTIVE_SIGNIN: "true" }, "win32"],
    [{ TEAMS_INTERACTIVE_SIGNIN: "1" }, "win32"], [{ ...on, EXCHANGE_PROBE_OPERATOR_UPN: "two@@example.invalid" }, "win32"],
    [{ ...on, EXCHANGE_PROBE_OPERATOR_ID: "not-a-guid" }, "win32"]]) {
    const gated = load(overrides, platform);
    assert.equal(gated.approvedTeamsInteractiveIdentity(tenant, tenant, operator), null, JSON.stringify([overrides, platform]));
    assert.equal(JSON.parse(gated.logs[0].replace("[teams-auth] ", "")).outcome, "rejected");
  }
  for (const line of loaded.logs) {
    assert.equal([upn, tenant, operator, other, tenant.toUpperCase()].some(value => line.includes(value)), false);
  }
  assert.equal(load({ TEAMS_CONNECTION_CHECK_ONLY: "1" }).teamsConnectionCheckOnly(), true);
  assert.equal(load({ TEAMS_CONNECTION_CHECK_ONLY: "yes" }).teamsConnectionCheckOnly(), false);
});
// Dedicated Teams app registration (2026-12-14): the server-only TEAMS_CLIENT_ID is the only accepted client for both
// tokens, every scope must be one of its grants, and every existing identity, audience and scope check still applies.
const dedicatedClient = "55555555-5555-5555-5555-555555555555";
const dedicated = { TEAMS_CLIENT_ID: dedicatedClient };
const dedicatedGraph = (extra = {}) => graph({ azp: dedicatedClient, scp: "Organization.Read.All User.Read openid profile email",
  ...extra });
const dedicatedTeams = (extra = {}) => signed({ azp: dedicatedClient, ...extra });
const dedicatedEntry = async (overrides, g, t) => {
  const loaded = load({ ...dedicated, ...overrides });
  const service = microsoft();
  const identity = await loaded.authenticateTeamsDelegation(g, t, tenant, tenant, operator, service.fetch);
  return { identity, entry: JSON.parse(loaded.logs[0].replace("[teams-auth] ", "")), calls: service.calls.length,
    line: loaded.logs[0] };
};

test("dedicated client: its token pair is verified through Graph, with the dedicated label and checks logged", async () => {
  const g = dedicatedGraph(), t = dedicatedTeams();
  const { identity, entry, calls, line } = await dedicatedEntry({}, g, t);
  assert.deepEqual({ ...identity }, { tenant, operator, upn: "operator@example.invalid" });
  assert.equal(calls, 2, "Graph /organization and /me still validate the Graph token");
  assert.deepEqual([entry.outcome, entry.stage, entry.claims.teamsClient], ["verified", "verified", "dedicated"]);
  for (const check of ["dedicatedClientDistinct", "graphClientMatches", "teamsClientMatches", "graphNoWriteScope",
    "graphRequiredScopesPresent", "graphScopesWithinDedicatedGrants", "teamsScopesWithinDedicatedGrants",
    "graphAudienceAccepted", "teamsAudienceAccepted", "graphTenantMatches", "teamsOperatorMatches"]) {
    assert.equal(entry.checks[check], true, check);
  }
  assert.deepEqual([[...entry.claims.graphNonReadOnlyScopes], [...entry.claims.graphScopesOutsideGrantReference],
    [...entry.claims.graphGrantReferenceMissing]], [[], [], []]);
  for (const secret of [g, t, tenant, operator, client, dedicatedClient, "operator@example.invalid"]) {
    assert.equal(line.includes(secret), false, "the log names no token, identifier, client ID or UPN");
  }
});

test("dedicated client: main-client tokens, unexpected scopes and Exchange.Manage are refused before any request", async () => {
  const other = "44444444-4444-4444-4444-444444444444";
  for (const [name, g, t, stage, check] of [
    ["main-client Graph token", graph({ scp: "Organization.Read.All User.Read" }), dedicatedTeams(), "graph-claims", "graphClientMatches"],
    ["main-client Teams token", dedicatedGraph(), signed(), "teams-claims", "teamsClientMatches"],
    ["other client", dedicatedGraph({ azp: other }), dedicatedTeams({ azp: other }), "graph-claims", "graphClientMatches"],
    ["Exchange.Manage", dedicatedGraph({ scp: "Organization.Read.All User.Read Exchange.Manage" }), dedicatedTeams(),
      "graph-claims", "graphNoWriteScope"],
    ["unexpected read scope", dedicatedGraph({ scp: "Organization.Read.All User.Read User.Read.All" }), dedicatedTeams(),
      "graph-claims", "graphScopesWithinDedicatedGrants"],
    ["missing User.Read", dedicatedGraph({ scp: "Organization.Read.All" }), dedicatedTeams(), "graph-claims",
      "graphRequiredScopesPresent"],
    ["extra Teams scope", dedicatedGraph(), dedicatedTeams({ scp: "user_impersonation other_scope" }), "teams-claims",
      "teamsScopesWithinDedicatedGrants"],
    ["other operator", dedicatedGraph({ oid: other }), dedicatedTeams(), "graph-claims", "graphOperatorMatches"],
    ["other tenant", dedicatedGraph(), dedicatedTeams({ tid: other }), "teams-claims", "teamsTenantMatches"],
  ]) {
    const { identity, entry, calls } = await dedicatedEntry({}, g, t);
    assert.equal(identity, null, name);
    assert.equal(calls, 0, `${name}: no Graph request`);
    assert.deepEqual([entry.stage, entry.checks[check]], [stage, false], name);
  }
  const exchange = await dedicatedEntry({}, dedicatedGraph({ scp: "Organization.Read.All User.Read Exchange.Manage" }),
    dedicatedTeams());
  assert.deepEqual([...exchange.entry.claims.graphNonReadOnlyScopes], ["Exchange.Manage"]);
  assert.equal(exchange.entry.claims.exchangeManageExceptionApplied, false);
  // Configuration errors fail closed before any token is read.
  for (const overrides of [{ TEAMS_CLIENT_ID: "not-a-guid" }, { TEAMS_CLIENT_ID: client }]) {
    const { identity, entry } = await dedicatedEntry(overrides, dedicatedGraph(), dedicatedTeams());
    assert.equal(identity, null, JSON.stringify(overrides));
    assert.equal(entry.stage, "server-config", JSON.stringify(overrides));
  }
  // Without TEAMS_CLIENT_ID the main-client path is unchanged: the dedicated tokens are refused and no label is logged.
  const main = load();
  assert.equal(await main.authenticateTeamsDelegation(dedicatedGraph(), dedicatedTeams(), tenant, tenant, operator,
    microsoft().fetch), null);
  const mainEntry = JSON.parse(main.logs[0].replace("[teams-auth] ", ""));
  assert.equal("teamsClient" in mainEntry.claims || "dedicatedClientDistinct" in mainEntry.checks, false);
});

test("dedicated client and interactive sign-in are exclusive", () => {
  const interactive = { TEAMS_INTERACTIVE_SIGNIN: "1" };
  assert.equal(load({ ...dedicated, ...interactive }).teamsAuthenticationConflict(), true);
  assert.equal(load(dedicated).teamsAuthenticationConflict(), false);
  assert.equal(load(interactive).teamsAuthenticationConflict(), false);
  assert.equal(load({ ...dedicated, ...interactive, TEAMS_COLLECTION_ENABLED: "" }).teamsAuthenticationConflict(), false);
  assert.equal(load({ TEAMS_CLIENT_ID: "  " }).teamsDedicatedClientId(), null);
  assert.equal(load(dedicated).teamsDedicatedClientId(), dedicatedClient);
});
