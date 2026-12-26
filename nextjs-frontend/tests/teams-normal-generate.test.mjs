import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);

// Mocked authentication and collection; nothing here contacts Microsoft or starts PowerShell.
const compile = path => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const captured = "2026-12-08T00:00:00.000Z";
const TEAMS = ["teams:guest-access", "teams:external-access", "teams:messaging-policies", "teams:messaging-settings",
  "teams:meeting-policies"];
class TeamsCollectionError extends Error { constructor(status, message) { super(message); this.status = status; } }

const client = "33333333-3333-3333-3333-333333333333";

function route({ enabled = true, publicSwitch = true, identity = { tenant, operator, upn: "operator@example.invalid" }, collect,
  realAuth = false, extraEnv = {}, check } = {}) {
  const calls = { authenticated: [], teams: [], intune: [], forwarded: [], microsoft: [], logs: [], order: [], interactive: [],
    checks: [] };
  const processStub = { env: { NEXTAUTH_SECRET: "session", ENTRA_RENDER_SECRET: "x".repeat(32), NEXTAUTH_URL: "http://localhost:3000",
      NODE_ENV: "development", EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
      NEXT_PUBLIC_AZURE_CLIENT_ID: client, ...(enabled ? { TEAMS_COLLECTION_ENABLED: "1" } : {}),
      ...(publicSwitch ? { NEXT_PUBLIC_TEAMS_COLLECTION: "1" } : {}), ...extraEnv },
    platform: "win32" };
  // The real runtime decision and server-only switch; only token authentication is mocked.
  const delegation = { exports: {}, Buffer, Date, AbortSignal, process: processStub,
    require: name => name === "../runtime" ? runtimeModule(processStub) : require(name),
    console: { warn: line => calls.logs.push(line) },
    fetch: async url => { calls.microsoft.push(url); throw new Error("no Microsoft request is expected"); } };
  vm.runInNewContext(compile("../app/api/m365/teams/delegation.ts"), delegation);
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, URL, process: processStub,
    fetch: async (_url, options) => (calls.forwarded.push(options),
      Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 })),
    require: name => {
      if (name === "next-auth/jwt") return { getToken: async () => ({ sub: "owner" }) };
      if (name.includes("entra/public-dns") || name === "../public-dns") return { publicDnsLookupEnabled: () => false };
      if (name.includes("intune/controlled-generate/collector")) return {
        INTUNE_CATEGORIES: ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"],
        collectIntune: async (_token, selected, stamp) => (calls.order.push("intune"), calls.intune.push(selected), { capturedAt: stamp,
          responses: Object.fromEntries(selected.map(id => [id, { value: [] }])) }) };
      if (name.includes("intune/controlled-generate/delegation")) return { verifyIntuneDelegation: () => true };
      if (name.includes("teams/delegation")) return realAuth ? delegation.exports : { ...delegation.exports,
        authenticateTeamsDelegation: async (...args) => (calls.authenticated.push(args), identity) };
      if (name.includes("teams/collector")) return { TEAMS_CATEGORIES: TEAMS, TeamsCollectionError,
        collectTeamsInteractive: async (verified, selected, stamp) => (calls.order.push("teams"),
          calls.interactive.push({ verified, selected }), { capturedAt: stamp, responses: {
            "teams:guest-access:Get-CsTeamsGuestCallingConfiguration": { status: "empty", records: [], truncated: false } } }),
        checkTeamsInteractiveConnection: async (verified, selected) => (calls.order.push("teams-check"),
          calls.checks.push({ verified, selected }), check ? check() : { verified: true, disconnected: true }),
        collectTeams: collect ? (...args) => (calls.order.push("teams"), collect(...args))
          : (async (graph, teams, verified, selected, stamp) => (calls.order.push("teams"), calls.teams.push({ graph, teams, verified, selected }),
          { capturedAt: stamp, responses: { "teams:guest-access:Get-CsTeamsGuestCallingConfiguration": { status: "empty", records: [], truncated: false } } })) };
      if (name.includes("exchange/mail-flow")) return { isExchangeCollectionCategory: () => false,
        requireApprovedPhase3hCategories: () => {}, ExchangeCollectionError: class extends Error {} };
      return {};
    } };
  vm.runInNewContext(compile("../app/api/m365/entra/generate/route.ts"), context);
  return { post: context.exports.POST, calls };
}
function request(selected, { teams = true, intune = false, operatorHeader = operator, graphToken = "graph-token",
  teamsToken = "teams-token", tenantHeader = tenant, tokens = true } = {}) {
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  form.set("selected", JSON.stringify(selected));
  form.set("snapshot", JSON.stringify({ tenant, captured, rows: [] }));
  if (teams && tokens) { form.set("teamsGraphToken", graphToken); form.set("teamsToken", teamsToken); }
  if (intune) form.set("intuneToken", "intune-token");
  return new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST", body: form,
    headers: { origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
      ...(teams ? { "x-teams-selected-tenant": tenantHeader, "x-teams-selected-operator": operatorHeader } : {}),
      ...(intune ? { "x-intune-selected-tenant": tenant, "x-intune-selected-operator": operator } : {}) } });
}

test("Teams-only Generate authenticates, collects and forwards verified reads without tokens", async () => {
  const run = route();
  const response = await run.post(request(TEAMS));
  assert.equal(response.status, 202);
  assert.equal(run.calls.authenticated.length, 1);
  assert.deepEqual([...run.calls.teams[0].selected], TEAMS);
  const form = run.calls.forwarded[0].body;
  assert.equal(form.has("teamsGraphToken") || form.has("teamsToken"), false);
  const reads = JSON.parse(form.get("teamsReads"));
  assert.deepEqual([reads.verifiedTenantId, reads.verifiedOperatorId, reads.capturedAt], [tenant, operator, captured]);
  // Token path: no authentication marker, so Appendix A keeps the application-issued delegated token wording.
  assert.deepEqual(Object.keys(reads).sort(), ["capturedAt", "responses", "verifiedOperatorId", "verifiedTenantId"]);
  assert.equal(run.calls.forwarded[0].headers["X-M365-Verified-Teams"], "1");
});

test("Teams with Intune collects both for the same verified operator", async () => {
  const run = route();
  const response = await run.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true }));
  assert.equal(response.status, 202);
  assert.equal(run.calls.intune.length, 1);
  assert.equal(run.calls.teams.length, 1);
  const headers = run.calls.forwarded[0].headers;
  assert.equal(headers["X-M365-Verified-Teams"], "1");
  assert.equal(headers["X-M365-Verified-Intune"], "1");
  const other = route({ identity: { tenant, operator: "33333333-3333-3333-3333-333333333333", upn: "o@example.invalid" } });
  const mismatch = await other.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true }));
  assert.equal(mismatch.status, 403);
  assert.equal(other.calls.intune.length + other.calls.teams.length + other.calls.forwarded.length, 0);
});

test("unverified Teams tokens are rejected before any collection", async () => {
  const run = route({ identity: null });
  const response = await run.post(request(["teams:guest-access", "intune:device-compliance"], { intune: true }));
  assert.equal(response.status, 403);
  assert.equal(run.calls.teams.length + run.calls.intune.length + run.calls.forwarded.length, 0);
});

test("unsupported or disabled Teams selections stop before authentication or any read", async () => {
  const cases = [
    [route({ enabled: false }), request(["teams:guest-access"])],
    // The browser-visible switch alone never authorizes collection.
    [route({ enabled: false, publicSwitch: true }), request(["teams:meeting-policies"])],
    [route({ enabled: false }), request(["teams:guest-access", "intune:device-compliance"], { intune: true })],
    [route(), request(["teams:unsupported"])],
    [route(), request(["teams:guest-access", "sharepoint:sharing"])],
    [route(), request(["teams:guest-access", "teams:guest-access"])],
    [route(), request(["intune:device-compliance"], { intune: true })], // Teams tokens without a Teams selection
    [route(), request(["teams:guest-access", "intune:device-compliance"], { teams: false, intune: true })],
  ];
  for (const [run, req] of cases) {
    const response = await run.post(req);
    assert.equal(response.status, 400);
    assert.equal(run.calls.authenticated.length + run.calls.teams.length + run.calls.intune.length
      + run.calls.forwarded.length, 0);
  }
});

test("worker identity or connection failures are returned without forwarding", async () => {
  for (const status of [403, 502]) {
    const run = route({ collect: async () => { throw new TeamsCollectionError(status, "Teams failure."); } });
    const response = await run.post(request(["teams:guest-access"]));
    assert.equal(response.status, status);
    assert.equal(run.calls.forwarded.length, 0);
  }
});

// Real token authentication with synthetic unsigned tokens: a write-capable Graph scope stops the request in the claim
// gate, before any Microsoft request, Teams PowerShell, Intune collection or backend forwarding.
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const jwt = claims => `${b64({ alg: "RS256", kid: "k" })}.${b64({ tid: tenant, oid: operator, appid: client, idtyp: "user",
  iss: `https://sts.windows.net/${tenant}/`, exp: Math.floor(Date.now() / 1000) + 600, upn: "operator@example.invalid", ...claims })}.sig`;
const teamsJwt = jwt({ aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation" });

test("a Graph token with a write permission is rejected for Teams-only and mixed requests before any read", async () => {
  const graphToken = jwt({ aud: "00000003-0000-0000-c000-000000000000",
    scp: "Organization.Read.All User.Read Sites.Read.All User.ReadWrite.All" });
  for (const [selected, intune] of [[["teams:messaging-settings"], false],
    [["intune:device-compliance", "teams:messaging-settings"], true]]) {
    const run = route({ realAuth: true });
    const response = await run.post(request(selected, { intune, graphToken, teamsToken: teamsJwt }));
    assert.equal(response.status, 403, JSON.stringify(selected));
    assert.equal(run.calls.microsoft.length + run.calls.teams.length + run.calls.intune.length + run.calls.forwarded.length, 0);
    const entry = JSON.parse(run.calls.logs[0].replace("[teams-auth] ", ""));
    assert.deepEqual([entry.stage, [...entry.claims.graphNonReadOnlyScopes], entry.teamsPowerShellReached],
      ["graph-claims", ["User.ReadWrite.All"], false]);
    assert.equal(run.calls.logs[0].includes(graphToken) || run.calls.logs[0].includes(operator), false);
  }
  // The same read-only token passes the claim gate and proceeds to Graph's own validation (unreachable here).
  const run = route({ realAuth: true });
  const readOnly = jwt({ aud: "00000003-0000-0000-c000-000000000000", scp: "Organization.Read.All User.Read Sites.Read.All" });
  const response = await run.post(request(["teams:messaging-settings"], { graphToken: readOnly, teamsToken: teamsJwt }));
  assert.equal(response.status, 403);
  assert.equal(JSON.parse(run.calls.logs[0].replace("[teams-auth] ", "")).stage, "graph-organization");
  assert.equal(run.calls.teams.length + run.calls.forwarded.length, 0);
});

test("Exchange.Manage (exception on hold): Teams-only and mixed requests stop at authentication without collecting", async () => {
  const portal = "DeviceManagementApps.Read.All DeviceManagementConfiguration.Read.All Domain.Read.All Group.ReadBasic.All "
    + "Organization.Read.All Policy.Read.All Sites.Read.All User.Read User.Read.All";
  const live = jwt({ aud: "https://graph.microsoft.com", scp: `${portal} Exchange.Manage` });
  const broader = jwt({ aud: "https://graph.microsoft.com", scp: `${portal} Exchange.Manage User.ReadWrite.All` });
  for (const [selected, intune] of [[["teams:messaging-settings"], false], [["intune:device-compliance", "teams:messaging-settings"], true]]) {
    for (const [extraEnv, graphToken, stage] of [
      [{}, live, "graph-claims"],
      [{ TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: "1" }, broader, "graph-claims"],
      // The exception is on hold: the switch no longer lets the live scope set past the scope gate.
      [{ TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: "1" }, live, "graph-claims"],
    ]) {
      const run = route({ realAuth: true, extraEnv });
      const response = await run.post(request(selected, { intune, graphToken, teamsToken: teamsJwt }));
      assert.equal(response.status, 403, `${JSON.stringify(selected)} ${stage}`);
      assert.equal(JSON.parse(run.calls.logs[0].replace("[teams-auth] ", "")).stage, stage);
      assert.equal(run.calls.teams.length + run.calls.intune.length + run.calls.forwarded.length, 0);
    }
  }
});

test("TEAMS_TOKEN_CHECK_ONLY authenticates and logs, then stops before Teams PowerShell, other collectors or forwarding", async () => {
  const check = { TEAMS_TOKEN_CHECK_ONLY: "1" };
  // Verified pair: the unchanged authentication runs, then the request stops without collecting.
  const verified = route({ extraEnv: check });
  const response = await verified.post(request(["teams:messaging-settings"]));
  assert.equal(response.status, 409);
  assert.equal((await response.json()).detail, "Microsoft Teams token check completed. No configuration was collected.");
  assert.equal(verified.calls.authenticated.length, 1);
  assert.equal(verified.calls.teams.length + verified.calls.intune.length + verified.calls.forwarded.length, 0);
  // The live scope set is still rejected by the unchanged gate, with the sanitized line and no Microsoft request.
  const portal = "DeviceManagementApps.Read.All DeviceManagementConfiguration.Read.All Domain.Read.All Group.ReadBasic.All "
    + "Organization.Read.All Policy.Read.All Sites.Read.All User.Read User.Read.All";
  const live = jwt({ aud: "https://graph.microsoft.com", scp: `${portal} Exchange.Manage` });
  const rejected = route({ realAuth: true, extraEnv: { ...check, TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: "1" } });
  assert.equal((await rejected.post(request(["teams:messaging-settings"], { graphToken: live, teamsToken: teamsJwt }))).status, 403);
  const entry = JSON.parse(rejected.calls.logs[0].replace("[teams-auth] ", ""));
  assert.deepEqual([entry.stage, entry.checks.graphNoWriteScope, [...entry.claims.graphNonReadOnlyScopes]],
    ["graph-claims", false, ["Exchange.Manage"]]);
  assert.equal(rejected.calls.microsoft.length + rejected.calls.teams.length + rejected.calls.forwarded.length, 0);
  assert.equal(rejected.calls.logs[0].includes(live) || rejected.calls.logs[0].includes(operator)
    || rejected.calls.logs[0].includes(tenant) || rejected.calls.logs[0].includes(client), false);
  // Mixed selections are refused before authentication.
  const mixed = route({ extraEnv: check });
  assert.equal((await mixed.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true }))).status, 400);
  assert.equal(mixed.calls.authenticated.length + mixed.calls.teams.length + mixed.calls.intune.length
    + mixed.calls.forwarded.length, 0);
});

test("Teams is collected first; a Teams service rejection stops other collectors and forwarding", async () => {
  const ok = route();
  const accepted = await ok.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true }));
  assert.equal(accepted.status, 202);
  assert.deepEqual(ok.calls.order, ["teams", "intune"]);
  for (const [status, message] of [[502, "Microsoft Teams did not accept any configuration read for the delegated tokens."],
    [403, "The Microsoft Teams service did not confirm the selected tenant."]]) {
    const run = route({ collect: async () => { throw new TeamsCollectionError(status, message); } });
    const response = await run.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true }));
    assert.equal(response.status, status);
    assert.equal((await response.json()).detail, message);
    assert.deepEqual(run.calls.order, ["teams"]);
    assert.equal(run.calls.intune.length + run.calls.forwarded.length, 0);
  }
  // Graph identity verification is still mandatory before any collector: a rejected pair reads nothing.
  const denied = route({ identity: null });
  const response = await denied.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true }));
  assert.equal(response.status, 403);
  assert.deepEqual(denied.calls.order, []);
});

// Native interactive sign-in (2026-12-14): server-only switch, approved server-side identity, no Teams token.
const upn = "operator@example.invalid";
const interactiveEnv = { TEAMS_INTERACTIVE_SIGNIN: "1", EXCHANGE_PROBE_OPERATOR_UPN: upn };
const nothingRan = run => run.calls.authenticated.length + run.calls.teams.length + run.calls.interactive.length
  + run.calls.checks.length + run.calls.intune.length + run.calls.forwarded.length + run.calls.microsoft.length;

test("interactive sign-in binds the approved identity, takes no token and forwards verified reads", async () => {
  const run = route({ extraEnv: interactiveEnv });
  const response = await run.post(request(TEAMS, { tokens: false }));
  assert.equal(response.status, 202);
  // The token path, its Graph checks and the token collector are not used.
  assert.equal(run.calls.authenticated.length + run.calls.teams.length + run.calls.microsoft.length, 0);
  assert.deepEqual({ ...run.calls.interactive[0].verified }, { tenant, operator, upn });
  const form = run.calls.forwarded[0].body;
  assert.equal(form.has("teamsGraphToken") || form.has("teamsToken"), false);
  const reads = JSON.parse(form.get("teamsReads"));
  assert.deepEqual([reads.verifiedTenantId, reads.verifiedOperatorId], [tenant, operator]);
  // Interactive marker for the Appendix A wording; nothing else is added to the forwarded reads.
  assert.deepEqual(Object.keys(reads).sort(),
    ["authentication", "capturedAt", "responses", "verifiedOperatorId", "verifiedTenantId"]);
  assert.equal(reads.authentication, "interactive");
  const entry = JSON.parse(run.calls.logs[0].replace("[teams-auth] ", ""));
  assert.deepEqual([entry.mode, entry.outcome, entry.stage, entry.teamsPowerShellReached], ["interactive", "approved", "approved-identity", false]);
  assert.equal([upn, tenant, operator].some(value => run.calls.logs[0].includes(value)), false);
  // Mixed with Intune: Teams first, then Intune, for the same approved operator.
  const mixed = route({ extraEnv: interactiveEnv });
  assert.equal((await mixed.post(request(["intune:device-compliance", "teams:meeting-policies"], { intune: true, tokens: false }))).status, 202);
  assert.deepEqual(mixed.calls.order, ["teams", "intune"]);
});

test("interactive sign-in refuses Teams tokens, unapproved selections and missing approved settings before PowerShell", async () => {
  const other = "44444444-4444-4444-4444-444444444444";
  for (const [extraEnv, options, status] of [
    [interactiveEnv, { tokens: true }, 400],
    [interactiveEnv, { tokens: false, intune: true }, 400], // malformed: Intune headers without Intune selection
    [interactiveEnv, { tokens: false, operatorHeader: other }, 403],
    [interactiveEnv, { tokens: false, tenantHeader: other }, 403],
    [{ ...interactiveEnv, EXCHANGE_PROBE_TENANT_ID: other }, { tokens: false, tenantHeader: other }, 403], // report tenant
    [{ TEAMS_INTERACTIVE_SIGNIN: "1" }, { tokens: false }, 403], // no approved UPN
    [{ ...interactiveEnv, EXCHANGE_PROBE_OPERATOR_UPN: "not-a-upn" }, { tokens: false }, 403],
  ]) {
    const run = route({ extraEnv });
    const response = await run.post(request(["teams:guest-access"], options));
    assert.equal(response.status, status, JSON.stringify({ extraEnv, options }));
    assert.equal(nothingRan(run), 0);
    for (const line of run.calls.logs) assert.equal([upn, tenant, operator, other].some(value => line.includes(value)), false);
  }
  // One token field alone is also refused.
  const partial = route({ extraEnv: interactiveEnv });
  const req = request(["teams:guest-access"], { tokens: false });
  const form = await req.formData();
  form.set("teamsToken", "teams-token");
  const headers = Object.fromEntries(req.headers);
  delete headers["content-type"];
  assert.equal((await partial.post(new Request(req.url, { method: "POST", body: form, headers }))).status, 400);
  assert.equal(nothingRan(partial), 0);
});

test("interactive sign-in is off by default and needs the existing Teams server gate", async () => {
  // Default: the token path requires its tokens; a token-less request is refused.
  const off = route({ extraEnv: { EXCHANGE_PROBE_OPERATOR_UPN: upn } });
  assert.equal((await off.post(request(["teams:guest-access"], { tokens: false }))).status, 400);
  assert.equal(nothingRan(off), 0);
  // The interactive switch never authorizes Teams without TEAMS_COLLECTION_ENABLED, nor outside the local runtime.
  for (const run of [route({ enabled: false, extraEnv: interactiveEnv }),
    route({ extraEnv: { ...interactiveEnv, NODE_ENV: "production" } }),
    route({ extraEnv: { ...interactiveEnv, NEXTAUTH_URL: "http://localhost:3001" } })]) {
    const response = await run.post(request(["teams:guest-access"], { tokens: false }));
    assert.notEqual(response.status, 202);
    assert.equal(nothingRan(run), 0);
  }
});

test("TEAMS_CONNECTION_CHECK_ONLY signs in and verifies, then stops before any read, other collector or forwarding", async () => {
  const checkEnv = { ...interactiveEnv, TEAMS_CONNECTION_CHECK_ONLY: "1" };
  const run = route({ extraEnv: checkEnv });
  const response = await run.post(request(["teams:messaging-settings"], { tokens: false }));
  assert.equal(response.status, 409);
  assert.equal((await response.json()).detail, "Microsoft Teams connection check completed: the signed-in account and tenant "
    + "were verified. No configuration was collected.");
  assert.deepEqual({ ...run.calls.checks[0].verified }, { tenant, operator, upn });
  assert.deepEqual(run.calls.order, ["teams-check"]);
  assert.equal(run.calls.interactive.length + run.calls.teams.length + run.calls.intune.length + run.calls.forwarded.length, 0);
  // A failed sign-in or verification is returned as-is; nothing else runs.
  const failed = route({ extraEnv: checkEnv, check: () => { throw new TeamsCollectionError(403,
    "The Microsoft Teams sign-in did not match the approved account and tenant."); } });
  const denied = await failed.post(request(["teams:messaging-settings"], { tokens: false }));
  assert.equal(denied.status, 403);
  assert.equal(failed.calls.interactive.length + failed.calls.forwarded.length, 0);
  // Mixed selections, and the check without interactive sign-in, are refused before any identity check or PowerShell.
  for (const [extraEnv, req] of [
    [checkEnv, request(["intune:device-compliance", "teams:meeting-policies"], { intune: true, tokens: false })],
    [{ TEAMS_CONNECTION_CHECK_ONLY: "1" }, request(["teams:messaging-settings"])],
  ]) {
    const refused = route({ extraEnv });
    assert.equal((await refused.post(req)).status, 400);
    assert.equal(nothingRan(refused) + refused.calls.logs.length, 0);
  }
});
// Dedicated Teams app registration (2026-12-14): the unchanged token path, with tokens accepted only from TEAMS_CLIENT_ID.
const dedicatedClient = "55555555-5555-5555-5555-555555555555";
const dedicatedEnv = { TEAMS_CLIENT_ID: dedicatedClient };

test("dedicated client: token Generate forwards verified reads marked dedicated; token check stops before PowerShell", async () => {
  const run = route({ extraEnv: dedicatedEnv });
  assert.equal((await run.post(request(TEAMS))).status, 202);
  assert.equal(run.calls.authenticated.length, 1);
  assert.equal(run.calls.teams.length, 1, "the existing token collector is reused");
  assert.equal(run.calls.interactive.length + run.calls.checks.length, 0, "never the interactive fallback");
  const form = run.calls.forwarded[0].body;
  assert.equal(form.has("teamsGraphToken") || form.has("teamsToken"), false);
  const reads = JSON.parse(form.get("teamsReads"));
  assert.deepEqual(Object.keys(reads).sort(),
    ["authentication", "capturedAt", "responses", "verifiedOperatorId", "verifiedTenantId"]);
  assert.equal(reads.authentication, "dedicated");
  // TEAMS_TOKEN_CHECK_ONLY with the dedicated client: authentication, then 409 before any collector or forwarding.
  const check = route({ extraEnv: { ...dedicatedEnv, TEAMS_TOKEN_CHECK_ONLY: "1" } });
  const response = await check.post(request(["teams:messaging-settings"]));
  assert.equal(response.status, 409);
  assert.equal((await response.json()).detail, "Microsoft Teams token check completed. No configuration was collected.");
  assert.equal(check.calls.authenticated.length, 1);
  assert.equal(check.calls.teams.length + check.calls.interactive.length + check.calls.intune.length
    + check.calls.forwarded.length, 0);
  // Real authentication: main-client tokens are refused under TEAMS_CLIENT_ID at the claim gate, with no Microsoft request.
  const real = route({ realAuth: true, extraEnv: { ...dedicatedEnv, TEAMS_TOKEN_CHECK_ONLY: "1" } });
  const graphToken = jwt({ aud: "https://graph.microsoft.com", scp: "Organization.Read.All User.Read" });
  assert.equal((await real.post(request(["teams:messaging-settings"], { graphToken, teamsToken: teamsJwt }))).status, 403);
  const entry = JSON.parse(real.calls.logs[0].replace("[teams-auth] ", ""));
  assert.deepEqual([entry.stage, entry.claims.teamsClient, entry.checks.graphClientMatches], ["graph-claims", "dedicated", false]);
  assert.equal(real.calls.microsoft.length + real.calls.teams.length + real.calls.forwarded.length, 0);
  assert.equal(real.calls.logs[0].includes(dedicatedClient) || real.calls.logs[0].includes(client), false);
});

test("dedicated client and interactive sign-in together are refused before authentication or any read", async () => {
  const run = route({ extraEnv: { ...dedicatedEnv, ...interactiveEnv } });
  const response = await run.post(request(TEAMS, { tokens: false }));
  assert.equal(response.status, 503);
  assert.match((await response.json()).detail, /either the dedicated Teams app registration or interactive sign-in/);
  assert.equal(nothingRan(run) + run.calls.logs.length, 0);
  // Non-Teams requests are unaffected by the Teams configuration.
  const other = route({ extraEnv: { ...dedicatedEnv, ...interactiveEnv } });
  assert.equal((await other.post(request(["intune:device-compliance"], { teams: false, intune: true }))).status, 202);
});
