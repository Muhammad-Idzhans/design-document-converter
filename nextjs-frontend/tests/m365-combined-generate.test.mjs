import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";
import { createRequire } from "node:module";
import { PublicClientApplication as RealMsalClient } from "@azure/msal-browser";

// Combined Microsoft 365 Generate (Stage B, owner-approved 2026-12-16): all seven services through the real route and
// the real Exchange-family identity gates. Every collector, the On-Behalf-Of exchange and the renderer are recording
// stubs: nothing here contacts Microsoft, starts PowerShell or renders a document. Synthetic identifiers and unsigned
// synthetic tokens only.
const require = createRequire(import.meta.url);
const compile = path => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const captured = "2026-12-16T00:00:00.000Z";
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const exchangeToken = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com",
  scp: "Exchange.Manage", tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;
const SECRETS = { intune: "intune-token-SECRET", teamsGraph: "teams-graph-token-SECRET", teams: "teams-token-SECRET",
  sharePoint: "api-token-SECRET", privileged: "privileged-sharepoint-token-SECRET" };
const SERVICES = {
  exchange: ["exchange:mail-flow"], defender: ["defender:anti-spam"], purview: ["purview:sensitivity-labels"],
  intune: ["intune:device-compliance"], teams: ["teams:meeting-policies"], sharepoint: ["sharepoint:sharing"],
};
const ALL = ["overview", ...Object.values(SERVICES).flat()];
const VERIFIED = { sharepoint: "SharePoint", teams: "Teams", exchange: "Exchange", defender: "Defender", purview: "Purview",
  intune: "Intune" };
const ENV = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "session",
  ENTRA_RENDER_SECRET: "x".repeat(32), EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
  EXCHANGE_PROBE_OPERATOR_UPN: "operator@example.invalid", NEXT_PUBLIC_AZURE_CLIENT_ID: client,
  EXCHANGE_COLLECTION_ENABLED: "1", DEFENDER_COLLECTION_ENABLED: "1", PURVIEW_COLLECTION_ENABLED: "1",
  DEFENDER_PHASE3H_COLLECTION: "1", SystemRoot: "C:\\Windows" };

// outcome: per service, "timeout" (the worker's own time limit), "denied" or "exit" (any other failure).
function route({ outcome = {}, interactive = false, sharePointOperator = operator, clock = null, stageC, fixture = {}, hosted } = {}) {
  const calls = { order: [], forwarded: [], logs: [], powershell: 0, lock: false, denials: [], refusals: [] };
  const processStub = { env: { ...ENV, ...(stageC ? { M365_STAGE_C: "1" } : {}), ...hosted }, platform: hosted ? "linux" : "win32" };
  const consoleStub = { warn: line => calls.logs.push(String(line)) };
  const nextAuth = { getToken: async () => ({ sub: "owner" }) };
  const connectedOperator = stageC?.binding?.operator;
  const connection = new AbortController();
  if (connectedOperator) stageC = { ...stageC, signal: connection.signal,
    operator: { tenant, operator: connectedOperator, upn: "connected@example.invalid" } };
  const mailFlow = { exports: {}, Buffer, URL, Date, TextDecoder, process: processStub, console: consoleStub,
    require: name => {
      if (name === "../runtime") return runtimeModule(processStub);
      if (name === "next-auth/jwt") return nextAuth;
      // The real gates never start PowerShell; the collectors that would are replaced below.
      if (name === "node:child_process") return { execFile: () => { calls.powershell += 1; throw new Error("no PowerShell"); } };
      return require(name);
    } };
  vm.runInNewContext(compile("../app/api/m365/exchange/mail-flow.ts"), mailFlow);
  const real = mailFlow.exports;
  const { ExchangeCollectionError } = real;
  class TeamsCollectionError extends Error {
    constructor(status, message, denied = false) { super(message); this.status = status; this.denied = denied; }
  }
  class SharePointCollectionError extends Error { constructor(status, message) { super(message); this.status = status; } }
  const exchangeFamily = (service, reads) => async (_request, _token, reportTenant, categories, verified, _signal, refusals) => {
    calls.order.push(`read:${service}`);
    calls.refusals.push(refusals);
    if (outcome[service] === "timeout") throw new ExchangeCollectionError(504, "Did not finish within the time limit.", true);
    if (outcome[service] === "denied") throw new ExchangeCollectionError(403, "The selected operator was denied access.");
    assert.equal(verified?.operator, connectedOperator);
    return { verifiedTenantId: reportTenant, verifiedOperatorId: verified?.operator ?? operator, categories: [...categories], ...(fixture[service] ?? reads) };
  };
  const mailFlowRoute = { ...real,
    requireExchangeFamilyIdentity: (...args) => (calls.order.push("verify:exchange-family"),
      real.requireExchangeFamilyIdentity(...args)),
    readExchangeConfiguration: exchangeFamily("exchange", { results: [] }),
    collectInitialDefenderConfiguration: exchangeFamily("defender", { results: [] }),
    collectPurviewConfiguration: exchangeFamily("purview", { payload: { provenance: "live", results: [] } }) };
  const teamsWorker = async () => (calls.order.push("worker:teams"),
    outcome.teams === "timeout" ? { connected: false, workerError: "timeout" }
      : outcome.teams === "exit" ? { connected: false, workerError: "exit" } : { connected: true });
  const teamsReads = async (worker, signal, capturedAt) => {
    calls.order.push("read:teams");
    const output = await worker({ job: "synthetic" }, signal);
    // The service's own refusal after a confirmed cleanup, as the collector reports it for Stage C only.
    if (outcome.teams === "service-denied") throw new TeamsCollectionError(403, "You do not have access to Microsoft Teams.", true);
    if (output.workerError) throw new TeamsCollectionError(502, "Microsoft Teams did not accept the delegated connection.");
    return { capturedAt, responses: {} };
  };
  const teamsCollector = { TEAMS_CATEGORIES: ["teams:guest-access", "teams:meeting-policies"], TeamsCollectionError,
    runTeamsWorker: teamsWorker,
    collectTeams: async (_graph, _token, _identity, _selected, capturedAt, worker, signal) => teamsReads(worker, signal, capturedAt),
    collectTeamsInteractive: async (_identity, _selected, capturedAt, worker, signal) => teamsReads(worker, signal, capturedAt),
    checkTeamsInteractiveConnection: async () => { throw new Error("not used"); } };
  const teamsIdentity = (selectedTenant, selectedOperator, verified) => {
    calls.order.push("verify:teams");
    assert.equal(verified?.operator, connectedOperator);
    const expected = verified?.operator ?? operator;
    return selectedTenant === tenant && selectedOperator === expected ? { tenant, operator: expected } : null;
  };
  const teamsDelegation = { teamsCollectionEnabled: () => true, teamsInteractiveSignInEnabled: () => interactive,
    teamsAuthenticationConflict: () => false, teamsConnectionCheckOnly: () => false, teamsDedicatedClientId: () => client,
    authenticateTeamsDelegation: async (_graph, _token, _tenant, selectedTenant, selectedOperator, _fetch, _log, verified) =>
      teamsIdentity(selectedTenant, selectedOperator, verified),
    approvedTeamsInteractiveIdentity: (_tenant, selectedTenant, selectedOperator, _log, verified) =>
      teamsIdentity(selectedTenant, selectedOperator, verified) };
  const sharePointCollector = { SHAREPOINT_CATEGORIES: ["sharepoint:active-sites", "sharepoint:deleted-sites",
    "sharepoint:sharing", "sharepoint:access-control"], SharePointCollectionError,
    SHAREPOINT_SOURCES: { "sharepoint:sharing": ["Get-PnPTenant", "Get-PnPTenantSite"],
      "sharepoint:active-sites": ["Get-PnPTenantSite"] },
    collectSharePoint: async (withToken, _selected, capturedAt) => {
      calls.order.push("read:sharepoint");
      if (outcome.sharepoint === "disconnect") connection.abort();
      if (clock) clock.now += 21 * 60 * 1000;  // This read uses up the whole collection time budget.
      if (outcome.sharepoint === "timeout") throw new SharePointCollectionError(504, "Did not finish within the time limit.");
      if (outcome.sharepoint === "exit") throw new SharePointCollectionError(502, "Could not be completed.");
      return withToken(async () => ({ capturedAt, responses: {},
        deniedCommands: outcome.sharepoint === "site-denied" ? ["Get-PnPTenantSite"] : [] }));
    } };
  const obo = { sharePointCollectionEnabled: () => true,
    sharePointCollectionConfiguration: async verified => {
      assert.equal(verified?.operator, connectedOperator);
      return { checks: {}, config: { tenant, operator: verified?.operator ?? sharePointOperator } };
    },
    beginOboRequest: () => (calls.lock ? false : (calls.lock = true)),
    endOboRequest: () => { calls.lock = false; },
    acquireSharePointTokenOnBehalfOf: async token => {
      calls.order.push("obo");
      assert.equal(token, SECRETS.sharePoint);
      return { auth: { outcome: "verified", nextStep: "none" },
        useToken: async task => task(SECRETS.privileged, { tenant, operator: connectedOperator ?? operator }) };
    } };
  class IntuneCollectionError extends Error { constructor(reason) { super(reason); this.reason = reason; } }
  const intuneCollector = { INTUNE_CATEGORIES: ["intune:device-configuration", "intune:device-compliance",
    "intune:app-protection"], IntuneCollectionError, collectIntune: async (_token, selected, capturedAt) => {
      calls.order.push("read:intune");
      // The Intune service refuses the token (HTTP 401) or returns an unapproved continuation link.
      if (outcome.intune === "token" || outcome.intune === "token-lost") throw new IntuneCollectionError("token_rejected");
      if (outcome.intune === "pagination") throw new IntuneCollectionError("pagination");
      if (outcome.intune === "bug") throw new Error("unexpected internal failure with SECRET details");
      return { capturedAt, responses: Object.fromEntries(selected.map(id => [id,
        fixture.intune?.[id] ? { status: fixture.intune[id] } : { value: [] }])) };
    },
    deniedIntuneCategories: (responses, selected) => ({ checked: [...selected],
      denied: selected.filter(id => responses[id]?.status === "permission_denied") }) };
  const intuneDelegation = { verifyIntuneDelegation: (token, reportTenant, selectedTenant, selectedOperator, verified) =>
    (assert.equal(verified?.operator, connectedOperator), calls.order.push("verify:intune"), token === SECRETS.intune && reportTenant === tenant && selectedTenant === tenant
      && selectedOperator === (verified?.operator ?? operator)) };
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, URL, process: processStub, console: consoleStub,
    ...(clock ? { Date: class extends Date { static now() { return clock.now; } } } : {}),
    fetch: async (_url, options) => (calls.order.push("forward"), calls.forwarded.push(options),
      Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 })),
    require: name => {
      if (name === "next-auth/jwt") return nextAuth;
      if (name === "../public-dns") return { publicDnsLookupEnabled: () => false };
      if (name === "../stage-c") return { stageCRequestAllowed: () => Boolean(stageC),
        STAGE_C_BINDING_HEADER: "X-M365-Verified-Binding", STAGE_C_TOKEN_HEADER: "X-M365-Graph-Token",
        recordAccessDenials: (_session, _signal, checked, denied) => calls.denials.push([Array.from(checked), Array.from(denied)]),
        verifyStageCBinding: async (_request, session, bearer) => {
          calls.order.push(bearer ? "verify:intune-graph" : "verify:connection");
          // A second verification of the Intune token (after the service refused it) can fail: the token is no longer valid.
          if (bearer && calls.order.filter(step => step === "verify:intune-graph").length > 1 && outcome.intune === "token-lost") {
            return { status: "reconnect" };
          }
          assert.equal(session.sub, "owner");
          return stageC;
        } };
      if (name === "@/lib/entra-graph-collection") return { SECTIONS: { overview: {} },
        entraGraphReader: () => null, collectEntraSnapshot: async (_read, boundTenant, _captured, selected) => {
          assert.equal(boundTenant, tenant);
          return selected.map(category => ({ category, result: { status: fixture.entra?.[category] ?? "captured", data: [{ id: tenant }] } }));
        },
        deniedEntraCategories: (rows, selected) => ({ checked: [...selected],
          denied: selected.filter(category => rows.filter(row => row.category === category)
            .every(row => row.result.status === "permission_denied")) }) };
      if (name === "../../exchange/mail-flow") return mailFlowRoute;
      if (name === "../../intune/controlled-generate/collector") return intuneCollector;
      if (name === "../../intune/controlled-generate/delegation") return intuneDelegation;
      if (name === "../../teams/collector") return teamsCollector;
      if (name === "../../teams/delegation") return teamsDelegation;
      if (name === "../../sharepoint/collector") return sharePointCollector;
      if (name === "../../sharepoint/obo-auth") return obo;
      throw new Error(`unexpected module ${name}`);
    } };
  vm.runInNewContext(compile("../app/api/m365/entra/generate/route.ts"), context);
  return { post: context.exports.POST, calls };
}

test("Stage C uses all seven collectors and only the server builds the authoritative snapshot", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC });
  const response = await fixture.post(request(ALL, { stageC: true }));
  assert.equal(response.status, 202, JSON.stringify(await response.json()));
  assert.deepEqual(reads(fixture.calls), READ_ALL.filter(step => step !== "worker:teams"));
  const [forward] = fixture.calls.forwarded;
  assert.deepEqual(JSON.parse(forward.headers["X-M365-Verified-Binding"]), { tenant, operator });
  assert.equal(JSON.parse(forward.body.get("snapshot")).rows[0].category, "overview");
  assert.equal(forward.headers["X-M365-Graph-Token"], undefined);
  assertNothingLeaked(fixture.calls, exchangeToken());
  assert.equal((await fixture.post(request(ALL))).status, 400); // No browser-provided configuration.
  assert.equal((await fixture.post(request(["overview"], { stageC: true,
    headers: { "X-M365-Verified-Binding": JSON.stringify(stageC.binding) } }))).status, 403);
  assert.equal(fixture.calls.forwarded.length, 1);
});

test("one request shares a single in-request refusal record across the Exchange-family collectors and keeps none between requests", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const first = route({ stageC });
  assert.equal((await first.post(request(ALL, { stageC: true }))).status, 202);
  const [exchange, defender, purview] = first.calls.refusals;
  assert.deepEqual(first.calls.refusals.map(item => Object.keys(item)), [[], [], []]);
  assert.ok(exchange === defender && defender === purview, "the three collectors share one record");
  const second = route({ stageC });
  assert.equal((await second.post(request(ALL, { stageC: true }))).status, 202);
  assert.ok(second.calls.refusals[0] !== exchange, "a new request starts with no remembered refusal");
});

test("Stage C remembers only what Microsoft refused, for the verified connection, and never for Stage B", async () => {
  const selected = ["overview", "exchange:mail-flow", "exchange:mailboxes", "exchange:groups", "defender:anti-spam",
    "defender:dkim", "purview:sensitivity-labels", "purview:dlp-policies", "intune:device-configuration", "intune:device-compliance"];
  const refused = { entra: { overview: "permission_denied" },
    exchange: { transport: "permission_denied", organization: "permission_denied", mailboxes: "ok",
      groups: { "Get-DistributionGroup": "ok", "Get-UnifiedGroup": "permission_denied", "Get-DynamicDistributionGroup": "permission_denied" },
      sources: {} },
    defender: { payload: { serviceId: "defender", results: [
      { categoryId: "defender:anti-spam", command: "A", status: "permission_denied" },
      { categoryId: "defender:anti-spam", command: "B", status: "permission_denied" },
      { categoryId: "defender:dkim", command: "C", status: "retrieval_failed" }] } },
    purview: { payload: { provenance: "live", results: [
      { categoryId: "purview:sensitivity-labels", command: "D", status: "captured" },
      { categoryId: "purview:dlp-policies", command: "E", status: "permission_denied" }] } },
    intune: { "intune:device-configuration": "permission_denied" } };
  const stageC = { status: "verified", binding: { tenant, operator } };
  const union = (calls, index) => [...new Set(calls.denials.flatMap(item => item[index]))].sort();
  const fixture = route({ stageC, fixture: refused });
  const response = await fixture.post(request(selected, { stageC: true }));
  assert.equal(response.status, 202, await response.clone().text());
  // Denied only where every read of the category was refused: a partly readable group, a readable mailbox inventory and a
  // failure of unknown cause (retrieval_failed) are not denials.
  assert.deepEqual(union(fixture.calls, 1), ["defender:anti-spam", "exchange:mail-flow", "intune:device-configuration",
    "overview", "purview:dlp-policies"]);
  assert.deepEqual(union(fixture.calls, 0), [...selected].sort());
  // The same categories read normally on a later request clear the memory.
  const readable = { entra: {}, intune: {},
    exchange: { ...refused.exchange, transport: "ok", organization: "ok",
      groups: { "Get-DistributionGroup": "ok", "Get-UnifiedGroup": "ok", "Get-DynamicDistributionGroup": "ok" } },
    defender: { payload: { results: refused.defender.payload.results.map(item => ({ ...item, status: "captured" })) } },
    purview: { payload: { results: refused.purview.payload.results.map(item => ({ ...item, status: "captured" })) } } };
  const later = route({ stageC, fixture: readable });
  assert.equal((await later.post(request(selected, { stageC: true }))).status, 202);
  assert.deepEqual(union(later.calls, 1), []);
  assert.deepEqual(union(later.calls, 0), [...selected].sort());
  // Without a verified connection (Stage B) nothing is remembered.
  const stageB = route({ fixture: refused });
  assert.equal((await stageB.post(request(ALL))).status, 202);
  assert.deepEqual(stageB.calls.denials, []);
  // An Intune HTTP 401 is a token matter: Intune is excluded, but never remembered as a denial.
  const token = route({ stageC, outcome: { intune: "token" }, fixture: { ...refused, intune: {} } });
  assert.equal((await token.post(request(selected, { stageC: true }))).status, 202);
  assert.ok(!union(token.calls, 0).some(category => category.startsWith("intune:")));
});

test("Stage C isolates an Intune service refusal of a still-verified token and keeps every other service", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC, outcome: { intune: "token" } });
  const response = await fixture.post(request(ALL, { stageC: true }));
  assert.equal(response.status, 202, await response.clone().text());
  const [forward] = fixture.calls.forwarded;
  assert.deepEqual(JSON.parse(forward.body.get("selected")), ALL.filter(key => !key.startsWith("intune:")));
  assert.deepEqual(JSON.parse(forward.body.get("serviceFailures")),
    [{ service: "intune", reason: "authorization_unavailable", categories: SERVICES.intune }]);
  assert.equal(forward.body.get("intuneReads"), null);
  assert.equal(forward.headers["X-M365-Verified-Intune"], undefined);
  assert.ok(forward.body.get("exchangeReads") && forward.body.get("purviewReads"));
  assertNothingLeaked(fixture.calls, exchangeToken());
});

test("one request with SharePoint omitted, Teams denied and Intune refused still generates every authorized service", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC, outcome: { teams: "service-denied", intune: "token" } });
  const response = await fixture.post(request(ALL, { stageC: true, omitSharePoint: true }));
  assert.equal(response.status, 202, await response.clone().text());
  const [forward] = fixture.calls.forwarded;
  assert.deepEqual(JSON.parse(forward.body.get("serviceFailures")).map(item => [item.service, item.reason]),
    [["sharepoint", "authorization_unavailable"], ["teams", "access_denied"], ["intune", "authorization_unavailable"]]);
  assert.deepEqual(JSON.parse(forward.body.get("selected")),
    ["overview", ...SERVICES.exchange, ...SERVICES.defender, ...SERVICES.purview]);
  for (const field of ["exchangeReads", "defenderReads", "purviewReads"]) assert.ok(forward.body.get(field), field);
  for (const field of ["intuneReads", "teamsReads", "sharePointReads"]) assert.equal(forward.body.get(field), null, field);
  assertNothingLeaked(fixture.calls, exchangeToken());
});

test("genuine security and integrity failures still stop the whole request in Stage C", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const cases = [
    // The Intune token no longer verifies after the service refused it: expired, revoked or another account.
    ["intune token lost", { intune: "token-lost" }, {}, 401],
    // Response integrity (an unapproved continuation link) is not an access question.
    ["intune pagination", { intune: "pagination" }, {}, 502],
    // An unexpected internal error is never swallowed as "unavailable".
    ["intune internal error", { intune: "bug" }, {}, 502],
    // A refusal from the Exchange family collectors (their own identity or cleanup checks) remains fail-closed.
    ["exchange denied", { exchange: "denied", intune: "token" }, {}, 403],
    ["teams worker exit", { teams: "exit" }, {}, 502],
  ];
  for (const [name, outcome, options, status] of cases) {
    const run = route({ stageC, outcome });
    const response = await run.post(request(ALL, { stageC: true, ...options }));
    assert.equal(response.status, status, name);
    const text = JSON.stringify(await response.json());
    assert.doesNotMatch(text, /SECRET|intune-token/i, name);
    assert.equal(run.calls.forwarded.length, 0, name);
  }
  // Without a verified connection (Stage B) an Intune token refusal is a closed failure with a clear message.
  const legacy = route({ outcome: { intune: "token" } });
  const refused = await legacy.post(request(ALL));
  assert.equal(refused.status, 502);
  assert.match((await refused.json()).detail, /Intune rejected the delegated token/);
  assert.equal(legacy.calls.forwarded.length, 0);
});

test("Stage C refuses an unbound application request or workload operator before collection", async () => {
  const denied = route({ stageC: { status: "unverified" } });
  assert.equal((await denied.post(request(ALL, { stageC: true }))).status, 403);
  assert.deepEqual(reads(denied.calls), []);
  const changed = route({ stageC: { status: "verified", binding: { tenant, operator } } });
  assert.equal((await changed.post(request(ALL, { stageC: true,
    headers: { "x-sharepoint-selected-operator": other } }))).status, 403);
  assert.deepEqual(reads(changed.calls), []);
});

test("Stage C runs all workloads for the dynamically bound colleague with a distinct local operator pin", async () => {
  const stageC = { status: "verified", binding: { tenant, operator: other } };
  const fixture = route({ stageC });
  const response = await fixture.post(request(ALL, { stageC: true, selectedOperator: other,
    token: exchangeToken({ oid: other }) }));
  assert.equal(response.status, 202, JSON.stringify(await response.json()));
  assert.deepEqual(reads(fixture.calls), READ_ALL.filter(step => step !== "worker:teams"));
  const [forward] = fixture.calls.forwarded;
  assert.deepEqual(JSON.parse(forward.headers["X-M365-Verified-Binding"]), { tenant, operator: other });
  assert.equal(JSON.parse(forward.body.get("sharePointReads")).verifiedOperatorId, other);
  assert.equal(JSON.parse(forward.body.get("intuneReads")).verifiedOperatorId, other);
});

test("Stage C disconnect during a service read stops later collection and never creates a task", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC, outcome: { sharepoint: "disconnect" } });
  assert.equal((await fixture.post(request(ALL, { stageC: true }))).status, 401);
  assert.deepEqual(reads(fixture.calls), ["obo", "read:sharepoint"]);
  assert.equal(fixture.calls.forwarded.length, 0);
});

test("Stage C preserves a SharePoint browser omission without requesting OBO or trusting a permission claim", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC });
  const response = await fixture.post(request(ALL, { stageC: true, omitSharePoint: true }));
  assert.equal(response.status, 202, await response.clone().text());
  const [forward] = fixture.calls.forwarded;
  assert.deepEqual(JSON.parse(forward.body.get("selected")), ALL.filter(key => !key.startsWith("sharepoint:")));
  assert.deepEqual(JSON.parse(forward.body.get("serviceFailures")),
    [{ service: "sharepoint", reason: "authorization_unavailable", categories: SERVICES.sharepoint }]);
  assert.equal(forward.headers["X-M365-Service-Failures"], "1");
  assert.equal(forward.headers["X-M365-Verified-SharePoint"], undefined);
  assert.deepEqual(fixture.calls.denials.flatMap(item => item[1]), []); // An omission is never remembered as a denial.
  assert.equal(fixture.calls.order.includes("obo"), false);
  assertNothingLeaked(fixture.calls, exchangeToken());

  for (const [selection, options, status] of [
    [ALL, { omitSharePoint: true }, 400],
    [ALL, { stageC: true, headers: { "x-m365-sharepoint-omission": "1" } }, 400],
    [ALL, { stageC: true, omitSharePoint: true, headers: { "x-m365-sharepoint-omission": "denied" } }, 400],
    [SERVICES.sharepoint, { stageC: true, omitSharePoint: true }, 400],
    [["overview"], { stageC: true, omitSharePoint: true }, 400],
    [ALL, { stageC: true, omitSharePoint: true, headers: { "x-exchange-selected-operator": other } }, 403],
  ]) {
    const run = route(options.stageC ? { stageC } : {});
    assert.equal((await run.post(request(selection, options))).status, status);
    assert.equal(run.calls.forwarded.length, 0);
    assert.equal(run.calls.order.includes("obo"), false);
  }
});

test("only a category whose required reads were all denied becomes a Stage C denial", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC, outcome: { sharepoint: "site-denied" } });
  const response = await fixture.post(request([...ALL, "sharepoint:active-sites"], { stageC: true }));
  assert.equal(response.status, 202, await response.clone().text());
  assert.deepEqual(fixture.calls.denials.filter(item => item[0].some(category => category.startsWith("sharepoint:"))),
    [[["sharepoint:active-sites", "sharepoint:sharing"], ["sharepoint:active-sites"]]]);
  assert.deepEqual(fixture.calls.denials.flatMap(item => item[1]), ["sharepoint:active-sites"]);
});

test("Stage C excludes Teams on the service's own refusal and keeps every other Teams failure fail-closed", async () => {
  const stageC = { status: "verified", binding: { tenant, operator } };
  const fixture = route({ stageC, outcome: { teams: "service-denied" } });
  const response = await fixture.post(request(ALL, { stageC: true }));
  assert.equal(response.status, 202, await response.clone().text());
  const [forward] = fixture.calls.forwarded;
  assert.deepEqual(JSON.parse(forward.body.get("selected")), ALL.filter(key => !key.startsWith("teams:")));
  assert.deepEqual(JSON.parse(forward.body.get("serviceFailures")),
    [{ service: "teams", reason: "access_denied", categories: SERVICES.teams }]);
  assert.equal(forward.body.has("teamsReads"), false);
  assert.equal(forward.headers["X-M365-Verified-Teams"], undefined);
  assert.equal(forward.headers["X-M365-Service-Failures"], "1");
  const teams = ["teams:guest-access", "teams:meeting-policies"];
  assert.deepEqual(fixture.calls.denials.filter(([checked]) => checked.some(key => key.startsWith("teams:"))), [[teams, teams]]);
  assert.ok(fixture.calls.order.includes("read:exchange"), "the other services were still collected");
  assertNothingLeaked(fixture.calls, exchangeToken());
  // Outside Stage C, with only Teams selected, or for any other Teams failure: nothing is forwarded.
  for (const [options, selection, status] of [
    [{ outcome: { teams: "service-denied" } }, ALL, 403], [{ stageC, outcome: { teams: "service-denied" } }, SERVICES.teams, 403],
    [{ stageC, outcome: { teams: "exit" } }, ALL, 502], [{ stageC, outcome: { teams: "timeout" } }, ALL, 502],
  ]) {
    const run = route(options);
    assert.equal((await run.post(request(selection, { stageC: Boolean(options.stageC) }))).status, status, JSON.stringify(options.outcome));
    assert.equal(run.calls.forwarded.length, 0);
  }
});

// The browser's request for the selected categories: one Client Tenant Connection (tenant and operator) for every
// service, each service's token, and its selection headers. Overrides change one header or the snapshot tenant.
function request(selected, { interactive = false, headers: changed = {}, snapshotTenant = tenant, token = exchangeToken(),
  signal, stageC = false, selectedOperator = operator, omitSharePoint = false } = {}) {
  const services = new Set(selected.map(key => key.split(":")[0]));
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  form.set("selected", JSON.stringify(selected));
  if (!stageC) form.set("snapshot", JSON.stringify({ tenant: snapshotTenant, captured, rows: [] }));
  const headers = { host: "localhost:3000", origin: "http://localhost:3000", "sec-fetch-site": "same-origin" };
  const bind = service => Object.assign(headers, { [`x-${service}-selected-tenant`]: tenant,
    [`x-${service}-selected-operator`]: selectedOperator });
  if (["exchange", "defender", "purview"].some(service => services.has(service))) {
    form.set("exchangeToken", token);
    bind("exchange");
  }
  if (services.has("intune")) { form.set("intuneToken", SECRETS.intune); bind("intune"); }
  if (services.has("teams")) {
    if (!interactive) { form.set("teamsGraphToken", SECRETS.teamsGraph); form.set("teamsToken", SECRETS.teams); }
    bind("teams");
  }
  if (services.has("sharepoint") && !omitSharePoint) { form.set("sharePointToken", SECRETS.sharePoint); bind("sharepoint"); }
  if (omitSharePoint) headers["x-m365-sharepoint-omission"] = "1";
  Object.assign(headers, changed);
  return new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST", body: form, headers, signal });
}

const serialize = form => JSON.stringify([...form.entries()].map(([key, value]) => [key, String(value)]));
function assertNothingLeaked(calls, token) {
  const text = calls.logs.join("\n") + calls.forwarded.map(item => serialize(item.body) + JSON.stringify(item.headers)).join("");
  for (const secret of [token, ...Object.values(SECRETS)]) assert.equal(text.includes(secret), false, "a token was forwarded or logged");
  for (const item of calls.forwarded) {
    for (const field of ["exchangeToken", "intuneToken", "teamsGraphToken", "teamsToken", "sharePointToken"]) {
      assert.equal(item.body.has(field), false, field);
    }
  }
}
const reads = calls => calls.order.filter(step => step.startsWith("read:") || step === "obo" || step === "forward");
const VERIFY_ALL = ["verify:intune", "verify:exchange-family", "verify:teams"];
const READ_ALL = ["obo", "read:sharepoint", "read:teams", "worker:teams", "read:exchange", "read:defender", "read:purview",
  "read:intune", "forward"];

test("all seven services: every identity is bound before any read, each service is read once, no token is forwarded", async () => {
  const token = exchangeToken();
  const { post, calls } = route();
  const response = await post(request(ALL, { token }));
  assert.equal(response.status, 202, await response.clone().text());
  assert.deepEqual(calls.order, [...VERIFY_ALL, ...READ_ALL]);
  const [forwarded] = calls.forwarded;
  assert.deepEqual(JSON.parse(forwarded.body.get("selected")), ALL);
  for (const name of Object.values(VERIFIED)) assert.equal(forwarded.headers[`X-M365-Verified-${name}`], "1", name);
  for (const field of ["exchangeReads", "defenderReads", "purviewReads", "intuneReads", "teamsReads", "sharePointReads"]) {
    assert.ok(forwarded.body.has(field), field);
  }
  assert.equal(forwarded.body.has("serviceFailures"), false);
  assert.equal("X-M365-Service-Failures" in forwarded.headers, false);
  assertNothingLeaked(calls, token);
  assert.equal(calls.lock, false);
  assert.equal(calls.powershell, 0);
});

test("hosted site: all seven services with Alert Policies, DLP and a Purview group filter in one document", async () => {
  const host = "site.example.invalid";
  const hosted = { NODE_ENV: "production", M365_HOSTED_COLLECTION: "1", WEBSITE_HOSTNAME: host, NEXTAUTH_URL: "https://" + host,
    M365_ALLOWED_TENANTS: tenant, ALERT_POLICY_COLLECTION_ENABLED: "1", ALERT_POLICY_HOSTED_COLLECTION: "1", PURVIEW_HOSTED_COLLECTION: "1" };
  const stageC = { status: "verified", binding: { tenant, operator } };
  const selected = [...ALL, "exchange:alert-policies", "purview:dlp-policies"];
  const groups = ["purview-group:shared:m4d", "purview-group:shared:data-ai"];
  const send = (fixture, keys) => fixture.post(request(keys, { stageC: true, headers: { host, origin: "https://" + host } }));
  const fixture = route({ stageC, hosted });
  const response = await send(fixture, [...selected, ...groups]);
  assert.equal(response.status, 202, await response.clone().text());
  assert.deepEqual(reads(fixture.calls), READ_ALL.filter(step => step !== "worker:teams"));
  const [{ body, headers }] = fixture.calls.forwarded;
  // The rules belong to the policies. The filter is a report option, never a category or a reduced read.
  assert.deepEqual(JSON.parse(body.get("selected")), [...selected, "purview:dlp-rules"]);
  assert.deepEqual(JSON.parse(body.get("purviewReads")).reportGroups, ["m4d", "data-ai"]);
  assert.deepEqual(JSON.parse(body.get("purviewReads")).categories, ["purview:sensitivity-labels", "purview:dlp-policies", "purview:dlp-rules"]);
  assert.deepEqual(JSON.parse(body.get("exchangeReads")).categories, ["exchange:mail-flow", "exchange:alert-policies"]);
  for (const name of Object.values(VERIFIED)) assert.equal(headers[`X-M365-Verified-${name}`], "1", name);
  assert.equal(body.has("serviceFailures"), false);
  assertNothingLeaked(fixture.calls, exchangeToken());
  // Without a filter nothing about groups is sent.
  const whole = route({ stageC, hosted });
  assert.equal((await send(whole, selected)).status, 202);
  assert.equal("reportGroups" in JSON.parse(whole.calls.forwarded[0].body.get("purviewReads")), false);
  // Purview without its hosted switch stops the request before any read: a selected service is never left out silently.
  const closed = route({ stageC, hosted: { ...hosted, PURVIEW_HOSTED_COLLECTION: undefined } });
  assert.equal((await send(closed, selected)).status, 503);
  assert.deepEqual(reads(closed.calls), []);
});

test("one Client Tenant Connection: a different tenant or operator for any service stops all seven before any read", async () => {
  const one = /must use the same Client Tenant Connection account and tenant/;
  const bound = /Exchange token could not be bound to the approved delegated account/;
  const cases = [
    ["x-intune-selected-operator", { headers: { "x-intune-selected-operator": other } }, one],
    ["x-teams-selected-tenant", { headers: { "x-teams-selected-tenant": other } }, one],
    ["x-exchange-selected-operator", { headers: { "x-exchange-selected-operator": other } }, one],
    ["x-sharepoint-selected-tenant", { headers: { "x-sharepoint-selected-tenant": other } }, one],
    ["snapshot tenant", { snapshotTenant: other }, one],
    // The real Exchange-family gate: a token for another tenant or operator is refused before any service is read.
    ["exchange token tenant", { token: exchangeToken({ tid: other }) }, bound],
    ["exchange token operator", { token: exchangeToken({ oid: other }) }, bound],
  ];
  for (const [name, options, detail] of cases) {
    const { post, calls } = route();
    const response = await post(request(ALL, options));
    assert.equal(response.status, 403, name);
    assert.match((await response.json()).detail, detail, name);
    assert.deepEqual(reads(calls), [], name);
    assert.equal(calls.lock, false, name);
  }
  // The approved SharePoint operator must be the selected Client Tenant Connection account.
  const { post, calls } = route({ sharePointOperator: other });
  const response = await post(request(ALL));
  assert.equal(response.status, 403);
  assert.match((await response.json()).detail, /selected account is not approved for SharePoint & OneDrive collection/);
  assert.deepEqual(reads(calls), []);
});

test("a terminated worker fails the entire combined request without forwarding collected services", async () => {
  for (const service of ["sharepoint", "teams", "exchange", "defender", "purview"]) {
    const token = exchangeToken();
    const { post, calls } = route({ outcome: { [service]: "timeout" } });
    const response = await post(request(ALL, { token }));
    assert.equal(response.status, service === "teams" ? 502 : 504, service);
    assert.equal(calls.forwarded.length, 0, service);
    assert.doesNotMatch((await response.json()).detail, /partially complete|Not available/, service);
    assertNothingLeaked(calls, token);
    assert.equal(calls.lock, false);
  }
});

test("a worker timeout also stops a smaller combined selection", async () => {
  const selected = [...SERVICES.teams, ...SERVICES.exchange];
  const { post, calls } = route({ outcome: { teams: "timeout", exchange: "timeout" } });
  const response = await post(request(selected));
  assert.equal(response.status, 502);
  assert.deepEqual(reads(calls), ["read:teams"]);
  assert.equal(calls.forwarded.length, 0);
});

test("the collection time budget: services that cannot start in time are left out as time_limit", async () => {
  const clock = { now: Date.parse(captured) };
  const { post, calls } = route({ clock });
  const response = await post(request(ALL));
  assert.equal(response.status, 202, await response.clone().text());
  // SharePoint used up the budget: no later service is read, and each is named.
  assert.deepEqual(reads(calls), ["obo", "read:sharepoint", "forward"]);
  const [forwarded] = calls.forwarded;
  assert.deepEqual(JSON.parse(forwarded.body.get("selected")), ["overview", ...SERVICES.sharepoint]);
  assert.deepEqual(JSON.parse(forwarded.body.get("serviceFailures")).map(item => [item.service, item.reason]),
    [["teams", "time_limit"], ["exchange", "time_limit"], ["defender", "time_limit"], ["purview", "time_limit"],
      ["intune", "time_limit"]]);
  assert.equal(calls.lock, false);
});

test("every other failure fails closed for the whole request: nothing is forwarded", async () => {
  const cases = [
    ["teams worker exit", { outcome: { teams: "exit" } }, 502],
    ["exchange denied", { outcome: { exchange: "denied" } }, 403],
    ["purview denied", { outcome: { purview: "denied" } }, 403],
    ["sharepoint failure", { outcome: { sharepoint: "exit" } }, 502],
    // Interactive Teams: the time limit also ends an unfinished sign-in, which is never an ordinary timeout.
    ["interactive teams timeout", { outcome: { teams: "timeout" }, interactive: true }, 502],
  ];
  for (const [name, options, status] of cases) {
    const { post, calls } = route(options);
    const response = await post(request(ALL, { interactive: options.interactive }));
    assert.equal(response.status, status, name);
    assert.doesNotMatch((await response.json()).detail, /stopped at|could not be prepared/, name);
    assert.equal(calls.forwarded.length, 0, name);
    assert.equal(calls.lock, false, name);
  }
});

test("a single service, or a cancelled request, is never generated as partial", async () => {
  let run = route({ outcome: { exchange: "timeout" } });
  let response = await run.post(request(SERVICES.exchange));
  assert.equal(response.status, 504);
  assert.equal(run.calls.forwarded.length, 0);
  // The browser cancels while Teams is running: its stopped worker is not an ordinary timeout.
  const controller = new AbortController();
  run = route({ outcome: { teams: "timeout" } });
  const cancelled = request(ALL, { signal: controller.signal });
  const worker = run.calls.order;
  const push = worker.push.bind(worker);
  worker.push = step => (step === "worker:teams" && controller.abort(), push(step));
  response = await run.post(cancelled);
  assert.equal(response.status, 502);
  assert.match((await response.json()).detail, /Microsoft Teams did not accept the delegated connection/);
  assert.equal(run.calls.forwarded.length, 0);
  assert.equal(run.calls.lock, false);
});

// The browser helper with SharePoint and every other token-based service (the approved Client Tenant Connection only;
// MSAL is a recording stub, so no sign-in window, Graph request or Microsoft endpoint is involved).
// The Entra-only request, built by hand so a field name can also be sent unquoted.
function entraOnly(extra = "") {
  const boundary = "entra-only-test";
  const part = (name, value) => `--${boundary}\r\nContent-Disposition: form-data; ${name}\r\n\r\n${value}\r\n`;
  const body = part('name="projectTitle"', "Synthetic") + part('name="clientName"', "Client")
    + part('name="selected"', JSON.stringify(["overview"]))
    + part('name="snapshot"', JSON.stringify({ tenant, captured, rows: [] })) + extra + `--${boundary}--\r\n`;
  return { body, part, request: () => new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST",
    body, headers: { "content-type": `multipart/form-data; boundary=${boundary}`, host: "localhost:3000",
      origin: "http://localhost:3000", "sec-fetch-site": "same-origin" } }) };
}

test("an Entra-only request is forwarded unparsed, so a token field in it, quoted or not, is refused", async () => {
  const control = route();
  assert.equal((await control.post(entraOnly().request())).status, 202);
  assert.equal(control.calls.forwarded.length, 1);
  const { part } = entraOnly();
  for (const field of ["exchangeToken", "intuneToken", "teamsGraphToken", "teamsToken", "sharePointToken"]) {
    for (const name of [`name="${field}"`, `name=${field}`, `name = "${field}"`]) {
      const { post, calls } = route();
      const response = await post(entraOnly(part(name, "token-SECRET")).request());
      assert.equal(response.status, 400, name);
      assert.match((await response.json()).detail, /Submit a valid Microsoft 365 export request/, name);
      assert.deepEqual([calls.forwarded.length, reads(calls).length], [0, 0], name);
    }
  }
});

function browserHelper({ accountAfterTeams, switchDuring, sharePointFailure, sharePointResult, teamsFailure, intuneFailure, exchangeFailure, exchangeResult } = {}) {
  const calls = { tokens: [], popups: 0, posts: [], diagnostics: [] };
  const account = { homeAccountId: `${operator}.${tenant}`, localAccountId: operator, tenantId: tenant,
    username: "operator@example.invalid", idTokenClaims: { oid: operator, tid: tenant } };
  let activeAccount = account;
  const issued = (label, scopes = []) => ({ accessToken: `${label}-token`, tenantId: tenant, account, scopes });
  const label = scopes => scopes.some(scope => scope.includes("DeviceManagement")) ? "intune"
    : scopes.some(scope => scope.includes("outlook.office365.com")) ? "exchange"
      : scopes.some(scope => scope.startsWith("api://")) ? "sharepoint" : "other";
  const msalInstance = { getActiveAccount: () => activeAccount,
    acquireTokenSilent: async request => {
      const service = label(request.scopes);
      calls.tokens.push(service);
      if (service === "sharepoint" && sharePointFailure) throw sharePointFailure;
      if (service === "intune" && intuneFailure) throw intuneFailure;
      if (service === "exchange" && exchangeFailure) throw exchangeFailure;
      if (service === "sharepoint" && sharePointResult) return { ...issued("sharepoint"), ...sharePointResult };
      if (service === switchDuring) activeAccount = { ...account, idTokenClaims: { oid: other, tid: tenant } };
      return { ...issued(service, service === "exchange" ? ["https://outlook.office365.com/Exchange.Manage"] : []),
        ...(service === "exchange" && exchangeResult) };
    },
    acquireTokenPopup: async () => { calls.popups += 1; throw new Error("no sign-in window in this test"); } };
  class PublicClientApplication {
    constructor(options) { calls.teamsCache = options.cache; }
    async initialize() {}
    async ssoSilent() { calls.tokens.push("teams-graph"); if (teamsFailure) throw teamsFailure; return issued("teams-graph"); }
    async acquireTokenSilent() { calls.tokens.push("teams-admin"); return issued("teams-admin"); }
    async acquireTokenPopup() { calls.popups += 1; throw new Error("no sign-in window in this test"); }
    async clearCache() {
      if (accountAfterTeams === null) activeAccount = null;
      else if (accountAfterTeams) activeAccount = { ...account, ...accountAfterTeams };
    }
  }
  const env = { NODE_ENV: "development", NEXT_PUBLIC_EXCHANGE_TOKEN_PROBE: "1", NEXT_PUBLIC_DEFENDER_COLLECTION: "1",
    NEXT_PUBLIC_PURVIEW_COLLECTION: "1", NEXT_PUBLIC_TEAMS_COLLECTION: "1", NEXT_PUBLIC_TEAMS_CLIENT_ID: client,
    NEXT_PUBLIC_SHAREPOINT_COLLECTION: "1", NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: other };
  const submit = async (url, options) => {
    calls.posts.push({ url, headers: options.headers, fields: [...options.body.keys()] });
    return Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 });
  };
  const context = { exports: {}, process: { env }, console: { warn: (...args) => calls.diagnostics.push(args) },
    URL, FormData, Response, Headers, AbortSignal, Buffer,
    window: { location: { origin: "http://localhost:3000", hostname: "localhost" } },
    fetch: submit,
    require: name => {
      if (name === "@azure/msal-browser") return { CacheLookupPolicy: { RefreshToken: 3 },
        InteractionRequiredAuthError: class extends Error {}, LogLevel: { Error: 0 }, PublicClientApplication };
      if (name === "@/lib/msal") return { msalInstance };
      if (name === "./entra-graph-collection") {
        const shared = { ...context, exports: {} };
        vm.runInNewContext(compile("../lib/entra-graph-collection.ts"), shared);
        return shared.exports;
      }
      throw new Error(`unexpected module ${name}`);
    } };
  vm.runInNewContext(compile("../lib/entra-final-config.ts"), context);
  return { start: context.exports.startEntraGeneration, access: context.exports,
    startStageC: (tenant, form, signal) => context.exports.startEntraGeneration(tenant, form, signal, submit), calls };
}

test("browser: SharePoint with the other services, one request, SharePoint authorized last, no sign-in window", async () => {
  const { start, calls } = browserHelper();
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  const selected = [...SERVICES.exchange, ...SERVICES.defender, ...SERVICES.purview, ...SERVICES.intune,
    ...SERVICES.teams, ...SERVICES.sharepoint];
  form.set("selected", JSON.stringify(selected));
  assert.equal(await start(tenant, form, new AbortController().signal), "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa");
  // Intune, dedicated Teams and Exchange first; the short-lived SharePoint API token last, just before the request.
  assert.deepEqual(calls.tokens, ["intune", "teams-graph", "teams-admin", "exchange", "sharepoint"]);
  assert.equal(calls.popups, 0);
  assert.equal(calls.posts.length, 1);
  const [post] = calls.posts;
  assert.equal(post.url, "/api/m365/entra/generate");
  for (const service of ["Exchange", "Intune", "Teams", "SharePoint"]) {
    assert.equal(post.headers[`X-${service}-Selected-Tenant`], tenant, service);
    assert.equal(post.headers[`X-${service}-Selected-Operator`], operator, service);
  }
  assert.deepEqual(post.fields.filter(field => field.endsWith("Token")).sort(),
    ["exchangeToken", "intuneToken", "sharePointToken", "teamsGraphToken", "teamsToken"]);
  // The tokens leave the form as soon as the request is sent.
  assert.deepEqual([...form.keys()].filter(field => field.endsWith("Token")), []);
});

test("browser: a rehydrated MSAL tenant profile with the same verified operator reaches one combined request", async () => {
  const { start, calls } = browserHelper({ accountAfterTeams: { localAccountId: other } });
  const form = new FormData();
  form.set("selected", JSON.stringify([...SERVICES.exchange, ...SERVICES.intune, ...SERVICES.teams]));
  assert.equal(await start(tenant, form, new AbortController().signal), "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa");
  assert.deepEqual(calls.tokens, ["intune", "teams-graph", "teams-admin", "exchange"]);
  assert.equal(calls.posts.length, 1);
});

test("browser: SharePoint silent token failures give safe recovery messages without submitting tokens", async () => {
  const cases = [
    [{ errorCode: "interaction_required", subError: "consent_required" },
      "SharePoint & OneDrive needs approval in the connected tenant."],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS65001: synthetic private details" },
      "SharePoint & OneDrive needs approval in the connected tenant."],
    [{ errorCode: "refresh_token_expired" }, "SharePoint & OneDrive: Reconnect your Client Tenant Connection."],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS50076: synthetic private details" },
      "SharePoint & OneDrive: Reconnect your Client Tenant Connection."],
    [{ errorCode: "temporarily_unavailable" },
      "SharePoint & OneDrive authorization is temporarily unavailable. Try again later."],
    [{ errorCode: "access_denied", errorMessage: "AADSTS53003: synthetic private details" },
      "SharePoint & OneDrive: Unable to verify access."],
    [new Error("synthetic private details"), "SharePoint & OneDrive: Unable to verify access."],
  ];
  for (const [sharePointFailure, message] of cases) {
    const { start, calls } = browserHelper({ sharePointFailure });
    const form = new FormData();
    form.set("selected", JSON.stringify([...SERVICES.exchange, ...SERVICES.sharepoint]));
    await assert.rejects(start(tenant, form, new AbortController().signal), { message });
    assert.deepEqual(calls.tokens, ["exchange", "sharepoint"]);
    assert.equal(calls.posts.length, 0);
    assert.equal(calls.popups, 0);
    assert.equal([...form.keys()].some(key => key.endsWith("Token")), false);
  }
});

test("Stage C browser distinguishes SharePoint token failures and omits only recognized independent failures", async () => {
  const cases = [
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS65001: private details" }, "consent-required", true],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS50076: private details" }, "interaction-required", true],
    [{ errorCode: "refresh_token_expired" }, "silent-session-unavailable", true],
    [{ errorCode: "temporarily_unavailable" }, "service-temporarily-unavailable", true],
    [{ errorCode: "access_denied", errorMessage: "AADSTS50105: private details" }, "application-assignment-required", true],
    [{ errorCode: "access_denied", errorMessage: "AADSTS53003: private details" }, "conditional-access", false],
    [{ errorCode: "invalid_scope" }, "configuration", false],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS50020: private details" }, "identity-or-token", false],
    [{ errorCode: "access_denied", errorMessage: "private details" }, "unclassified", false],
    [{ errorCode: "server_error", errorMessage: "AADSTS999999: private details" }, "unclassified", false],
  ];
  for (const [sharePointFailure, reason, shouldPost] of cases) {
    const { startStageC, calls } = browserHelper({ sharePointFailure });
    const form = new FormData();
    form.set("selected", JSON.stringify([...SERVICES.exchange, ...SERVICES.sharepoint]));
    const generation = startStageC(tenant, form, new AbortController().signal);
    if (shouldPost) {
      await generation;
      assert.equal(calls.posts[0].headers["x-m365-sharepoint-omission"], "1");
      assert.equal(calls.posts[0].fields.includes("sharePointToken"), false);
      assert.equal(calls.posts[0].headers["X-SharePoint-Selected-Operator"], undefined);
    } else {
      await assert.rejects(generation);
    }
    assert.equal(calls.posts.length, shouldPost ? 1 : 0);
    assert.equal(calls.diagnostics[0][1].reason, reason);
    assert.doesNotMatch(JSON.stringify(calls.diagnostics), /private details|999999/);
    assert.equal(calls.popups, 0);
  }
});

test("Stage C browser connection checks treat only Entra's application assignment refusal as a denial", async () => {
  const refusal = { errorCode: "invalid_grant", errorMessage: "AADSTS50105: private details" };
  for (const [failure, expected] of [[refusal, "denied"], [{ errorCode: "access_denied", errorMessage: "AADSTS50105: private details" }, "denied"],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS65001: private details" }, "unknown"],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS50076: private details" }, "unknown"],
    [{ errorCode: "temporarily_unavailable" }, "unknown"], [{ errorCode: "access_denied", errorMessage: "AADSTS53003: private" }, "unknown"],
    [new Error("private details"), "unknown"], [undefined, "unknown"]]) {
    const { access, calls } = browserHelper({ sharePointFailure: failure });
    assert.equal(await access.stageCSharePointAccess(tenant), expected, JSON.stringify(failure));
    assert.deepEqual(calls.tokens, ["sharepoint"]); // The token is discarded; nothing is submitted.
    assert.deepEqual([calls.posts.length, calls.popups], [0, 0]);
    if (failure) assert.equal(calls.diagnostics[0][1].stage, "connection-check");
    assert.doesNotMatch(JSON.stringify(calls.diagnostics), /private/);
  }
  const ok = browserHelper();
  assert.deepEqual({ ...await ok.access.stageCTeamsAccess(tenant) }, { graphToken: "teams-graph-token", teamsToken: "teams-admin-token" });
  assert.equal(await ok.access.stageCIntuneAccessToken(tenant), "intune-token");
  for (const [failure, expected] of [[refusal, "denied"], [{ errorCode: "consent_required" }, null],
    [{ errorCode: "invalid_grant", errorMessage: "AADSTS65001: private details" }, null],
    [{ errorCode: "login_required" }, null], [new Error("private details"), null]]) {
    const { access, calls } = browserHelper({ teamsFailure: failure });
    assert.equal(await access.stageCTeamsAccess(tenant), expected, JSON.stringify(failure));
    assert.equal(calls.popups, 0);
    assert.doesNotMatch(JSON.stringify(calls.diagnostics), /private/);
  }
  for (const intuneFailure of [{ errorCode: "interaction_required" }, new Error("private details")]) {
    const { access, calls } = browserHelper({ intuneFailure });
    assert.equal(await access.stageCIntuneAccessToken(tenant), null);
    assert.equal(calls.popups, 0);
  }
});

test("Stage C Exchange discovery token is silent: no token is unknown, a different account, tenant or scope is a failed verification", async () => {
  const ok = browserHelper();
  assert.deepEqual(JSON.parse(JSON.stringify(await ok.access.stageCExchangeAccess(tenant))), { token: "exchange-token",
    headers: { "X-Exchange-Selected-Tenant": tenant, "X-Exchange-Selected-Operator": operator } });
  for (const [options, expected] of [[{ exchangeFailure: { errorCode: "consent_required" } }, null],
    [{ exchangeFailure: { errorCode: "interaction_required" } }, null], [{ exchangeFailure: new Error("private details") }, null],
    [{ switchDuring: "exchange" }, "unverified"], [{ exchangeResult: { tenantId: other } }, "unverified"],
    [{ exchangeResult: { scopes: [] } }, "unverified"], [{ exchangeResult: { accessToken: "" } }, "unverified"]]) {
    const { access, calls } = browserHelper(options);
    assert.equal(await access.stageCExchangeAccess(tenant), expected, JSON.stringify(options));
    assert.deepEqual([calls.popups, calls.posts.length], [0, 0]);
  }
  assert.equal(await ok.access.stageCExchangeAccess(other), "unverified");
});

test("Stage C browser refuses an invalid SharePoint token result and a SharePoint-only omission", async () => {
  for (const [options, categories] of [
    [{ sharePointResult: { accessToken: "" } }, [...SERVICES.exchange, ...SERVICES.sharepoint]],
    [{ sharePointResult: { tenantId: other } }, [...SERVICES.exchange, ...SERVICES.sharepoint]],
    [{ sharePointFailure: { errorCode: "temporarily_unavailable" } }, SERVICES.sharepoint],
  ]) {
    const { startStageC, calls } = browserHelper(options);
    const form = new FormData();
    form.set("selected", JSON.stringify(categories));
    await assert.rejects(startStageC(tenant, form, new AbortController().signal));
    assert.equal(calls.posts.length, 0);
  }
});

test("browser: operator changes during Exchange or SharePoint prevent submission", async () => {
  for (const [switchDuring, stage] of [["exchange", "after token"], ["sharepoint", "after SharePoint"]]) {
    const { start, calls } = browserHelper({ switchDuring });
    const form = new FormData();
    form.set("selected", JSON.stringify([...SERVICES.exchange, ...SERVICES.sharepoint]));
    await assert.rejects(start(tenant, form, new AbortController().signal), error =>
      error.message === "Exchange preflight (" + stage + ") operatorMatch=false");
    assert.equal(calls.posts.length, 0);
    assert.equal([...form.keys()].some(key => key.endsWith("Token")), false);
  }
});

test("browser: actual MSAL Teams cleanup preserves the main client's active selection", async t => {
  const { start, calls } = browserHelper();
  const form = new FormData();
  form.set("selected", JSON.stringify(SERVICES.teams));
  await start(tenant, form, new AbortController().signal);
  class Storage {
    getItem(key) { return this[key] ?? null; }
    setItem(key, value) { this[key] = value; }
    removeItem(key) { delete this[key]; }
  }
  const sessionStorage = new Storage();
  const previous = globalThis.window;
  t.after(() => {
    if (previous === undefined) delete globalThis.window;
    else globalThis.window = previous;
  });
  globalThis.window = { sessionStorage, crypto: globalThis.crypto, location: new URL("http://localhost:3000/") };
  const channel = globalThis.BroadcastChannel;
  t.after(() => { globalThis.BroadcastChannel = channel; });
  globalThis.BroadcastChannel = undefined;
  const main = new RealMsalClient({ auth: { clientId: other }, cache: { cacheLocation: "sessionStorage" } });
  const teams = new RealMsalClient({ auth: { clientId: client }, cache: calls.teamsCache });
  main.setActiveAccount({ homeAccountId: operator + "." + tenant, localAccountId: operator, tenantId: tenant });
  const selection = { ...sessionStorage };
  assert.ok(Object.keys(selection).length);
  await teams.clearCache();
  assert.ok(Object.keys(selection).every(key => sessionStorage.getItem(key) === selection[key]));
});

test("browser: changed operator, tenant or home account after Teams stops before Exchange", async () => {
  for (const [accountAfterTeams, check] of [
    [null, "accountPresent"],
    [{ localAccountId: other, idTokenClaims: { oid: other, tid: tenant } }, "operatorMatch"],
    [{ idTokenClaims: { oid: operator, tid: other } }, "tenantMatch"],
    [{ homeAccountId: other }, "homeAccountMatch"],
    [{ idTokenClaims: undefined }, "operatorPresent"],
  ]) {
    const { start, calls } = browserHelper({ accountAfterTeams });
    const form = new FormData();
    form.set("selected", JSON.stringify([...SERVICES.exchange, ...SERVICES.intune, ...SERVICES.teams]));
    await assert.rejects(start(tenant, form, new AbortController().signal), error =>
      error.message === "Exchange preflight (after Teams) " + check + "=false");
    assert.equal(calls.posts.length, 0);
    assert.equal(calls.tokens.includes("exchange"), false);
  }
});
