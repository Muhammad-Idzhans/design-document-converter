import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import { gunzipSync } from "node:zlib";
import ts from "typescript";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);

// Normal SharePoint & OneDrive Generate (2026-12-16). Synthetic identifiers; the On-Behalf-Of exchange is mocked (its own
// tests are in sharepoint-obo.test.mjs) and PowerShell is a stub that records the job. Nothing here contacts Microsoft,
// SharePoint or the renderer, and no PowerShell process starts.
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const armClient = "33333333-3333-3333-3333-333333333333";
const spClient = "55555555-5555-5555-5555-555555555555";
const host = "contoso-admin.sharepoint.com";
const upn = "operator@example.invalid";
const captured = "2026-12-16T00:00:00.000Z";
const API_TOKEN = "api-token-SECRET-value";
const PRIVILEGED = "privileged-sharepoint-token-SECRET";
const SITE_URL = "https://contoso.sharepoint.com/sites/confidential-project";
const SITE_TITLE = "Confidential Project Title";
const ALL = ["sharepoint:active-sites", "sharepoint:deleted-sites", "sharepoint:sharing", "sharepoint:access-control"];
const COMMANDS = ["Get-PnPTenant", "Get-PnPTenantSite", "Get-PnPTenantDeletedSite", "Get-PnPBrowserIdleSignout"];
const OBO_STATE = Symbol.for("document-generator.sharepoint-obo.state");
const baseEnv = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "session",
  ENTRA_RENDER_SECRET: "x".repeat(32), SHAREPOINT_COLLECTION_ENABLED: "1", EXCHANGE_PROBE_TENANT_ID: tenant,
  EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn, SHAREPOINT_PROBE_ADMIN_HOST: host,
  SHAREPOINT_CLIENT_ID: spClient, NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: spClient,
  SHAREPOINT_CLIENT_CERT_THUMBPRINT: "AB".repeat(20), NEXT_PUBLIC_AZURE_CLIENT_ID: armClient };
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
class TeamsCollectionError extends Error { constructor(status, message) { super(message); this.status = status; } }
class ExchangeCollectionError extends Error { constructor(status, message) { super(message); this.status = status; } }

function evaluateModule(file, resolve, globals) {
  const run = vm.compileFunction(compile(file), ["exports", "require", "process", "console", "Buffer"]);
  const exports = {};
  run(exports, resolve, globals.process, globals.console, Buffer);
  return exports;
}

// The worker's output for a complete, matched run of the requested commands; each test may change it.
function completeOutput(job, change = output => output) {
  const responses = {};
  const site = { Url: SITE_URL, Title: SITE_TITLE, Template: "STS#3", StorageQuota: 1024 };
  for (const command of job.commands) {
    responses[command] = { status: "captured", records: [command === "Get-PnPTenantSite" ? site
      : command === "Get-PnPTenantDeletedSite" ? { Url: SITE_URL } : {}], truncated: false, unexpected: [],
    ...(command === "Get-PnPTenantSite" ? { detailed: true } : {}) };
  }
  return change({ stage: "complete", runtime: "Core 7.5.1", moduleVersion: "3.5.0", commandAllowlist: "verified",
    connected: true, serviceUser: "matched", serviceUserFailure: null, detailedListing: true, deletedLimitParameter: "number",
    responses, readFailures: {}, disconnected: true, failure: null });
}

function load({ env = {}, platform = "win32", oboOutcome = "verified", worker = job => completeOutput(job), workerError, session = {},
  spawnError } = {}) {
  delete globalThis[OBO_STATE];
  const calls = { obo: [], jobs: [], execs: [], forwarded: [], logs: [], intune: [] };
  const globals = { process: { env: { ...baseEnv, ...env }, platform }, console: { warn: line => calls.logs.push(String(line)) } };
  const child = { execFile: (file, args, options, callback) => {
    calls.execs.push({ file, args, options });
    // As Node.js does when Windows refuses to create the process (for example ENAMETOOLONG): a synchronous throw.
    if (spawnError) throw spawnError;
    return { stdin: { on() {}, end(data) {
      const job = JSON.parse(data);
      calls.jobs.push(job);
      setImmediate(() => workerError ? callback(Object.assign(new Error("worker"), workerError), "")
        : callback(null, JSON.stringify(worker(job))));
    } } };
  } };
  const teamsCollector = { teamsPowerShellPath: () => "C:\\pwsh.exe", TEAMS_CATEGORIES: [], TeamsCollectionError };
  const base = name => name === "node:child_process" ? child : name === "../teams/collector" ? teamsCollector
    : name === "../runtime" ? runtimeModule(globals.process) : require(name);
  const diagnostic = evaluateModule("../app/api/m365/sharepoint/diagnostic.ts", base, globals);
  const admin = evaluateModule("../app/api/m365/sharepoint/admin-auth.ts",
    name => name === "./diagnostic" ? diagnostic : base(name), globals);
  const oboReal = evaluateModule("../app/api/m365/sharepoint/obo-auth.ts",
    name => name === "./diagnostic" ? diagnostic : name === "./admin-auth" ? admin : base(name), globals);
  const collector = evaluateModule("../app/api/m365/sharepoint/collector.ts",
    name => name === "./diagnostic" ? diagnostic : base(name), globals);
  // The validated On-Behalf-Of path is mocked here: it returns its sanitized summary and a single-use token release.
  const obo = { ...oboReal, acquireSharePointTokenOnBehalfOf: async (token, config, selected, options) => {
    calls.obo.push({ token, config, selected, options });
    const auth = { outcome: oboOutcome === "rejected" ? "rejected" : "verified", stage: "verified", flow: "on-behalf-of",
      tokenClass: "privileged-full-control", checks: { apiToken: {}, exchange: {}, sharePointToken: {} },
      claims: { apiToken: {}, exchangeResponse: { refreshTokenDiscarded: true }, sharePointToken: {} }, failure: null,
      nextStep: oboOutcome === "rejected" ? "reconnect-client-tenant-connection" : "none" };
    if (oboOutcome === "rejected") return { auth, useToken: null };
    let held = PRIVILEGED;
    return { auth, useToken: async task => { const value = held; held = null;
      if (!value) throw new Error("used"); return task(value, { tenant, operator, upn, adminUrl: `https://${host}` }); } };
  } };
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, URL, process: globals.process,
    console: globals.console,
    fetch: async (_url, options) => (calls.forwarded.push(options),
      Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 })),
    require: name => {
      if (name === "next-auth/jwt") return { getToken: async () => ({ sub: "owner", ...session }) };
      if (name === "../public-dns") return { publicDnsLookupEnabled: () => false };
      if (name.includes("intune/controlled-generate/collector")) return { INTUNE_CATEGORIES: ["intune:device-compliance"],
        collectIntune: async (...args) => (calls.intune.push(args), { capturedAt: captured, responses: {} }) };
      if (name.includes("intune/controlled-generate/delegation")) return { verifyIntuneDelegation: () => true };
      if (name.includes("exchange/mail-flow")) return { isExchangeCollectionCategory: () => false,
        requireApprovedPhase3hCategories: () => {}, ExchangeCollectionError };
      if (name.includes("teams/collector")) return teamsCollector;
      if (name.includes("teams/delegation")) return { teamsCollectionEnabled: () => false,
        teamsInteractiveSignInEnabled: () => false, teamsAuthenticationConflict: () => false,
        teamsConnectionCheckOnly: () => false, teamsDedicatedClientId: () => null };
      if (name === "../../sharepoint/collector") return collector;
      if (name === "../../sharepoint/obo-auth") return obo;
      throw new Error(`unexpected module ${name}`);
    } };
  vm.runInNewContext(compile("../app/api/m365/entra/generate/route.ts"), context);
  return { post: context.exports.POST, calls, collector, obo: oboReal };
}

function request(selected, { token = API_TOKEN, headers = true, snapshotTenant = tenant, extra = {}, browser = {} } = {}) {
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  form.set("selected", JSON.stringify(selected));
  form.set("snapshot", JSON.stringify({ tenant: snapshotTenant, captured, rows: [] }));
  if (token !== null) form.set("sharePointToken", token);
  for (const [key, value] of Object.entries(extra)) form.set(key, value);
  return new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST", body: form,
    headers: { ...browser, origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
      ...(headers ? { "x-sharepoint-selected-tenant": tenant, "x-sharepoint-selected-operator": operator } : {}),
      ...(headers === "intune" ? { "x-intune-selected-tenant": tenant, "x-intune-selected-operator": operator } : {}) } });
}

const serialize = form => JSON.stringify([...form.entries()].map(([key, value]) => [key, String(value)]));
function assertNothingLeaked(calls) {
  const text = calls.logs.join("\n") + calls.forwarded.map(item => serialize(item.body) + JSON.stringify(item.headers)).join("");
  for (const secret of [API_TOKEN, PRIVILEGED]) assert.equal(text.includes(secret), false, `leaked ${secret}`);
}
const nothingRan = calls => assert.deepEqual([calls.obo.length, calls.jobs.length, calls.forwarded.length,
  calls.intune.length], [0, 0, 0, 0]);

test("SharePoint-only Generate: one On-Behalf-Of exchange, one worker run, verified reads forwarded without any token", async () => {
  const { post, calls } = load();
  const response = await post(request(ALL));
  assert.equal(response.status, 202, await response.clone().text());
  assert.equal(calls.obo.length, 1);
  assert.equal(calls.obo[0].token, API_TOKEN);
  assert.deepEqual(JSON.parse(JSON.stringify(calls.obo[0].selected)), { tenant, operator });
  assert.deepEqual(JSON.parse(JSON.stringify(calls.obo[0].options)), { release: true });
  // The privileged token goes only into the worker job on stdin, never into the process arguments or environment.
  assert.equal(calls.jobs.length, 1);
  assert.deepEqual(calls.jobs[0], { token: PRIVILEGED, adminUrl: `https://${host}`, upn, commands: COMMANDS });
  const exec = calls.execs[0];
  const script = Buffer.from(exec.args[exec.args.indexOf("-EncodedCommand") + 1], "base64").toString("utf16le");
  assert.equal(JSON.stringify(exec).includes(PRIVILEGED) || script.includes(PRIVILEGED), false);
  assert.equal(exec.options.timeout, 180_000);
  assert.equal(calls.forwarded.length, 1);
  const forwarded = calls.forwarded[0];
  assert.equal(forwarded.headers["X-M365-Verified-SharePoint"], "1");
  assert.equal(forwarded.body.has("sharePointToken"), false);
  const reads = JSON.parse(forwarded.body.get("sharePointReads"));
  assert.deepEqual(Object.keys(reads).sort(), ["authentication", "capturedAt", "responses", "verifiedOperatorId",
    "verifiedTenantId"]);
  assert.deepEqual([reads.verifiedTenantId, reads.verifiedOperatorId, reads.capturedAt, reads.authentication],
    [tenant, operator, captured, "on-behalf-of"]);
  assert.deepEqual(Object.keys(reads.responses), COMMANDS);
  assert.deepEqual(JSON.parse(forwarded.body.get("selected")), ALL);
  assertNothingLeaked(calls);
  // Logs: sanitized summaries only, never a site URL or title.
  assert.ok(calls.logs.some(line => line.startsWith("[sharepoint-obo-auth] ")));
  assert.ok(calls.logs.some(line => line.startsWith("[sharepoint-worker] ")));
  assert.equal(calls.logs.join("\n").includes(SITE_URL) || calls.logs.join("\n").includes(SITE_TITLE), false);
  assert.equal(globalThis[OBO_STATE].inFlight.size, 0);
});

test("each category asks the worker for exactly the commands it needs", async () => {
  const cases = [[["sharepoint:deleted-sites"], ["Get-PnPTenantDeletedSite"]],
    [["sharepoint:active-sites"], ["Get-PnPTenantSite"]],
    [["sharepoint:sharing"], ["Get-PnPTenant", "Get-PnPTenantSite"]],
    [["sharepoint:access-control"], ["Get-PnPTenant", "Get-PnPBrowserIdleSignout"]]];
  for (const [selected, commands] of cases) {
    const { post, calls } = load();
    const response = await post(request(selected));
    assert.equal(response.status, 202, JSON.stringify(selected));
    assert.deepEqual(calls.jobs[0].commands, commands);
    assert.deepEqual(Object.keys(JSON.parse(calls.forwarded[0].body.get("sharePointReads")).responses), commands);
  }
});

test("without the server switch, or outside local Windows development, SharePoint is rejected before anything runs", async () => {
  for (const options of [{ env: { SHAREPOINT_COLLECTION_ENABLED: undefined } }, { env: { SHAREPOINT_COLLECTION_ENABLED: "true" } },
    { env: { NODE_ENV: "production" } }, { platform: "linux" }]) {
    const { post, calls } = load(options);
    const response = await post(request(ALL));
    assert.equal(response.status, 400, JSON.stringify(options));
    nothingRan(calls);
  }
});

// Stage B (2026-12-16, owner decisions D1 to D3): SharePoint & OneDrive combines with the other services in one Generate.
test("SharePoint combines with other services; mismatched or stray service requests stop before any read", async () => {
  for (const [selected, opts, intuneReads] of [[["sharepoint:sharing", "overview"], {}, 0],
    [["sharepoint:sharing", "intune:device-compliance"], { headers: "intune", extra: { intuneToken: "intune" } }, 1]]) {
    const { post, calls } = load();
    const response = await post(request(selected, opts));
    assert.equal(response.status, 202, JSON.stringify(selected));
    assert.deepEqual([calls.obo.length, calls.jobs.length, calls.forwarded.length, calls.intune.length],
      [1, 1, 1, intuneReads]);
    assert.deepEqual(calls.jobs[0].commands, ["Get-PnPTenant", "Get-PnPTenantSite"]);
    const forwarded = calls.forwarded[0];
    assert.deepEqual(JSON.parse(forwarded.body.get("selected")), selected);
    assert.equal(forwarded.headers["X-M365-Verified-SharePoint"], "1");
    assert.equal(forwarded.body.has("sharePointToken") || forwarded.body.has("intuneToken"), false);
    assert.equal(forwarded.body.has("serviceFailures"), false);
    assertNothingLeaked(calls);
    assert.equal(globalThis[OBO_STATE].inFlight.size, 0);
  }
  // One Client Tenant Connection: a different operator or tenant for another service stops everything.
  for (const [header, value] of [["x-intune-selected-operator", "99999999-9999-9999-9999-999999999999"],
    ["x-intune-selected-tenant", "77777777-7777-7777-7777-777777777777"]]) {
    const { post, calls } = load();
    const mismatched = request(["sharepoint:sharing", "intune:device-compliance"],
      { headers: "intune", extra: { intuneToken: "intune" } });
    mismatched.headers.set(header, value);
    const response = await post(mismatched);
    assert.equal(response.status, 403, header);
    nothingRan(calls);
  }
  // Intune selection headers without an Intune category are still refused.
  const { post, calls } = load();
  const response = await post(request(["sharepoint:active-sites"], { headers: "intune", extra: { intuneToken: "intune" } }));
  assert.equal(response.status, 400);
  nothingRan(calls);
});

test("token and selection headers must come together; a stray token is never forwarded", async () => {
  for (const opts of [{ token: null }, { headers: false }, { token: "" }]) {
    const { post, calls } = load();
    const response = await post(request(ALL, opts));
    assert.equal(response.status, 400, JSON.stringify(opts));
    nothingRan(calls);
  }
  const { post, calls } = load();
  const response = await post(request(["sharepoint:sharing", "sharepoint:sharing"]));
  assert.equal(response.status, 400);
  nothingRan(calls);
});

test("configuration, tenant binding, concurrency and refused authorization stop before PowerShell", async () => {
  for (const [options, status] of [[{ env: { SHAREPOINT_CLIENT_ID: undefined } }, 503],
    [{ env: { SHAREPOINT_OBO_DIAGNOSTIC: "1" } }, 503], [{ env: { SHAREPOINT_ADMIN_DIAGNOSTIC: "1" } }, 503],
    [{ env: { SHAREPOINT_ACCESS_DIAGNOSTIC: "1" } }, 503]]) {
    const { post, calls } = load(options);
    const response = await post(request(ALL));
    assert.equal(response.status, status, JSON.stringify(options));
    nothingRan(calls);
  }
  let run = load();
  let response = await run.post(request(ALL, { snapshotTenant: "77777777-7777-7777-7777-777777777777" }));
  assert.equal(response.status, 403);
  nothingRan(run.calls);
  run = load();
  globalThis[OBO_STATE] = { seen: new Map(), inFlight: new Set(["", tenant]), readsAttempted: false };
  response = await run.post(request(ALL));
  assert.equal(response.status, 429);
  nothingRan(run.calls);
  run = load({ oboOutcome: "rejected" });
  response = await run.post(request(ALL));
  assert.equal(response.status, 403);
  assert.match((await response.json()).detail, /Reconnect the Client Tenant Connection/);
  assert.deepEqual([run.calls.obo.length, run.calls.jobs.length, run.calls.forwarded.length], [1, 0, 0]);
  assert.equal(globalThis[OBO_STATE].inFlight.size, 0);
  assertNothingLeaked(run.calls);
});

test("worker outcomes other than a complete, matched, disconnected run fail closed and forward nothing", async () => {
  const change = fn => job => completeOutput(job, fn);
  const cases = [
    ["identity mismatch", change(o => ({ ...o, stage: "identity-mismatch", serviceUser: "mismatch", responses: {} })), 403],
    ["identity unverified", change(o => ({ ...o, stage: "identity-unverified", serviceUser: "unavailable", responses: {} })), 502],
    ["allowlist mismatch", change(o => ({ ...o, stage: "import", commandAllowlist: "mismatch", connected: false })), 502],
    ["not connected", change(o => ({ ...o, stage: "connect", connected: false, serviceUser: "not_attempted" })), 502],
    // Contradictory output: a "complete" stage never stands in for SharePoint's confirmation or the allowlist check.
    ["complete but user unavailable", change(o => ({ ...o, serviceUser: "unavailable" })), 502],
    ["complete but user mismatch", change(o => ({ ...o, serviceUser: "mismatch" })), 403],
    ["complete but allowlist mismatch", change(o => ({ ...o, commandAllowlist: "mismatch" })), 502],
    ["complete but not connected", change(o => ({ ...o, connected: false })), 502],
    ["Windows PowerShell", change(o => ({ ...o, runtime: "Desktop 5.1" })), 503],
    ["not disconnected", change(o => ({ ...o, disconnected: false })), 502],
    ["incomplete stage", change(o => ({ ...o, stage: "read" })), 502],
    ["missing command", change(o => { delete o.responses["Get-PnPTenant"]; return o; }), 502],
    ["extra command", change(o => ({ ...o, responses: { ...o.responses, "Get-PnPWeb": { status: "empty", records: [],
      truncated: false, unexpected: [] } } })), 502],
    ["extra response key", change(o => (o.responses["Get-PnPTenant"].value = SITE_URL, o)), 502],
    ["site without detailed flag", change(o => (delete o.responses["Get-PnPTenantSite"].detailed, o)), 502],
    ["unknown unexpected field", change(o => (o.responses["Get-PnPTenant"].unexpected = ["Secret"], o)), 502],
    ["too many records", change(o => (o.responses["Get-PnPTenantSite"].records = Array(2001).fill({}), o)), 502],
    ["every read failed", change(o => { for (const value of Object.values(o.responses)) Object.assign(value,
      { status: "permission_denied", records: [] }); return o; }), 502],
  ];
  for (const [name, worker, status] of cases) {
    const { post, calls } = load({ worker });
    const response = await post(request(ALL));
    assert.equal(response.status, status, name);
    assert.equal(calls.forwarded.length, 0, name);
    assertNothingLeaked(calls);
    assert.equal(calls.logs.join("\n").includes(SITE_URL), false, name);
  }
  const timeout = load({ workerError: { killed: true } });
  const response = await timeout.post(request(ALL));
  assert.equal(response.status, 504);
  assert.equal(timeout.calls.forwarded.length, 0);
});

test("Stage C confirms denials only for verified command 403s and rejects even one token 401", () => {
  const { collector } = load();
  const commands = ["Get-PnPTenant", "Get-PnPBrowserIdleSignout"];
  const denied = commands[0];
  const output = (kind, httpStatus) => completeOutput({ commands }, o => {
    o.responses[denied] = { status: "permission_denied", records: [], truncated: false, unexpected: [] };
    o.readFailures[denied] = { class: kind, httpStatus, types: [] };
    return o;
  });
  const accepted = collector.acceptSharePointOutput(output("access_denied", 403), commands, captured, () => {}, true);
  assert.deepEqual(accepted.deniedCommands, [denied]);
  const allDenied = output("access_denied", 403);
  allDenied.responses[commands[1]] = allDenied.responses[denied];
  allDenied.readFailures[commands[1]] = allDenied.readFailures[denied];
  assert.deepEqual(collector.acceptSharePointOutput(allDenied, commands, captured, () => {}, true).deniedCommands, commands);
  assert.throws(() => collector.acceptSharePointOutput(output("unauthorized", 401), commands, captured, () => {}, true),
    { status: 403 });
  assert.throws(() => collector.acceptSharePointOutput(output("access_denied", null), commands, captured, () => {}, true),
    { status: 502 });
});

// The form of the owner decides whether the report can name the Primary admin; the log counts forms, never an owner.
test("the worker log counts the owner forms of the sites without any owner value", () => {
  const { collector } = load();
  const group = "77777777-7777-4777-8777-777777777777";
  const claim = "c:0o.c|federateddirectoryclaimprovider|";
  const sites = [{ Owner: "", OwnerLoginName: null }, { Owner: `${claim}${group}_o`, OwnerLoginName: `${claim}${group}` },
    { Owner: "i:0#.f|membership|secret.owner@example.invalid", OwnerLoginName: "secret.owner@example.invalid" },
    { Owner: "c:0t.c|tenant|secret-claim" }].map(site => ({ GroupId: group, OwnerName: "", ...site }));
  const logs = [];
  collector.acceptSharePointOutput(completeOutput({ commands: ["Get-PnPTenantSite"] }, output => {
    output.responses["Get-PnPTenantSite"].records = sites;
    return output;
  }), ["Get-PnPTenantSite"], captured, line => logs.push(line));
  assert.equal(logs.length, 1);
  assert.deepEqual(JSON.parse(logs[0].slice("[sharepoint-worker] ".length)).reads["Get-PnPTenantSite"].ownerForms, {
    OwnerName: { blank: 4 }, OwnerEmail: { missing: 4 },
    Owner: { blank: 1, "own-group-owners": 1, "user-claim": 1, "other-claim": 1 },
    OwnerLoginName: { blank: 1, "own-group": 1, plain: 1, missing: 1 } });
  assert.doesNotMatch(logs[0], /secret|77777777|membership/);
});

test("the fixed worker script runs read-only commands only and never requests personal sites", () => {
  const { collector } = load();
  const script = collector.SHAREPOINT_COLLECTOR_SCRIPT;
  // Every PnP command named anywhere in the script is one of the seven validated, read-only allowlisted commands.
  const named = new Set(script.match(/\b[A-Z][a-z]+-PnP[A-Za-z]+\b/g));
  assert.deepEqual([...named].sort(), ["Connect-PnPOnline", "Disconnect-PnPOnline", "Get-PnPBrowserIdleSignout",
    "Get-PnPTenant", "Get-PnPTenantDeletedSite", "Get-PnPTenantSite", "Invoke-PnPSPRestMethod"]);
  assert.deepEqual(script.match(/Invoke-PnPSPRestMethod -Method \w+/g), ["Invoke-PnPSPRestMethod -Method Get"]);
  assert.equal(/IncludeOneDriveSites|IncludePersonalSite|Get-PnPListItem|Get-PnPFile|Get-PnPList\b/.test(script), false);
  assert.match(script, /Import-Module PnP\.PowerShell -RequiredVersion '3\.5\.0' -Cmdlet \$allowed/);
  assert.match(script, /\$PSModuleAutoLoadingPreference = 'None'/);
  assert.match(script, /Invoke-PnPSPRestMethod -Method Get -Url '\/_api\/web\/currentuser\?\$select=UserPrincipalName'/);
  assert.match(script, /Disconnect-PnPOnline/);
  assert.deepEqual([...collector.sharePointCommands(["sharepoint:access-control", "sharepoint:active-sites"])],
    ["Get-PnPTenant", "Get-PnPTenantSite", "Get-PnPBrowserIdleSignout"]);
});

// Document-quality revision (2026-12-16): the inventory and Sharing page properties, typed as the installed PnP.PowerShell
// 3.5.0 models (SPOSite, SPOTenant, SPODeletedSite) return them; security group lists leave the worker as counts only.
test("the worker projects only the approved properties, each with a kind the script converts", () => {
  const { collector } = load();
  const script = collector.SHAREPOINT_COLLECTOR_SCRIPT;
  const fields = JSON.parse(script.match(/\$fields = '(.*)' \| ConvertFrom-Json/)[1]);
  assert.deepEqual(Object.keys(fields), COMMANDS);
  const site = fields["Get-PnPTenantSite"];
  for (const name of ["GroupId", "RelatedGroupId", "HubSiteId", "SiteId"]) assert.equal(site[name], "guid", name);
  for (const name of ["IsTeamsConnected", "IsTeamsChannelConnected"]) assert.equal(site[name], "bool", name);
  assert.deepEqual([site.InformationBarrierMode, site.StorageUsageCurrent, site.StorageQuota, site.SensitivityLabel],
    ["string", "int", "int", "label"]);
  for (const name of ["Owner", "OwnerName", "OwnerEmail", "OwnerLoginName"]) assert.equal(site[name], "string", name);
  assert.equal("LockState" in site, false);
  assert.equal(site.LastContentModifiedDate, "datetime"); // stated as UTC only when the value says so
  assert.deepEqual(fields["Get-PnPTenantDeletedSite"], { Url: "string", DeletionTime: "datetime" });
  const tenantFields = fields["Get-PnPTenant"];
  for (const name of ["WhoCanShareAnonymousAllowList", "WhoCanShareAuthenticatedGuestAllowList",
    "AllowSelectSGsInODBListInTenant"]) assert.equal(tenantFields[name], "count", name);
  for (const [name, kind] of [["CoreDefaultShareLinkScope", "sharing-enum:SharingScope"],
    ["CoreDefaultShareLinkRole", "sharing-enum:Role"], ["OneDriveDefaultShareLinkScope", "sharing-enum:SharingScope"],
    ["OneDriveDefaultShareLinkRole", "sharing-enum:Role"], ["CoreSharingCapability", "enum:SharingCapabilities"],
    ["SharingDomainRestrictionMode", "enum:SharingDomainRestrictionModes"]]) assert.equal(tenantFields[name], kind, name);
  const kinds = new Set(Object.values(fields).flatMap(Object.values));
  for (const kind of kinds) {
    assert.ok(["string", "int", "bool", "datetime", "timespan", "guid", "count", "label"].includes(kind)
      || /^(sharing-)?enum:[A-Za-z]+$/.test(kind), kind);
  }
  assert.match(script, /\$kind -ceq 'guid'/);
  assert.match(script, /\$kind -ceq 'count'/);
  // A list property is reduced to its number of entries; its values (group IDs) never leave the worker.
  assert.match(script, /\$value -is \[System\.Collections\.Generic\.IList\[string\]\] -and \$value\.Count -le 100000\) \{ \$record\[\$name\] = \[long\]\$value\.Count \}/);
  assert.match(script, /\$sharingEnumPrefix = 'Microsoft\.SharePoint\.Client\.Sharing\.'/);
});

test("the Change Record author is the signed-in operator's verified name, set by the server only", async () => {
  const cases = [[{ name: "  Zo\u00eb   O'Brien " }, encodeURIComponent("Zo\u00eb O'Brien")], [{}, undefined],
    [{ name: "Ada\u0007" }, undefined], [{ name: "x".repeat(257) }, undefined], [{ name: 7 }, undefined],
    [{ name: "   " }, undefined]];
  for (const [session, expected] of cases) {
    const { post, calls } = load({ session });
    // A browser-supplied author header is never forwarded; only the server-side session name is used.
    const response = await post(request(ALL, { browser: { "x-entra-author": "Browser%20Value" } }));
    assert.equal(response.status, 202, await response.clone().text());
    assert.equal(calls.forwarded[0].headers["X-Entra-Author"], expected, JSON.stringify(session));
    assert.equal(JSON.stringify(calls.forwarded[0].headers).includes("Browser"), false);
  }
});

// First live run (2026-12-16): the script encoded directly made a 34,850-character command line, and Windows refused to
// start PowerShell (ENAMETOOLONG) before anything ran.
test("the worker's command line fits Windows' limit and runs exactly the unchanged collector script", async () => {
  const { post, calls, collector } = load();
  assert.equal((await post(request(ALL))).status, 202);
  const exec = calls.execs[0];
  // Windows' command line: the quoted program path, then the arguments; checked with the installed PowerShell 7 path.
  const quote = value => /[\s"]/.test(value) ? `"${value}"` : value;
  const line = [quote("C:\\Program Files\\PowerShell\\7\\pwsh.exe"), ...exec.args.map(quote)].join(" ");
  assert.ok(line.length <= 28_000, `command line ${line.length} characters; Windows allows 32,767`);
  const launcher = Buffer.from(exec.args[exec.args.indexOf("-EncodedCommand") + 1], "base64").toString("utf16le");
  assert.equal(launcher, collector.SHAREPOINT_COLLECTOR_LAUNCHER);
  const embedded = /^\$bytes=\[Convert\]::FromBase64String\('([A-Za-z0-9+/=]+)'\);/.exec(launcher);
  assert.ok(embedded);
  assert.equal(gunzipSync(Buffer.from(embedded[1], "base64")).toString("utf8"), collector.SHAREPOINT_COLLECTOR_SCRIPT);
  assert.ok(launcher.endsWith("& ([ScriptBlock]::Create($source))"));
  // The launcher itself runs no cmdlet, so the script's own module hardening still comes first.
  assert.equal(/New-Object|Import-Module|Invoke-Expression|\biex\b/.test(launcher), false);
  assert.equal(launcher.includes(PRIVILEGED) || JSON.stringify(exec.options).includes(PRIVILEGED), false);
});

test("a worker that cannot start fails closed with one sanitized [sharepoint-worker] line", async () => {
  const spawnError = Object.assign(new Error(`spawn ENAMETOOLONG ${SITE_URL}`), { code: "ENAMETOOLONG", syscall: "spawn" });
  const { post, calls } = load({ spawnError });
  const response = await post(request(ALL));
  assert.equal(response.status, 502);
  assert.equal((await response.json()).detail,
    "The SharePoint & OneDrive collection could not start PowerShell. Nothing was read.");
  assert.deepEqual([calls.execs.length, calls.jobs.length, calls.forwarded.length], [1, 0, 0]);
  const worker = calls.logs.filter(line => line.startsWith("[sharepoint-worker] "));
  assert.equal(worker.length, 1);
  const summary = JSON.parse(worker[0].slice("[sharepoint-worker] ".length));
  assert.deepEqual([summary.workerError, summary.errorCode, summary.connected], ["spawn", "ENAMETOOLONG", false]);
  assert.equal(calls.logs.join("\n").includes(SITE_URL), false);
  assertNothingLeaked(calls);
  assert.equal(globalThis[OBO_STATE].inFlight.size, 0);

  // A start failure reported by Node.js through the callback (for example ENOENT) is named the same way.
  const missing = load({ workerError: { code: "ENOENT" } });
  assert.equal((await missing.post(request(ALL))).status, 502);
  const line = missing.calls.logs.find(entry => entry.startsWith("[sharepoint-worker] "));
  assert.deepEqual(Object.entries(JSON.parse(line.slice(20))).filter(([key]) => ["workerError", "errorCode"].includes(key)),
    [["workerError", "exit"], ["errorCode", "ENOENT"]]);
});

test("a failure before the worker returns is logged as a start failure, without its message", async () => {
  const { collector } = load();
  const logs = [];
  const release = async () => { throw new TypeError(`The privileged token has already been used. ${SITE_URL} ${PRIVILEGED}`); };
  await assert.rejects(collector.collectSharePoint(release, ALL, captured, undefined, undefined, entry => logs.push(entry)),
    error => error.status === 502 && error.message === "The SharePoint & OneDrive collection could not be started. Nothing was read.");
  assert.deepEqual(logs.map(entry => JSON.parse(entry.slice("[sharepoint-worker] ".length))),
    [{ stage: "start", workerError: "start-failed", errorClass: "TypeError", errorCode: null }]);
  assert.equal(logs.join("").includes(SITE_URL) || logs.join("").includes(PRIVILEGED), false);
});

test("collection and diagnostic configurations exclude each other; the switch is exact and local only", () => {
  const { obo } = load();
  const failed = checks => Object.entries(checks).filter(([, value]) => !value).map(([name]) => name);
  assert.deepEqual(failed(obo.sharePointOboConfiguration("collection").checks), []);
  assert.deepEqual(failed(obo.sharePointOboConfiguration().checks), ["oboDiagnosticEnabled", "collectionDisabled"]);
  const both = load({ env: { SHAREPOINT_OBO_DIAGNOSTIC: "1" } }).obo;
  assert.deepEqual(failed(both.sharePointOboConfiguration("collection").checks), ["oboDiagnosticDisabled"]);
  assert.deepEqual(failed(both.sharePointOboConfiguration().checks), ["collectionDisabled"]);
  for (const options of [{ env: { SHAREPOINT_COLLECTION_ENABLED: "yes" } }, { env: { NODE_ENV: "production" } },
    { env: { NEXTAUTH_URL: "http://127.0.0.1:3000" } }, { platform: "linux" }]) {
    assert.equal(load(options).obo.sharePointCollectionEnabled(), false, JSON.stringify(options));
  }
});
