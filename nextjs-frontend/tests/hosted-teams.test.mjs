import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import { EventEmitter } from "node:events";
import { createRequire } from "node:module";
import ts from "typescript";
import { PublicClientApplication as RealMsalClient } from "@azure/msal-browser";
import { runtimeModule } from "./m365-runtime.mjs";

// Microsoft Teams on the hosted Azure Test site. Synthetic values and stubbed processes only; nothing contacts Microsoft.
const require = createRequire(import.meta.url);
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const mainClient = "33333333-3333-3333-3333-333333333333";
const teamsClient = "55555555-5555-5555-5555-555555555555";
const other = "44444444-4444-4444-4444-444444444444";
const upn = "operator@example.invalid";
const verified = { tenant, operator, upn };
const site = "https://site.example.invalid";
const hostedEnv = { NODE_ENV: "production", M365_HOSTED_COLLECTION: "1", M365_STAGE_C: "1", WEBSITE_HOSTNAME: "site.example.invalid",
  NEXTAUTH_URL: site, TEAMS_COLLECTION_ENABLED: "1", TEAMS_CLIENT_ID: teamsClient, M365_ALLOWED_TENANTS: "*",
  EXCHANGE_PROBE_TENANT_ID: "99999999-9999-9999-9999-999999999999", NEXT_PUBLIC_AZURE_CLIENT_ID: mainClient };
const localEnv = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", TEAMS_COLLECTION_ENABLED: "1",
  EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator, NEXT_PUBLIC_AZURE_CLIENT_ID: mainClient };

function run(file, context) {
  vm.runInNewContext(ts.transpileModule(fs.readFileSync(new URL(`../app/api/m365/${file}`, import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText, context);
  return context.exports;
}
function delegation(env = hostedEnv, platform = "linux") {
  const process = { env, platform };
  const logs = [];
  const runtime = runtimeModule(process);
  return Object.assign(run("teams/delegation.ts", { exports: {}, Buffer, Date, AbortSignal, process,
    console: { warn: line => logs.push(line) }, require: name => name === "../runtime" ? runtime : require(name) }), { logs });
}

const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = claims => `${b64({ alg: "RS256" })}.${b64({ tid: tenant, oid: operator, azp: teamsClient, idtyp: "user", upn,
  exp: Math.floor(Date.now() / 1000) + 600, iss: `https://sts.windows.net/${tenant}/`, ...claims })}.signature`;
const graph = (claims = {}) => token({ aud: "https://graph.microsoft.com", scp: "Organization.Read.All User.Read", ...claims });
const teams = (claims = {}) => token({ aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation", ...claims });
const microsoft = async url => Response.json(url.includes("/organization") ? { value: [{ id: tenant }] }
  : { id: operator, userPrincipalName: upn });
async function authenticate({ env = {}, platform, graphToken = graph(), teamsToken = teams(), as = verified, base = hostedEnv } = {}) {
  const loaded = delegation({ ...base, ...env }, platform);
  const identity = await loaded.authenticateTeamsDelegation(graphToken, teamsToken, tenant, tenant, operator, microsoft, undefined, as);
  return { identity: identity && { ...identity }, entry: JSON.parse(loaded.logs[0].replace("[teams-auth] ", "")) };
}

test("Teams collection is allowed on the hosted site only in its full configuration", () => {
  assert.equal(delegation().teamsCollectionEnabled(), true);
  const refused = { NODE_ENV: "test", M365_HOSTED_COLLECTION: "", M365_STAGE_C: "", WEBSITE_HOSTNAME: "", TEAMS_COLLECTION_ENABLED: "",
    NEXTAUTH_URL: "https://other.example.invalid", DISABLE_AUTH: "true", NEXT_PUBLIC_DISABLE_AUTH: "true" };
  for (const [key, value] of Object.entries(refused)) {
    assert.equal(delegation({ ...hostedEnv, [key]: value }).teamsCollectionEnabled(), false, key);
  }
  assert.equal(delegation(hostedEnv, "win32").teamsCollectionEnabled(), false);
  // Local Windows development is unchanged, and development elsewhere stays refused.
  assert.equal(delegation(localEnv, "win32").teamsCollectionEnabled(), true);
  assert.equal(delegation(localEnv, "linux").teamsCollectionEnabled(), false);
  assert.equal(delegation({ ...localEnv, TEAMS_COLLECTION_ENABLED: "" }, "win32").teamsCollectionEnabled(), false);
});

test("hosted Teams needs the server-verified operator, never the configured probe operator", async () => {
  const { identity, entry } = await authenticate();
  assert.deepEqual(identity, { tenant, operator, upn });
  assert.equal(entry.claims.teamsClient, "dedicated");
  const probe = { EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn };
  const direct = delegation({ ...hostedEnv, ...probe });
  assert.equal(await direct.authenticateTeamsDelegation(graph(), teams(), tenant, tenant, operator, microsoft), null);
  const refused = JSON.parse(direct.logs[0].replace("[teams-auth] ", ""));
  assert.deepEqual([refused.stage, refused.checks.hostedOperatorVerified], ["server-config", false]);
  assert.equal(direct.verifyTeamsDelegation(graph(), teams(), tenant, tenant, operator), false);
  // Another verified operator than the one named by the tokens is refused.
  assert.equal((await authenticate({ as: { ...verified, operator: other } })).identity, null);
});

test("hosted Teams refuses the main-client token path and keeps every token check", async () => {
  const main = await authenticate({ env: { TEAMS_CLIENT_ID: "" }, graphToken: graph({ azp: mainClient }), teamsToken: teams({ azp: mainClient }) });
  assert.deepEqual([main.identity, main.entry.stage, main.entry.checks.hostedDedicatedClient], [null, "server-config", false]);
  for (const [name, options] of Object.entries({
    "dedicated equals main": { env: { TEAMS_CLIENT_ID: mainClient } },
    "main-client tokens": { graphToken: graph({ azp: mainClient }), teamsToken: teams({ azp: mainClient }) },
    "Exchange.Manage": { env: { TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: "1" }, graphToken: graph({ scp: "Organization.Read.All User.Read Exchange.Manage" }) },
    "ungranted scope": { graphToken: graph({ scp: "Organization.Read.All User.Read Sites.Read.All" }) },
    "other tenant": { teamsToken: teams({ tid: other }) },
    "expired": { teamsToken: teams({ exp: 1 }) },
    "no allow list": { env: { M365_ALLOWED_TENANTS: "", EXCHANGE_PROBE_TENANT_ID: tenant } },
    "tenant not in the allow list": { env: { M365_ALLOWED_TENANTS: other } },
  })) assert.equal((await authenticate(options)).identity, null, name);
});

test("interactive sign-in and the Exchange.Manage exception stay local only", () => {
  const switches = { TEAMS_INTERACTIVE_SIGNIN: "1", TEAMS_ALLOW_EXCHANGE_MANAGE_SCOPE: "1", EXCHANGE_PROBE_OPERATOR_ID: operator,
    EXCHANGE_PROBE_OPERATOR_UPN: upn };
  const hosted = delegation({ ...hostedEnv, ...switches });
  assert.equal(hosted.teamsInteractiveSignInEnabled(), false);
  assert.equal(hosted.exchangeManageExceptionEnabled(), false);
  assert.equal(hosted.teamsAuthenticationConflict(), false);
  assert.equal(hosted.approvedTeamsInteractiveIdentity(tenant, tenant, operator, () => {}, verified), null);
  const local = delegation({ ...localEnv, ...switches }, "win32");
  assert.equal(local.teamsInteractiveSignInEnabled(), true);
  assert.equal(local.exchangeManageExceptionEnabled(), false, "the exception stays on hold");
});

class HostedWorkerError extends Error { constructor(reason) { super(reason); this.reason = reason; } }
const shell = { executable: "/runtime/pwsh/pwsh", args: script => ["-hosted", script],
  options: { env: { HOME: "/private" }, cwd: "/private", killSignal: "SIGKILL" } };
function collector({ env = hostedEnv, platform = "linux", execFile, hosted } = {}) {
  const calls = { hosted: 0, exec: [], settled: 0 };
  const process = { env, platform };
  const runtime = runtimeModule(process);
  const exports = run("teams/collector.ts", { exports: {}, Buffer, process, console: { warn: () => {} }, require: name => {
    if (name === "../runtime") return runtime;
    if (name === "../hosted-worker") return { HostedWorkerError, withHostedPowerShell: async (start, signal) => {
      calls.hosted++;
      if (hosted) return hosted(start, signal);
      try { return await start(shell); } finally { calls.settled++; }
    } };
    if (name === "node:child_process") return { execFile: (...args) => (calls.exec.push(args), execFile(...args)) };
    if (name === "node:fs") return { existsSync: () => true, lstatSync: () => ({}) };
    return require(name);
  } });
  return { ...exports, calls };
}
function child(onInput) {
  return Object.assign(new EventEmitter(), { pid: 1, exitCode: null, signalCode: null,
    stdin: { on() {}, end: value => setImmediate(() => onInput(JSON.parse(value))) } });
}
const job = { graphToken: "graph-secret", teamsToken: "teams-secret", tenant, upn, categories: ["teams:messaging-settings"] };
const output = { connected: true, tenantMatch: true, accountMatch: true, serviceTenant: "matched", disconnected: true, stage: "complete",
  runtime: "Core 7.6.11", responses: { "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": { status: "captured", records: [{}],
    truncated: false } } };
const answering = body => (_file, _args, _options, callback) => {
  const started = child(({ marker }) => { started.exitCode = 0; callback(null, marker + JSON.stringify(body) + marker); });
  return started;
};

test("the hosted worker starts with the shared executable, arguments and options, and the unchanged script and limits", async () => {
  const loaded = collector({ execFile: answering(output) });
  const reads = await loaded.collectTeams("graph-secret", "teams-secret", verified, job.categories, "2026-12-25T00:00:00.000Z");
  assert.equal(reads.responses["teams:messaging-settings:Get-CsTeamsMessagingConfiguration"].status, "captured");
  const [file, args, options] = loaded.calls.exec[0];
  assert.equal(file, shell.executable);
  assert.deepEqual([...args], ["-hosted", Buffer.from(loaded.TEAMS_WORKER_SCRIPT, "utf16le").toString("base64")]);
  assert.deepEqual([{ ...options.env }, options.cwd, options.killSignal, options.timeout], [{ HOME: "/private" }, "/private", "SIGKILL", 120000]);
  assert.equal(options.maxBuffer, 7 * 1024 * 1024 + 8192);
  assert.equal(JSON.stringify(args).includes("secret"), false);
  assert.deepEqual([loaded.calls.hosted, loaded.calls.settled], [1, 1]);
});

test("a cancelled hosted worker settles only after its process has closed", async () => {
  let started;
  const loaded = collector({ execFile: (_file, _args, _options, callback) => {
    started = child(() => callback(Object.assign(new Error("aborted"), { name: "AbortError", code: "ABORT_ERR" }), ""));
    return started;
  } });
  let result;
  const pending = loaded.runTeamsWorker(job).then(value => { result = value; });
  await new Promise(done => setTimeout(done, 50));
  assert.deepEqual([result, loaded.calls.settled], [undefined, 0]);
  started.signalCode = "SIGKILL";
  started.emit("close", null, "SIGKILL");
  await pending;
  assert.deepEqual([result.connected, result.workerError, loaded.calls.settled], [false, "exit", 1]);
});

test("a hosted runtime failure is a clear closed failure, never empty or denied", async () => {
  for (const [reason, message] of [["runtime-unavailable", /requires PowerShell 7/], ["low-memory", /low on memory/]]) {
    const loaded = collector({ hosted: async () => { throw new HostedWorkerError(reason); } });
    for (const attempt of [() => loaded.collectTeams("g", "t", verified, job.categories, "x", undefined, undefined, () => {}, true),
      () => loaded.checkTeamsAccess("g", "t", verified, undefined, undefined, () => {})]) {
      await assert.rejects(attempt(), error => error instanceof loaded.TeamsCollectionError && error.status === 503
        && error.denied === false && message.test(error.message), reason);
    }
    assert.equal(loaded.calls.exec.length, 0);
  }
  // Cancelled while waiting for its turn, and an unexpected failure.
  const waiting = collector({ hosted: async (_start, signal) => signal.throwIfAborted() });
  assert.deepEqual({ ...await waiting.runTeamsWorker(job, AbortSignal.abort()) }, { connected: false, workerError: "exit" });
  const broken = collector({ hosted: async () => { throw new Error("disk"); } });
  await assert.rejects(broken.collectTeams("g", "t", verified, job.categories, "x", undefined, undefined, () => {}), /disk/);
});

test("the hosted site never starts an interactive sign-in, and local Windows never uses the hosted runtime", async () => {
  const hosted = collector({ execFile: answering(output) });
  await assert.rejects(hosted.collectTeamsInteractive(verified, job.categories, "x", undefined, undefined, () => {}),
    error => error.status === 502);
  assert.deepEqual([hosted.calls.hosted, hosted.calls.exec.length], [0, 0]);
  const local = collector({ env: { ...localEnv, ProgramFiles: "C:\\Program Files" }, platform: "win32", execFile: answering(output) });
  assert.equal((await local.runTeamsWorker(job)).connected, true);
  const [file, args, options] = local.calls.exec[0];
  assert.match(file, /pwsh\.exe$/);
  assert.deepEqual([...args].slice(0, 6), ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand"]);
  assert.deepEqual([options.cwd, options.killSignal, options.windowsHide, options.timeout], [undefined, undefined, true, 120000]);
  assert.equal(local.calls.hosted, 0);
});

// Two client tenants, each with its own operator, verified connection and tokens.
const A = { tenant, operator, upn };
const B = { tenant: "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa", operator: "bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb", upn: "operator@second.invalid" };
const issue = (who, claims) => token({ tid: who.tenant, oid: who.operator, upn: who.upn, iss: `https://sts.windows.net/${who.tenant}/`, ...claims });
const pair = who => [issue(who, { aud: "https://graph.microsoft.com", scp: "Organization.Read.All User.Read" }),
  issue(who, { aud: "48ac35b8-9aa8-4d74-927d-1f4a14a0b239", scp: "user_impersonation" })];
// Answers as Microsoft Graph does: for the tenant and user of the token itself. It answers later when asked first.
function graphFor(requests, pause = 0) {
  return async (url, init) => {
    const claims = JSON.parse(Buffer.from(init.headers.Authorization.split(".")[1], "base64url").toString());
    requests.push(claims.tid);
    await new Promise(done => setTimeout(done, pause && claims.tid === A.tenant ? pause : 0));
    return Response.json(url.includes("/organization") ? { value: [{ id: claims.tid }] } : { id: claims.oid, userPrincipalName: claims.upn });
  };
}
async function collectFor(who, loaded, requests, pause) {
  const [graphToken, teamsToken] = pair(who);
  const identity = await loaded.authenticateTeamsDelegation(graphToken, teamsToken, who.tenant, who.tenant, who.operator,
    graphFor(requests, pause), () => {}, who);
  const jobs = [];
  const { collectTeams } = collector({ hosted: async start => start(shell), execFile: (_file, args, options, callback) => {
    const started = child(received => { jobs.push({ received, args, env: options.env }); started.exitCode = 0;
      callback(null, received.marker + JSON.stringify(output) + received.marker); });
    return started;
  } });
  await collectTeams(graphToken, teamsToken, identity, job.categories, "x", undefined, undefined, () => {}, true);
  return { identity: { ...identity }, jobs, graphToken, teamsToken };
}

test("two client tenants are each collected with only their own identity and tokens, also at the same time and after a switch", async () => {
  const loaded = delegation();
  const requests = [];
  const check = (result, who, stranger) => {
    assert.deepEqual(result.identity, who);
    assert.equal(result.jobs.length, 1);
    const [{ received, args, env }] = result.jobs;
    assert.deepEqual([received.tenant, received.upn, received.graphToken, received.teamsToken],
      [who.tenant, who.upn, result.graphToken, result.teamsToken]);
    const everything = JSON.stringify([received, args, env]);
    for (const value of [stranger.tenant, stranger.operator, stranger.upn, ...pair(stranger).map(value => value.split(".")[1])]) {
      assert.equal(everything.includes(value), false);
    }
  };
  // One after the other: A, then B with nothing of A.
  check(await collectFor(A, loaded, requests), A, B);
  check(await collectFor(B, loaded, requests), B, A);
  assert.deepEqual(requests, [A.tenant, A.tenant, B.tenant, B.tenant]);
  // Interleaved: A starts first and ends last.
  const [first, second] = await Promise.all([collectFor(A, loaded, requests, 20), collectFor(B, loaded, requests, 20)]);
  check(first, A, B);
  check(second, B, A);
});

test("a request that mixes tenants or operators, or has no allowed verified connection, is refused before any request", async () => {
  const [graphA] = pair(A);
  const [graphB, teamsB] = pair(B);
  for (const [name, args, as, env] of [
    ["B's tokens on A's connection", [graphB, teamsB, A.tenant, A.tenant, A.operator], A],
    ["B's request on A's connection", [graphB, teamsB, B.tenant, B.tenant, B.operator], A],
    ["one token of each tenant", [graphA, teamsB, A.tenant, A.tenant, A.operator], A],
    ["A's tenant header on B's connection", [graphB, teamsB, B.tenant, A.tenant, B.operator], B],
    ["A's tenant in the body on B's connection", [graphB, teamsB, A.tenant, B.tenant, B.operator], B],
    ["another operator selected", [graphB, teamsB, B.tenant, B.tenant, A.operator], B],
    ["tokens of another operator", [...pair({ ...B, operator: A.operator }), B.tenant, B.tenant, B.operator], B],
    ["no verified connection", [graphB, teamsB, B.tenant, B.tenant, B.operator], undefined],
    ["tenant not allowed", [graphB, teamsB, B.tenant, B.tenant, B.operator], B, { M365_ALLOWED_TENANTS: A.tenant }],
    ["no allow list", [graphB, teamsB, B.tenant, B.tenant, B.operator], B, { M365_ALLOWED_TENANTS: "" }],
  ]) {
    const loaded = delegation({ ...hostedEnv, EXCHANGE_PROBE_TENANT_ID: B.tenant, EXCHANGE_PROBE_OPERATOR_ID: B.operator, ...env });
    const requests = [];
    assert.equal(await loaded.authenticateTeamsDelegation(...args, graphFor(requests), undefined, as), null, name);
    assert.deepEqual(requests, [], name);
  }
  // A list of both tenants allows both.
  const both = delegation({ ...hostedEnv, M365_ALLOWED_TENANTS: `${A.tenant}, ${B.tenant}` });
  for (const who of [A, B]) assert.ok(await both.authenticateTeamsDelegation(...pair(who), who.tenant, who.tenant, who.operator, graphFor([]), () => {}, who));
  // Local Windows development keeps the one tenant of its settings, with or without a verified connection.
  const local = delegation({ ...localEnv, TEAMS_CLIENT_ID: teamsClient }, "win32");
  for (const [who, as, allowed] of [[A, undefined, true], [A, A, true], [B, B, false], [B, undefined, false]]) {
    assert.equal(Boolean(await local.authenticateTeamsDelegation(...pair(who), who.tenant, who.tenant, who.operator, graphFor([]), () => {}, as)), allowed);
  }
});

// The browser side: the dedicated client's silent sign-in, and one sign-in window when Microsoft needs interaction.
const failure = (errorCode, extra = {}) => Object.assign(new Error(errorCode), { errorCode, errorMessage: "", ...extra });
const accountOf = who => ({ homeAccountId: `${who.operator}.${who.tenant}`, localAccountId: who.operator, tenantId: who.tenant,
  username: who.upn, idTokenClaims: { oid: who.operator, tid: who.tenant } });
function browser({ local = false, silentGraph, silentTeams, popup } = {}) {
  const calls = { order: [], popups: [], main: [], clients: [], posts: [] };
  let active = accountOf(A);
  const result = (who, name) => ({ accessToken: `${name}-${who.tenant}`, tenantId: who.tenant, account: accountOf(who), scopes: [] });
  const named = authority => [A, B].find(who => authority.endsWith(who.tenant));
  class PublicClientApplication {
    constructor(options) { calls.clients.push(this); this.options = options; this.cleared = 0; }
    async initialize() {}
    async ssoSilent(request) {
      calls.order.push("teams-graph");
      if (silentGraph) throw silentGraph;
      return result(named(request.authority), "graph");
    }
    async acquireTokenSilent(request) {
      calls.order.push("teams-admin");
      if (silentTeams) throw silentTeams;
      return result(named(request.authority), "teams");
    }
    async acquireTokenPopup(request) {
      calls.order.push("popup");
      calls.popups.push(request);
      if (popup instanceof Error) throw popup;
      return { ...result(named(request.authority), request.scopes.some(scope => scope.includes("graph")) ? "graph" : "teams"), ...popup };
    }
    async clearCache() { this.cleared++; }
  }
  const msalInstance = { getActiveAccount: () => active,
    acquireTokenSilent: async request => { calls.order.push("intune"); calls.main.push(request); return result(named(request.authority), "intune"); },
    acquireTokenPopup: async () => assert.fail("the main client must never open a window for Teams") };
  const origin = local ? "http://localhost:3000" : site;
  const env = local ? { NODE_ENV: "development", NEXT_PUBLIC_TEAMS_COLLECTION: "1", NEXT_PUBLIC_TEAMS_CLIENT_ID: teamsClient }
    : { NODE_ENV: "production", NEXT_PUBLIC_M365_HOSTED: "1", NEXT_PUBLIC_TEAMS_CLIENT_ID: teamsClient };
  const context = { exports: {}, process: { env }, console: { warn() {} }, URL, FormData, Response, Headers, AbortSignal,
    window: { location: new URL(origin) }, fetch: () => assert.fail("no direct request"), require: name => {
      if (name === "@azure/msal-browser") return { CacheLookupPolicy: {}, LogLevel: { Error: 0 }, PublicClientApplication,
        InteractionRequiredAuthError: class extends Error {} };
      if (name === "@/lib/msal") return { msalInstance };
      if (name === "./entra-graph-collection") return { SECTIONS: {}, ENTRA_CATEGORIES: [], ENTRA_GRAPH_SCOPES: [] };
      throw new Error(`unexpected module ${name}`);
    } };
  vm.runInNewContext(ts.transpileModule(fs.readFileSync(new URL("../lib/entra-final-config.ts", import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText, context);
  const generate = (who = A, selected = ["teams:messaging-settings"]) => {
    active = accountOf(who);
    const form = new FormData();
    form.set("selected", JSON.stringify(selected));
    return context.exports.startEntraGeneration(who.tenant, form, new AbortController().signal, async (_path, init) => {
      calls.posts.push({ graph: init.body.get("teamsGraphToken"), teams: init.body.get("teamsToken"),
        tenant: init.headers["X-Teams-Selected-Tenant"], operator: init.headers["X-Teams-Selected-Operator"] });
      return Response.json({ task_id: `entra-${"a".repeat(32)}` }, { status: 202 });
    });
  };
  return { generate, calls, access: context.exports.stageCTeamsAccess };
}
const posted = who => ({ graph: `graph-${who.tenant}`, teams: `teams-${who.tenant}`, tenant: who.tenant, operator: who.operator });

test("browser: silent sign-in opens no window, and each tenant gets its own client, authority and tokens", async () => {
  const run = browser();
  await run.generate(A);
  await run.generate(B);
  assert.deepEqual(run.calls.posts, [posted(A), posted(B)]);
  assert.equal(run.calls.popups.length, 0);
  // Nothing is kept between acquisitions: a new memory-only client each time, cleared once.
  assert.equal(run.calls.clients.length, 2);
  for (const client of run.calls.clients) {
    assert.deepEqual([client.cleared, client.options.auth.clientId, client.options.auth.redirectUri], [1, teamsClient, `${site}/blank.html`]);
    assert.deepEqual({ ...client.options.cache }, { cacheLocation: "memoryStorage", temporaryCacheLocation: "memoryStorage" });
  }
});

test("browser: a sign-in that needs interaction opens one window of the same client, tenant and account", async () => {
  for (const silentGraph of [failure("login_required"), failure("interaction_required"), failure("monitor_window_timeout"),
    failure("invalid_grant", { errorMessage: "AADSTS50076: private", claims: "{}" })]) {
    const run = browser({ silentGraph });
    await run.generate(B);
    assert.deepEqual(run.calls.posts, [posted(B)]);
    assert.equal(run.calls.popups.length, 1, silentGraph.errorCode);
    const [{ authority, loginHint, scopes }] = run.calls.popups;
    assert.deepEqual([authority, loginHint], [`https://login.microsoftonline.com/${B.tenant}`, B.upn]);
    assert.deepEqual([...scopes], ["https://graph.microsoft.com/Organization.Read.All", "https://graph.microsoft.com/User.Read"]);
    assert.deepEqual([run.calls.clients.length, run.calls.clients[0].cleared, run.calls.main.length], [1, 1, 0]);
  }
  // Only the Teams scope needs interaction: still one window, for that scope.
  const teamsOnly = browser({ silentTeams: failure("interaction_required") });
  await teamsOnly.generate(A);
  assert.deepEqual(teamsOnly.calls.popups.map(request => [...request.scopes]), [["48ac35b8-9aa8-4d74-927d-1f4a14a0b239/user_impersonation"]]);
  // Never a second window in one Generate.
  const twice = browser({ silentGraph: failure("login_required"), silentTeams: failure("interaction_required") });
  await assert.rejects(twice.generate(A), /sign-in did not complete/);
  assert.deepEqual([twice.calls.popups.length, twice.calls.posts.length], [1, 0]);
});

test("browser: Teams is authorized first after the click on the hosted site, and last as before on local Windows", async () => {
  const selected = ["intune:device-compliance", "teams:messaging-settings"];
  const hosted = browser({ silentGraph: failure("login_required") });
  await hosted.generate(A, selected);
  assert.deepEqual(hosted.calls.order, ["teams-graph", "popup", "teams-admin", "intune"]);
  const local = browser({ local: true });
  await local.generate(A, selected);
  assert.deepEqual(local.calls.order, ["intune", "teams-graph", "teams-admin"]);
});

test("browser: missing approval, a refused assignment or an access policy opens no window", async () => {
  const approval = /administrator of the client tenant must approve the Microsoft Teams app/;
  for (const [silentGraph, message] of [[failure("consent_required"), approval],
    [failure("interaction_required", { subError: "consent_required" }), approval],
    [failure("interaction_required", { errorMessage: "AADSTS65001: private" }), approval],
    [failure("unauthorized_client", { errorMessage: "AADSTS700016: private" }), approval],
    [failure("interaction_required", { errorMessage: "AADSTS50105: private" }), /authorization failed/],
    [failure("interaction_required", { errorMessage: "AADSTS53003: private" }), /authorization failed/],
    [failure("post_request_failed"), /silent sign-in failed/]]) {
    const run = browser({ silentGraph });
    await assert.rejects(run.generate(B), error => message.test(error.message) && !error.message.includes("private"));
    assert.deepEqual([run.calls.popups.length, run.calls.main.length, run.calls.posts.length], [0, 0, 0], silentGraph.errorMessage);
  }
});

test("browser: a closed or blocked window, missing approval or another account or tenant collects nothing", async () => {
  for (const [popup, message] of [[failure("user_cancelled"), /window was closed .* approve the Microsoft Teams app/],
    [failure("popup_window_error"), /browser blocked it\. Select Generate again\. .*allow pop-up windows for this site/],
    [failure("empty_window_error"), /browser blocked it/], [failure("server_error"), /sign-in did not complete/],
    [failure("access_denied", { errorMessage: "AADSTS65004: private" }), /administrator of the client tenant must approve/],
    [{ tenantId: A.tenant }, /different account or tenant/], [{ account: accountOf(A) }, /different account or tenant/],
    [{ account: { ...accountOf(B), homeAccountId: "other" } }, /different account or tenant/],
    [{ account: { ...accountOf(B), idTokenClaims: { oid: other, tid: B.tenant } } }, /different account or tenant/],
    [{ account: { ...accountOf(B), idTokenClaims: { oid: B.operator, tid: A.tenant } } }, /different account or tenant/],
    [{ account: null }, /different account or tenant/]]) {
    const run = browser({ silentGraph: failure("login_required"), popup });
    await assert.rejects(run.generate(B), error => message.test(error.message) && !error.message.includes("private"));
    assert.deepEqual([run.calls.popups.length, run.calls.main.length, run.calls.posts.length, run.calls.clients[0].cleared], [1, 0, 0, 1]);
  }
});

test("browser: once the silent step has failed, the window opens at the click, for that connection only", async () => {
  // The connection check already found out that this browser blocks the silent step.
  const checked = browser({ silentGraph: failure("monitor_window_timeout") });
  assert.equal(await checked.access(A.tenant), null);
  await checked.generate(A);
  await checked.generate(A);
  assert.deepEqual(checked.calls.order, ["teams-graph", "popup", "teams-admin", "popup", "teams-admin"]);
  await checked.generate(B);
  assert.deepEqual(checked.calls.order.slice(5), ["teams-graph", "popup", "teams-admin"]);
  assert.deepEqual(checked.calls.posts, [posted(A), posted(A), posted(B)]);
  // A blocked window: the next click opens it without the silent step.
  const blocked = browser({ silentGraph: failure("monitor_window_timeout"), popup: failure("popup_window_error") });
  await assert.rejects(blocked.generate(A), /browser blocked it/);
  await assert.rejects(blocked.generate(A), /browser blocked it/);
  assert.deepEqual(blocked.calls.order, ["teams-graph", "popup", "popup"]);
  // Missing approval is not solved by a window, so nothing is remembered.
  const approval = browser({ silentGraph: failure("consent_required") });
  for (let i = 0; i < 2; i++) await assert.rejects(approval.generate(A), /must approve/);
  assert.equal(approval.calls.popups.length, 0);
});

test("browser: the connection check and local Windows development never open a window", async () => {
  for (const code of ["login_required", "interaction_required", "monitor_window_timeout"]) {
    const check = browser({ silentGraph: failure(code) });
    assert.equal(await check.access(A.tenant), null);
    const local = browser({ local: true, silentGraph: failure(code) });
    await assert.rejects(local.generate(A), /No sign-in window was opened/);
    assert.equal(await local.access(A.tenant), null);
    assert.deepEqual([check.calls.popups.length, local.calls.popups.length], [0, 0], code);
  }
});

test("the real MSAL library keeps the Teams window's state and cleanup away from the main client", async t => {
  class Storage {
    getItem(key) { return this[key] ?? null; }
    setItem(key, value) { this[key] = value; }
    removeItem(key) { delete this[key]; }
  }
  const sessionStorage = new Storage();
  const previous = { window: globalThis.window, BroadcastChannel: globalThis.BroadcastChannel };
  t.after(() => Object.assign(globalThis, previous));
  globalThis.window = { sessionStorage, crypto: globalThis.crypto, location: new URL(site) };
  globalThis.BroadcastChannel = undefined;
  const run = browser();
  await run.generate(A);
  const main = new RealMsalClient({ auth: { clientId: mainClient }, cache: { cacheLocation: "sessionStorage" } });
  const second = new RealMsalClient({ auth: { clientId: teamsClient }, cache: { ...run.calls.clients[0].options.cache } });
  main.setActiveAccount(accountOf(A));
  const before = { ...sessionStorage };
  const state = client => client.controller.browserStorage;
  state(second).setInteractionInProgress(true);
  assert.deepEqual([state(second).isInteractionInProgress(), state(main).isInteractionInProgress()], [true, false]);
  await second.clearCache();
  assert.deepEqual({ ...sessionStorage }, before);
  // And the other way round: a window of the main client is not ended by the second client.
  state(main).setInteractionInProgress(true);
  await second.clearCache();
  assert.equal(state(main).isInteractionInProgress(), true);
});
