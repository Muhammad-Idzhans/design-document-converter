// Exchange Online, Defender, Purview and Alert Policies on the hosted (Azure Test) site. Synthetic data only; nothing contacts Microsoft.
import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import ts from "typescript";
import { execFile, spawnSync } from "node:child_process";
import { createRequire } from "node:module";
import { gunzipSync } from "node:zlib";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);
const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8").replace(/\r\n/g, "\n");
const compile = text => ts.transpileModule(text, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const compiled = compile(source);
const compiledWorker = compile(fs.readFileSync(new URL("../app/api/m365/hosted-worker.ts", import.meta.url), "utf8"));
const HOST = "test.example.invalid";
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const upn = "operator@example.invalid";
const verified = { tenant, operator, upn };
// A second client tenant, where the operator is a guest: Microsoft Graph then returns this form of the account name.
const tenantB = "aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa";
const operatorB = "bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb";
const verifiedB = { tenant: tenantB, operator: operatorB, upn: "operator_example.invalid#EXT#@client-b.example.invalid" };
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com", scp: "Exchange.Manage",
  tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;
const SERVICES = { EXCHANGE_COLLECTION_ENABLED: "1", DEFENDER_COLLECTION_ENABLED: "1", DEFENDER_PHASE3H_COLLECTION: "1",
  EXCHANGE_PROBE_TENANT_ID: tenant, NEXT_PUBLIC_AZURE_CLIENT_ID: client, NEXTAUTH_SECRET: "x".repeat(32) };
// The hosted site never uses the tenant of the local settings.
const HOSTED = { ...SERVICES, EXCHANGE_PROBE_TENANT_ID: other, M365_ALLOWED_TENANTS: `${tenant}, ${tenantB}`, NODE_ENV: "production", M365_HOSTED_COLLECTION: "1", M365_STAGE_C: "1", WEBSITE_HOSTNAME: HOST,
  NEXTAUTH_URL: "https://" + HOST };
const LOCAL = { ...SERVICES, NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", SystemRoot: "C:\\Windows" };
const COMPLIANCE = { PURVIEW_COLLECTION_ENABLED: "1", ALERT_POLICY_COLLECTION_ENABLED: "1", NEXT_PUBLIC_PURVIEW_READ_PILOT: "1",
  NEXT_PUBLIC_PURVIEW_PILOT: "1", ALERT_POLICY_DIAGNOSTIC: "1", GROUP_PROPERTY_DIAGNOSTIC: "1", NEXT_PUBLIC_DEFENDER_PILOT: "1" };
// The switches of the hosted site itself. Without them the ones above change nothing there.
const COMPLIANCE_HOSTED = { PURVIEW_COLLECTION_ENABLED: "1", PURVIEW_HOSTED_COLLECTION: "1", ALERT_POLICY_COLLECTION_ENABLED: "1",
  ALERT_POLICY_HOSTED_COLLECTION: "1" };
const plain = value => JSON.parse(JSON.stringify(value));
// A script that is too long for a command line travels compressed before the job.
const jobOf = input => JSON.parse(input.slice(input.indexOf("\n") + 1));

const SHELL = { executable: "/runtime/pwsh/pwsh", args: script => ["-Hosted", script],
  options: { env: { NODE_ENV: "production", HOME: "/private" }, cwd: "/private", killSignal: "SIGKILL" } };
class HostedWorkerError extends Error { constructor(reason) { super("Server message: " + reason); this.reason = reason; } }

// worker: the parsed worker result. hosted: replaces withHostedPowerShell. exec: replaces the process start.
function load({ env = HOSTED, platform = "linux", worker = {}, hosted, exec } = {}) {
  const calls = [];
  const logs = [];
  const turns = [];
  const process = { platform, env: Object.fromEntries(Object.entries(env).filter(([, value]) => value !== undefined)) };
  const stubs = {
    "../runtime": runtimeModule(process),
    "../hosted-worker": { HostedWorkerError, withHostedPowerShell: hosted ?? (async (run, signal) => {
      turns.push(signal);
      return run(SHELL);
    }) },
    "next-auth/jwt": { getToken: async () => ({ sub: "owner" }) },
    "node:child_process": { execFile: exec ?? ((file, args, options, callback) => {
      const call = { file, args, options };
      calls.push(call);
      return { stdin: { on() {}, end(input) { call.job = jobOf(input); call.input = input; callback(null, JSON.stringify(worker)); } } };
    }) },
  };
  const context = { exports: {}, Buffer, URL, Date, TextDecoder, AbortSignal, process,
    console: { warn: line => logs.push(String(line)) }, require: name => stubs[name] ?? require(name) };
  vm.runInNewContext(compiled, context);
  return { mail: context.exports, calls, logs, turns };
}

const request = (headers = {}, host = HOST, site = "https://" + HOST) => {
  const all = { host, origin: site, "sec-fetch-site": "same-origin", "x-exchange-selected-tenant": tenant,
    "x-exchange-selected-operator": operator, ...headers };
  for (const name of Object.keys(all)) if (all[name] === undefined) delete all[name];
  // Behind App Service the server's own address is not the public one.
  return new Request(site.startsWith("https") ? "http://0.0.0.0:8080/x" : site + "/x", { method: "POST", headers: all });
};
const tokenB = (claims = {}) => token({ tid: tenantB, oid: operatorB, ...claims });
const requestB = (headers = {}) => request({ "x-exchange-selected-tenant": tenantB, "x-exchange-selected-operator": operatorB, ...headers });
const localRequest = () => request({}, "localhost:3000", "http://localhost:3000");
const exchangeResult = { accepted: true, tenantMatch: true, stage: "reads", disconnected: true, transport: "ok", organization: "ok",
  mailboxes: "skipped", groups: {}, reads: {} };
const defenderResult = { connection: "accepted", sessionIdentity: "verified", imported: true, cleanup: "confirmed", stage: "complete",
  execution: "succeeded", count: 1, limitExceeded: false, capturedAt: "2026-12-25T00:00:00.0000000Z", records: [{ Name: "s", Enabled: true }] };
const purviewResult = { connection: "accepted", sessionIdentity: "verified", imports: { "Get-Label": true }, cleanup: "confirmed",
  stage: "complete", failure: null, execution: "captured", count: 1, limitExceeded: false, invalidRecords: 0,
  capturedAt: "2026-12-25T00:00:00.0000000Z", records: [{ Name: "s", Priority: 0 }] };
const alertResult = { connection: "accepted", sessionIdentity: "verified", imported: true, cleanup: "confirmed", stage: "complete",
  execution: "captured", count: 1, limitExceeded: false, capturedAt: "2026-12-25T00:00:00.0000000Z", failure: null,
  records: [{ Name: "s", Category: "MailFlow", Disabled: false }], excluded: { otherCategory: 0, disabled: 0, unclassified: 0 } };
const exchange = (loaded, req = request(), operatorArg = verified, signal) =>
  loaded.mail.readExchangeConfiguration(req, token(), tenant, ["exchange:mail-flow"], operatorArg, signal);
const defender = (loaded, req = request(), operatorArg = verified, signal) =>
  loaded.mail.collectInitialDefenderConfiguration(req, token(), tenant, ["defender:dkim"], operatorArg, signal);

test("hosted collection needs the full hosted configuration, the site's own page and the verified operator", async () => {
  assert.equal(plain(await exchange(load({ worker: exchangeResult }))).transport, "ok");
  assert.equal(plain(await defender(load({ worker: defenderResult }))).payload.results[0].status, "captured");
  const refused = async (options, req, operatorArg, statuses, label) => {
    for (const collect of [exchange, defender]) {
      const loaded = load({ worker: collect === exchange ? exchangeResult : defenderResult, ...options });
      await assert.rejects(collect(loaded, req, operatorArg), error => statuses.includes(error.status), label);
      assert.equal(loaded.calls.length, 0, label);
    }
  };
  for (const change of [{ M365_HOSTED_COLLECTION: undefined }, { M365_STAGE_C: undefined }, { NODE_ENV: "development" },
    { WEBSITE_HOSTNAME: undefined }, { NEXTAUTH_URL: "https://other.example.invalid" }, { DISABLE_AUTH: "true" },
    { NEXT_PUBLIC_DISABLE_AUTH: "true" }, { EXCHANGE_COLLECTION_ENABLED: undefined, DEFENDER_COLLECTION_ENABLED: undefined }]) {
    await refused({ env: { ...HOSTED, ...change } }, request(), verified, [404], JSON.stringify(change));
  }
  await refused({ platform: "win32" }, request(), verified, [404], "platform");
  for (const headers of [{ host: "other.example.invalid" }, { origin: "https://other.example.invalid" }, { origin: undefined },
    { "sec-fetch-site": "cross-site" }, { authorization: "Bearer x" }, { "x-exchange-selected-tenant": other },
    { "x-exchange-selected-operator": other }]) {
    await refused({}, request(headers), verified, [403], JSON.stringify(headers));
  }
  // Each service keeps its own switch.
  await assert.rejects(exchange(load({ env: { ...HOSTED, EXCHANGE_COLLECTION_ENABLED: undefined } })), error => error.status === 404);
  await assert.rejects(defender(load({ env: { ...HOSTED, DEFENDER_COLLECTION_ENABLED: undefined } })), error => error.status === 404);
  // The configured local operator is never a substitute for the verified connection.
  const configured = { ...HOSTED, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn };
  await refused({ env: configured }, request(), null, [403], "no verified operator");
  assert.throws(() => load({ env: configured }).mail.requireExchangeFamilyIdentity(request(), token(), tenant,
    { exchange: true, defender: false, purview: false }), error => error.status === 403);
});

test("the hosted worker starts with the hosted program, arguments and environment; local Windows starts as before", async () => {
  const hosted = load({ worker: exchangeResult, env: { ...HOSTED, SystemRoot: "x", PATH: "y" } });
  const { signal } = new AbortController();
  await exchange(hosted, request(), verified, signal);
  const [call] = hosted.calls;
  assert.deepEqual([call.file, call.args[0], call.args.length], [SHELL.executable, "-Hosted", 2]);
  assert.deepEqual([plain(call.options.env), call.options.cwd, call.options.killSignal], [SHELL.options.env, "/private", "SIGKILL"]);
  assert.deepEqual([call.options.timeout, call.options.maxBuffer, call.options.signal === signal, hosted.turns[0] === signal],
    [75_000, 8192, true, true]);
  assert.deepEqual([call.job.tenant, call.job.operator], [tenant, upn]);
  assert.ok(call.args[1].length < 128 * 1024 && !Buffer.from(call.args[1], "base64").toString("utf16le").includes(call.job.token));

  const local = load({ worker: exchangeResult, platform: "win32", hosted: () => assert.fail("local uses no hosted worker"),
    env: { ...LOCAL, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn } });
  await exchange(local, localRequest(), undefined);
  assert.equal(local.calls[0].file, path.join("C:\\Windows", "System32", "WindowsPowerShell", "v1.0", "powershell.exe"));
  assert.deepEqual(plain(local.calls[0].args.slice(0, -1)),
    ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand"]);
  assert.equal(local.calls[0].args.at(-1), call.args[1]); // the same script
  assert.deepEqual([local.calls[0].options.killSignal, local.calls[0].options.cwd, local.calls[0].options.timeout], [undefined, undefined, 75_000]);
});

test("a hosted worker that cannot start is a clear 503, never an empty, failed or denied read", async () => {
  const fail = cause => ({ hosted: async () => { throw cause; } });
  for (const [cause, message] of [[new HostedWorkerError("low-memory"), /Server message: low-memory/],
    [new HostedWorkerError("runtime-unavailable"), /runtime-unavailable/],
    [new Error("ENOSPC /private/path"), /^The PowerShell worker could not be started\. Nothing was collected\.$/]]) {
    for (const collect of [exchange, defender]) {
      const loaded = load(fail(cause));
      await assert.rejects(collect(loaded), error => error.status === 503 && error.workerTimeout === false && message.test(error.message));
      assert.doesNotMatch(loaded.logs.join("\n"), /private\/path/);
    }
    // For the selector nothing was checked, so nothing is known: neither denied nor unverified.
    assert.deepEqual(plain(await load(fail(cause)).mail.discoverExchangeFamilyAccess(token(), { tenant, operator: upn },
      new AbortController().signal)), {});
  }
  // A worker that starts and then fails or is stopped keeps the existing closed outcomes.
  const stopped = error => load({ exec: (file, args, options, callback) => {
    setImmediate(() => callback(error, ""));
    return { stdin: { on() {}, end() {} } };
  } });
  await assert.rejects(exchange(stopped(Object.assign(new Error("x"), { killed: true, signal: "SIGKILL" }))),
    error => error.status === 504 && error.workerTimeout === true);
  await assert.rejects(exchange(stopped(Object.assign(new Error("x"), { code: 1 }))), error => error.status === 502);
});

test("a cancelled hosted worker gives up its turn only after its process has ended", async () => {
  let child;
  let ended;
  const loaded = load({
    hosted: async run => { try { return await run(SHELL); } finally { ended = child.exitCode !== null || child.signalCode !== null; } },
    exec: (file, args, options, callback) => child = execFile(process.execPath, ["-e", "setInterval(() => {}, 1000)"],
      { signal: options.signal, killSignal: options.killSignal, timeout: 20_000 }, callback),
  });
  const cancel = new AbortController();
  setTimeout(() => cancel.abort(), 300);
  await assert.rejects(exchange(loaded, request(), verified, cancel.signal), error => error.status === 502);
  assert.equal(ended, true);
  // Cancelled while it waits for its turn: nothing starts, and the selector stays closed as for a cancelled local worker.
  const waiting = load({ hosted: async (_run, signal) => signal.throwIfAborted() });
  await assert.rejects(exchange(waiting, request(), verified, cancel.signal), error => error.status === 502);
  const statuses = Object.values(await waiting.mail.discoverExchangeFamilyAccess(token(), { tenant, operator: upn }, cancel.signal));
  assert.ok(statuses.length && statuses.every(value => value === "unverified"));
});

test("Purview, Alert Policies, pilots and diagnostics stay off on the hosted site without its own switches", async () => {
  const env = { ...HOSTED, ...COMPLIANCE, PURVIEW_DETAIL_SHAPE_PILOT: "1", EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn };
  const loaded = load({ env, worker: { module: true } });
  const { mail } = loaded;
  assert.deepEqual([mail.purviewCollectionEnabled(), mail.alertPolicyCollectionEnabled()], [false, false]);
  const rejected = async (start, statuses, label) => assert.rejects(async () => start(), error => statuses.includes(error.status), label);
  await rejected(() => mail.collectPurviewConfiguration(request(), token(), tenant, ["purview:sensitivity-labels"], verified), [404], "purview");
  await rejected(() => mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], verified), [503], "alerts");
  await rejected(() => mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:mail-flow", "exchange:alert-policies"], verified), [503], "mixed");
  for (const mode of ["standard", "property_diagnostic"]) {
    await rejected(() => mail.readPurviewImportPilot(request(), token(), tenant, mode), [404], mode);
  }
  for (const name of ["readAlertPolicyDiagnostic", "readGroupPropertyDiagnostic", "readDefenderAuthorizationPilot", "readDefenderStructurePilot"]) {
    await rejected(() => mail[name](request(), token(), tenant), [404], name);
  }
  assert.equal(loaded.calls.length, 0);

  // Access discovery opens only the Exchange Online session. The other categories are left out: not checked, not denied.
  const plan = plain(mail.exchangeFamilyDiscoveryPlan());
  assert.deepEqual(plan.compliance, []);
  assert.ok(plan.exchange.length > 5 && !Object.keys(plan.sources).some(key => key.startsWith("purview:") || key === "exchange:alert-policies"));
  assert.deepEqual(plain(mail.approvedDiscoveryIdentity(request(), token(), tenant, verified)), { tenant, operator: upn });
  const refusedSession = { module: true, compliance: null, exchange: { connection: "failed", sessionIdentity: "unverified",
    cleanup: "confirmed", stage: "connect", complete: false, commands: [], failure: { httpStatus: 403 } } };
  const discovery = load({ env, worker: refusedSession });
  const statuses = plain(await discovery.mail.discoverExchangeFamilyAccess(token(), { tenant, operator: upn }, new AbortController().signal));
  assert.equal(statuses["exchange:mail-flow"], "denied");
  assert.ok(!Object.keys(statuses).some(key => key.startsWith("purview:") || key === "exchange:alert-policies"));
  assert.deepEqual([discovery.calls.length, discovery.calls[0].options.timeout], [1, 60_000]);
  // Purview alone does not open the hosted gate; on local Windows the same switches still work.
  assert.throws(() => load({ env: { ...env, EXCHANGE_COLLECTION_ENABLED: undefined, DEFENDER_COLLECTION_ENABLED: undefined } })
    .mail.requireLocalExchange(request()), error => error.status === 404);
  const local = load({ env: { ...LOCAL, ...COMPLIANCE }, platform: "win32" }).mail;
  assert.deepEqual([local.purviewCollectionEnabled(), local.alertPolicyCollectionEnabled()], [true, true]);
});

test("on the hosted site Purview and Alert Policies each need their own second switch", async () => {
  const start = (off, worker) => load({ env: { ...HOSTED, ...COMPLIANCE, ...COMPLIANCE_HOSTED, ...off }, worker });
  const purviewKeys = mail => Object.keys(plain(mail.exchangeFamilyDiscoveryPlan().sources)).filter(key => key.startsWith("purview:"));
  const run = (loaded, name) => collectors[name](loaded, request(), token(), tenant, verified);
  for (const [off, purview, alerts] of [[{}, true, true], [{ PURVIEW_HOSTED_COLLECTION: undefined }, false, true],
    [{ PURVIEW_HOSTED_COLLECTION: "true" }, false, true], [{ PURVIEW_COLLECTION_ENABLED: undefined }, false, true],
    [{ ALERT_POLICY_HOSTED_COLLECTION: undefined }, true, false], [{ ALERT_POLICY_COLLECTION_ENABLED: undefined }, true, false]]) {
    const label = JSON.stringify(off);
    const { mail } = start(off);
    assert.deepEqual([mail.purviewCollectionEnabled(), mail.alertPolicyCollectionEnabled()], [purview, alerts], label);
    // The check of the selector asks only for what is switched on.
    const plan = plain(mail.exchangeFamilyDiscoveryPlan());
    assert.deepEqual([purviewKeys(mail).length > 0, plan.compliance.includes("Get-ProtectionAlert"), plan.compliance.includes("Get-Label")],
      [purview, alerts, purview], label);
    for (const [name, on, worker, status] of [["purview", purview, purviewResult, 404], ["alerts", alerts, alertResult, 503]]) {
      const loaded = start(off, worker);
      if (on) await run(loaded, name);
      else await assert.rejects(async () => run(loaded, name), error => error.status === status, label);
      assert.equal(loaded.calls.length, on ? 1 : 0, label);
    }
  }
  // Purview works without the switches of Exchange Online and Defender.
  assert.equal(plain(await run(start({ EXCHANGE_COLLECTION_ENABLED: undefined, DEFENDER_COLLECTION_ENABLED: undefined }, purviewResult),
    "purview")).payload.results[0].status, "captured");
  // The same switches never open a pilot or a diagnostic.
  const loaded = load({ env: { ...HOSTED, ...COMPLIANCE, ...COMPLIANCE_HOSTED, PURVIEW_DETAIL_SHAPE_PILOT: "1",
    EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn } });
  for (const name of ["readPurviewImportPilot", "readAlertPolicyDiagnostic", "readGroupPropertyDiagnostic", "readDefenderAuthorizationPilot",
    "readDefenderStructurePilot"]) {
    await assert.rejects(async () => loaded.mail[name](request(), token(), tenant, "standard"), error => [403, 404].includes(error.status), name);
  }
  assert.equal(loaded.calls.length, 0);
});

test("hosted Purview and Alert Policies: own tenant and token, the script outside the command line, no permission shown as such", async () => {
  const env = { ...HOSTED, ...COMPLIANCE_HOSTED };
  for (const [name, worker] of [["purview", purviewResult], ["alerts", alertResult]]) {
    const loaded = load({ env, worker });
    const { signal } = new AbortController();
    const results = [await collectors[name](loaded, request(), token(), tenant, verified, signal),
      await collectors[name](loaded, requestB(), tokenB(), tenantB, verifiedB, signal)].map(plain);
    assert.deepEqual(results.map(result => name === "purview" ? [result.verifiedTenantId, result.verifiedOperatorId]
      : [result.tenant, result.operatorId]), [[tenant, operator], [tenantB, operatorB]]);
    assert.deepEqual(loaded.calls.map(({ job }) => [job.tenant, job.operator]), [[tenant, upn], [tenantB, verifiedB.upn]]);
    for (const call of loaded.calls) {
      assert.deepEqual([call.file, call.options.cwd, call.options.killSignal, call.options.timeout], [SHELL.executable, "/private", "SIGKILL", 75_000]);
      // Linux accepts at most 128 KiB in one argument, and the token never enters it.
      assert.ok(call.args[1].length < 128 * 1024 && !Buffer.from(call.args[1], "base64").toString("utf16le").includes(call.job.token));
    }
    // The local collection sends the same script and job form.
    const local = load({ platform: "win32", worker, hosted: () => assert.fail("local uses no hosted worker"),
      env: { ...LOCAL, ...COMPLIANCE, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn } });
    await collectors[name](local, localRequest(), token(), tenant, undefined, signal);
    assert.equal(local.calls[0].args.at(-1), loaded.calls[0].args[1]);
    assert.deepEqual(Object.keys(local.calls[0].job), Object.keys(loaded.calls[0].job));

    const status = async (change, extra = {}) => {
      const result = plain(await collectors[name](load({ env, worker: { ...worker, ...change }, ...extra }), request(), token(), tenant, verified));
      return name === "purview" ? result.payload.results[0].status : result.alertPolicies;
    };
    // A missing role is shown as such.
    assert.equal(await status({ execution: "permission_denied", count: 0, records: [] }), "permission_denied");
    assert.equal(await status({ connection: "not_attempted", sessionIdentity: "unverified", execution: "not_attempted", stage: "connect",
      count: 0, records: [], failure: { category: "OperationStopped", exceptionType: "UnauthorizedAccessException", innerType: "none",
        webStatus: "none", httpStatus: 0, aadstsCodes: [], pathScope: "none", messageClass: null,
        origin: ["Microsoft.Exchange.Management.ExoPowershellSnapin.NewEXOModule.ProcessRecord"] } }), "permission_denied");
  }
});

test("a Purview or Alert Policies worker without a usable result costs only what it was reading, and never looks empty", async () => {
  const env = { ...HOSTED, ...COMPLIANCE_HOSTED };
  const labels = "purview:sensitivity-labels", publishing = "purview:label-publishing-policies";
  const ended = (error, stdout = "") => ({ error, stdout });
  // answer: what the first compliance worker gives. Every later one, and every other service, answers normally.
  const start = (answer, options = {}) => {
    const compliance = [];
    const loaded = load({ env: { ...env, ...options.env }, platform: options.platform,
      hosted: options.hosted, exec: (file, args, settings, callback) => ({ stdin: { on() {}, end(input) {
        const { command, categories } = jobOf(input);
        if (!command || command === "Get-DkimSigningConfig") return callback(null, JSON.stringify(command ? defenderResult : { ...exchangeResult, categories }));
        compliance.push(command);
        const good = command === "Get-ProtectionAlert" ? alertResult : { ...purviewResult, imports: { [command]: true } };
        const given = compliance.length > 1 ? good : typeof answer === "function" ? answer(good) : answer;
        if (given?.error !== undefined) return callback(given.error, given.stdout);
        callback(null, typeof given === "string" ? given : JSON.stringify(given));
      } } }) });
    return { ...loaded, compliance };
  };
  const refusedAt = (failure, change = {}) => good => ({ ...good, connection: "not_attempted", sessionIdentity: "unverified", stage: "connect",
    execution: "not_attempted", count: 0, records: [], failure: { httpStatus: 0, category: "OperationStopped", ...failure }, ...change });
  const killed = Object.assign(new Error("x"), { killed: true, signal: "SIGKILL" });
  // name: the answer, and whether the rest of the request still tries a compliance session.
  const cases = {
    "time-out": [ended(killed), false], "crash": [ended(Object.assign(new Error("x"), { code: 134 })), false],
    "no output": [ended(null), false], "output that is no result": ["Unhandled exception. System.Exception", false],
    "module cannot be loaded": [refusedAt({ exceptionType: "FileNotFoundException" }, { stage: "runtime", cleanup: "not_required" }), false],
    "connection fails": [refusedAt({ exceptionType: "SystemException" }), false],
    "token rejected": [refusedAt({ httpStatus: 401 }), false],
    "connection fails, end unknown": [refusedAt({}, { cleanup: "unconfirmed" }), false],
    "session not seen closed": [good => ({ ...good, cleanup: "unconfirmed" }), true],
    "stops after the verified connection": [good => ({ ...good, stage: "import", execution: "not_attempted" }), true],
    "unknown result": [good => ({ ...good, execution: "other" }), true], "no records": [good => ({ ...good, records: "x" }), true],
  };
  const purview = (run, refusals, signal) => run.mail.collectPurviewConfiguration(request(), token(), tenant, [labels, publishing], verified, signal, refusals);
  const exchangeWithAlerts = (run, refusals, signal) =>
    run.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:mail-flow", "exchange:alert-policies"], verified, signal, refusals);
  for (const [name, [answer, again]] of Object.entries(cases)) {
    const refusals = {};
    const run = start(answer);
    const { results } = plain(await purview(run, refusals)).payload;
    assert.deepEqual(results.map(({ categoryId, status, records }) => [categoryId, status, records.length]),
      [[labels, "retrieval_failed", 0], [publishing, again ? "captured" : "retrieval_failed", again ? 1 : 0]], name);
    assert.deepEqual([run.compliance.length, plain(refusals)], again ? [2, {}] : [1, { compliance: "retrieval_failed" }], name);
    // The regular categories of the same request keep their result; Defender afterwards is still read.
    const mixed = start(answer), shared = {};
    const both = plain(await exchangeWithAlerts(mixed, shared));
    assert.deepEqual([both.transport, both.organization, both.alertPolicies, both.sources["Get-ProtectionAlert"].records], ["ok", "ok", "failed", []], name);
    const defended = plain(await mixed.mail.collectInitialDefenderConfiguration(request(), token(), tenant, ["defender:dkim"], verified, undefined, shared));
    assert.equal(defended.payload.results[0].status, "captured", name);
    assert.equal(plain(await purview(mixed, shared)).payload.results.every(({ status }) => status === (again ? "captured" : "retrieval_failed")), true, name);
    assert.equal(mixed.compliance.length, again ? 3 : 1, name);
    // A reason is in the log each time, without tenant, account or token.
    assert.match(run.logs.join("\n"), /\[exchange-worker\] \{"service":"purview"/, name);
    for (const secret of [token(), tenant, operator, upn]) assert.equal([...run.logs, ...mixed.logs].join("\n").includes(secret), false, name);
    // Without a verified connection local Windows keeps the closed failure.
    const local = start(answer, { platform: "win32", env: { ...LOCAL, M365_HOSTED_COLLECTION: undefined, WEBSITE_HOSTNAME: undefined,
      EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn } });
    await assert.rejects(local.mail.collectPurviewConfiguration(localRequest(), token(), tenant, [labels, publishing]),
      error => [502, 504].includes(error.status), name);
  }
  // A worker that never started: not collected here, still a 503 for the services that Microsoft supports on Linux.
  for (const reason of ["low-memory", "runtime-unavailable"]) {
    const hosted = async () => { throw new HostedWorkerError(reason); };
    assert.deepEqual(plain(await purview(start(null, { hosted }))).payload.results.map(({ status }) => status), ["retrieval_failed", "retrieval_failed"]);
    await assert.rejects(exchangeWithAlerts(start(null, { hosted })), error => error.status === 503);
  }

  // These still end the whole request: a session that is not proven to be the client tenant's, a cancelled request, a limit.
  for (const [name, change] of Object.entries({ mismatch: { sessionIdentity: "mismatch", stage: "identity" },
    "not verified": { sessionIdentity: "unverified", stage: "identity" }, "no identity": { sessionIdentity: undefined } })) {
    for (const collect of [purview, exchangeWithAlerts]) {
      const refusals = {};
      await assert.rejects(collect(start(good => ({ ...good, ...change })), refusals), error => error.status === 502, name);
      assert.deepEqual(plain(refusals), {}, name);
    }
  }
  for (const collect of [purview, exchangeWithAlerts]) {
    const cancel = new AbortController();
    await assert.rejects(collect(start(() => { cancel.abort(); return ended(Object.assign(new Error("x"), { name: "AbortError" })); }), {}, cancel.signal),
      error => error.status === 502);
    await assert.rejects(collect(start(good => ({ ...good, limitExceeded: true, execution: "partial" }))), error => error.status === 413);
  }
  await assert.rejects(purview(start(ended(Object.assign(new Error("x"), { code: "ERR_CHILD_PROCESS_STDIO_MAXBUFFER" })))),
    { status: 413, message: "Purview collection exceeds the 7 MiB payload limit." });
});

test("on the hosted site a broken compliance session closes only Purview and Alert Policies in the selector", async () => {
  const env = { ...HOSTED, ...COMPLIANCE_HOSTED };
  const { mail } = load({ env });
  const plan = mail.exchangeFamilyDiscoveryPlan();
  const own = Object.keys(plan.sources).filter(key => plan.sources[key].session === "compliance").sort();
  assert.ok(own.includes("exchange:alert-policies") && own.includes("purview:sensitivity-labels"));
  const session = (commands, change = {}) => ({ connection: "accepted", sessionIdentity: "verified", cleanup: "confirmed", stage: "complete",
    complete: true, commands: [...commands], failure: null, ...change });
  const failed = (failure, change = {}) => session([], { connection: "failed", sessionIdentity: "unverified", stage: "connect", complete: false, failure, ...change });
  const check = (exchange, compliance) => plain(mail.classifyExchangeFamilyAccess({ module: true, exchange, compliance }, plan));
  const good = session(plan.exchange);
  for (const [name, compliance, expected] of [["cleanup", session(plan.compliance, { cleanup: "unconfirmed" }), "unverified"],
    ["token", failed({ httpStatus: 401 }), "unverified"], ["Entra", failed({ aadstsCodes: ["AADSTS50013"] }), "unverified"],
    ["import", session([], { stage: "import", complete: false }), "unverified"], ["no answer", null, "unverified"],
    ["refused", failed({ httpStatus: 403 }), "denied"], ["other failure", failed({ httpStatus: 500 }), null]]) {
    assert.deepEqual(check(good, compliance), expected ? Object.fromEntries(own.map(key => [key, expected]).sort()) : {}, name);
  }
  // What the Exchange Online session showed is kept beside it.
  assert.equal(check(session(["Get-UnifiedGroup"]), session(plan.compliance, { cleanup: "unconfirmed" }))["exchange:mail-flow"], "denied");
  const closed = plain(mail.unverifiedExchangeFamilyAccess(plan));
  for (const [name, exchange, compliance] of [["another tenant", good, session([], { sessionIdentity: "mismatch", stage: "identity", complete: false })],
    ["identity not read", good, session([], { sessionIdentity: "unverified", stage: "identity", complete: false })],
    ["Exchange Online not closed", session(plan.exchange, { cleanup: "unconfirmed" }), null]]) {
    assert.deepEqual(check(exchange, compliance), closed, name);
  }
});

test("the runtime build keeps every version and hash pinned, and nothing else can fetch a module", () => {
  const read = file => fs.readFileSync(new URL("../" + file, import.meta.url), "utf8").replace(/\r\n/g, "\n");
  const build = read("m365-runtime/build.sh");
  const modules = [...build.matchAll(/^module (\S+) (\d+\.\d+\.\d+) ([0-9a-f]{64})$/gm)].map(match => match.slice(1));
  assert.deepEqual(modules, [["ExchangeOnlineManagement", "3.11.1", "0b412656b758d8ea57978af3ea6cd28db8443318c86cf52375545d4341e97591"],
    ["MicrosoftTeams", "8.1.0", "78c5f73347a97b2e4810222e702f79b0fe6d5c8ec4f3b52b4b2891c70b445ab7"],
    ["PnP.PowerShell", "3.5.0", "8cb9c13e5dbbe69573c2d65cbcb05e68d5020902b91692cb735f12dd74a20ce7"]]);
  assert.match(build, /^fetch https:\/\/github\.com\/PowerShell\/PowerShell\/releases\/download\/v7\.6\.11\/powershell-7\.6\.11-linux-x64\.tar\.gz \\\n  8c0150127a24e1d2058b725d205fde9c64217934f9ff7bb1b5e14ccc68a2d798 pwsh\.tar\.gz$/m);
  // One download command, and its file is checked before anything uses it. A wrong hash stops the build.
  assert.equal(build.match(/\b(?:curl|wget)\b/g).length, 1);
  assert.match(build, /^set -euo pipefail$/m);
  assert.match(build, /curl -fsSL[^\n]*fi\n  echo "\$2  \$3" \| sha256sum -c --quiet\n\}/);
  assert.equal(build.match(/^\s*(?:fetch|module) /gm).length, 5); // PowerShell, the line inside module(), three modules
  // The workers load exactly the version of the archive and never install or update one.
  const workers = ["exchange/mail-flow.ts", "teams/collector.ts", "sharepoint/collector.ts", "hosted-worker.ts"]
    .map(file => read("app/api/m365/" + file)).join("\n");
  assert.deepEqual([...new Set(workers.match(/Import-Module ExchangeOnlineManagement[^\n]{0,24}/g))], ["Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1"]);
  assert.doesNotMatch(build + workers, /(?:Install|Update|Save|Find)-(?:Module|PSResource|Package)|Register-PSRepository/i);
  for (const setting of ['POWERSHELL_UPDATECHECK: "Off"', 'PNPPOWERSHELL_UPDATECHECK: "Off"', 'POWERSHELL_TELEMETRY_OPTOUT: "1"']) assert.ok(workers.includes(setting), setting);
});

test("the access answer offers Purview, Alert Policies and SharePoint on the hosted site only with their own switches", async () => {
  const route = compile(fs.readFileSync(new URL("../app/api/m365/entra/access/route.ts", import.meta.url), "utf8"));
  const unavailable = async (env, platform = "linux", keys = ["purview", "exchange:alert-policies"], certificate) => {
    const process = { env, platform };
    const context = { exports: {}, URL, Response, console, process, require: name => name.endsWith("/runtime") ? runtimeModule(process)
      : name.endsWith("/stage-c") ? { stageCRequestAllowed: () => true, stageCSessionIssue: () => null, recordedDenialStatuses: () => ({}),
        verifyStageCBinding: async () => ({ status: "verified", scopes: [], signal: new AbortController().signal }),
        probeStageCCategories: async () => ({}) }
      : name.endsWith("/admin-auth") ? { hostedSigningCertificate: () => ({ failure: certificate }) }
      : name.endsWith("/delegation") ? { intuneCollectionEnabled: () => false } : { getToken: async () => ({ sub: "owner" }) } };
    vm.runInNewContext(route, context);
    const answer = await (await context.exports.GET(request())).json();
    return keys.map(key => !answer.unavailable.includes(key));
  };
  assert.deepEqual(await unavailable({ ...HOSTED, ...COMPLIANCE }), [false, false]);
  assert.deepEqual(await unavailable({ ...HOSTED, PURVIEW_HOSTED_COLLECTION: "1", ALERT_POLICY_HOSTED_COLLECTION: "1" }), [false, false]);
  assert.deepEqual(await unavailable({ ...HOSTED, ...COMPLIANCE, PURVIEW_HOSTED_COLLECTION: "1" }), [true, false]);
  assert.deepEqual(await unavailable({ ...HOSTED, ...COMPLIANCE, ALERT_POLICY_HOSTED_COLLECTION: "1" }), [false, true]);
  assert.deepEqual(await unavailable({ ...LOCAL, ...COMPLIANCE }, "win32"), [true, true]);
  // SharePoint also needs a usable certificate. An expired one takes away only SharePoint, not the whole document.
  const sharePoint = (env, certificate = null) => unavailable({ ...HOSTED, ...env }, "linux", ["sharepoint"], certificate);
  const on = { SHAREPOINT_COLLECTION_ENABLED: "1", SHAREPOINT_HOSTED_CERTIFICATE: "1" };
  assert.deepEqual(await sharePoint(on), [true]);
  assert.deepEqual(await sharePoint(on, "certificate-expired"), [false]);
  for (const name of Object.keys(on)) assert.deepEqual(await sharePoint({ ...on, [name]: undefined }), [false], name);
});

test("a JSON number is an integer in both PowerShell versions, and Windows PowerShell keeps its own rule",
  { skip: process.platform !== "win32" }, () => {
    const start = source.indexOf("function Test-Int($value) {");
    const definition = source.slice(start, source.indexOf("\n}\n", start) + 3);
    assert.equal(source.split(definition).length, 5); // the Exchange Online, Defender, Purview and Alert Policies workers hold the same function
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "test-int-")), "check.ps1");
    // The second copy sees version 7, where ConvertFrom-Json returns every number as [long].
    fs.writeFileSync(file, "\uFEFF" + definition + String.raw`
$json = '{"a":7,"b":-3,"c":4294967295,"d":1.5,"e":"7","f":true}' | ConvertFrom-Json
$out = [ordered]@{ json = @('a','b','c','d','e','f' | ForEach-Object { Test-Int $json.$_ })
    typed = @((Test-Int 7), (Test-Int ([long]7)), (Test-Int ([uint32]7)), (Test-Int $null)) }
` + definition.replace("$PSVersionTable.PSVersion.Major", "7") + String.raw`
$out.core = @((Test-Int ([long]7)), (Test-Int ([long]-3)), (Test-Int ([long]4294967295)), (Test-Int 1.5), (Test-Int '7'))
$out | ConvertTo-Json -Compress
`, "utf8");
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000 });
    fs.rmSync(path.dirname(file), { recursive: true, force: true });
    const result = JSON.parse(run.stdout);
    assert.deepEqual(result.json, [true, true, false, false, false, false]);
    assert.deepEqual(result.typed, [true, false, false, false]);
    assert.deepEqual(result.core, [true, true, false, false, false]);
  });

test("PowerShell 7 lists the settings of a Purview rule in one stable order; Windows PowerShell keeps its own",
  { skip: process.platform !== "win32" }, () => {
    const start = source.indexOf("function ConvertTo-PurviewEntries($value) {");
    const definition = source.slice(start, source.indexOf("\n}\n", start) + 3);
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "entries-")), "check.ps1");
    fs.writeFileSync(file, "\uFEFF" + String.raw`
$invalidValue = [object]::new(); $table = @{ Threshold = $null; AggregationType = $null; TimeWindow = $null; AlertBy = $null }
$ordered = [ordered]@{ Setting = $null; Action = $null }
function Get-Keys($value) { ,@((ConvertTo-PurviewEntries $value)[0].Entries | ForEach-Object { $_.Key }) }
` + definition + String.raw`
$out = [ordered]@{ own = @($table.Keys); windows = Get-Keys $table }
` + definition.replace("$PSVersionTable.PSVersion.Major", "7") + String.raw`
$out.core = Get-Keys $table; $out.ordered = Get-Keys $ordered
$out | ConvertTo-Json -Compress
`, "utf8");
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000 });
    fs.rmSync(path.dirname(file), { recursive: true, force: true });
    const result = JSON.parse(run.stdout);
    assert.deepEqual(result.windows, result.own);
    assert.deepEqual(result.core, ["AggregationType", "AlertBy", "Threshold", "TimeWindow"]);
    assert.deepEqual(result.ordered, ["Setting", "Action"]);
  });

// The uses of an operator's own session: each service and the check of the selector.
const collectors = {
  exchange: (loaded, req, bearer, report, account, signal) =>
    loaded.mail.readExchangeConfiguration(req, bearer, report, ["exchange:mail-flow"], account, signal),
  defender: (loaded, req, bearer, report, account, signal) =>
    loaded.mail.collectInitialDefenderConfiguration(req, bearer, report, ["defender:dkim"], account, signal),
  purview: (loaded, req, bearer, report, account, signal) =>
    loaded.mail.collectPurviewConfiguration(req, bearer, report, ["purview:sensitivity-labels"], account, signal),
  alerts: (loaded, req, bearer, report, account, signal) =>
    loaded.mail.readExchangeConfiguration(req, bearer, report, ["exchange:alert-policies"], account, signal),
  discovery: async (loaded, req, bearer, report, account, signal = req.signal) =>
    loaded.mail.discoverExchangeFamilyAccess(bearer, loaded.mail.approvedDiscoveryIdentity(req, bearer, report, account), signal),
};

test("every collection is refused before a worker unless token, account, report and request belong to one allowed tenant", async () => {
  const refused = async (label, env, ...input) => {
    for (const [name, collect] of Object.entries(collectors)) {
      const loaded = load({ env: { ...HOSTED, ...COMPLIANCE_HOSTED, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn, ...env } });
      await assert.rejects(async () => collect(loaded, ...input), error => [400, 403].includes(error.status), `${label}: ${name}`);
      assert.deepEqual([loaded.calls.length, loaded.turns.length], [0, 0], `${label}: ${name}`);
    }
  };
  await refused("token of B on the connection of A", {}, request(), tokenB(), tenant, verified);
  await refused("token of A on the connection of B", {}, requestB(), token(), tenantB, verifiedB);
  await refused("tenant header of A on the connection of B", {}, requestB({ "x-exchange-selected-tenant": tenant }), tokenB(), tenantB, verifiedB);
  await refused("everything of A on the connection of B", {}, request(), token(), tenant, verifiedB);
  await refused("report of another tenant", {}, requestB(), tokenB(), tenant, verifiedB);
  await refused("another operator of the same tenant", {}, requestB(), tokenB({ oid: operator }), tenantB, verifiedB);
  await refused("another selected operator", {}, requestB({ "x-exchange-selected-operator": operator }), tokenB(), tenantB, verifiedB);
  await refused("a tenant that is not allowed", { M365_ALLOWED_TENANTS: tenant }, requestB(), tokenB(), tenantB, verifiedB);
  await refused("no list of allowed tenants", { M365_ALLOWED_TENANTS: undefined }, request(), token(), tenant, verified);
  await refused("only the local setting names the tenant", { M365_ALLOWED_TENANTS: undefined, EXCHANGE_PROBE_TENANT_ID: tenant },
    request(), token(), tenant, verified);
  // No token, or one that is not the operator's own: a clear error, never the operator of the settings.
  for (const [label, bearer] of [["no token", ""], ["expired", tokenB({ exp: 1 })], ["application", tokenB({ idtyp: "app" })],
    ["other client", tokenB({ azp: other })], ["other audience", tokenB({ aud: "https://graph.microsoft.com" })],
    ["missing scope", tokenB({ scp: "User.Read" })]]) {
    await refused(label, {}, requestB(), bearer, tenantB, verifiedB);
  }
  for (const name of ["exchange", "defender", "purview", "alerts"]) {
    await assert.rejects(collectors[name](load({ env: { ...HOSTED, ...COMPLIANCE_HOSTED, EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
      EXCHANGE_PROBE_OPERATOR_UPN: upn } }), request(), token(), tenant, undefined), error => error.status === 403 && /Connect the client tenant/.test(error.message));
  }
  await assert.rejects(collectors.exchange(load({ env: { ...HOSTED, M365_ALLOWED_TENANTS: tenant } }), requestB(), tokenB(), tenantB, verifiedB),
    { message: "Collection from the connected client tenant is not allowed on this server." });
});

test("a refused or mismatched session of one tenant is never used for the next tenant", async () => {
  const seen = [];
  let answer;
  const loaded = load({ env: { ...HOSTED, M365_ALLOWED_TENANTS: "*" }, exec: (file, args, options, callback) =>
    ({ stdin: { on() {}, end(input) { const job = JSON.parse(input); seen.push([job.tenant, job.operator]); callback(null, JSON.stringify(answer)); } } }) });
  // Microsoft refuses the connection of A. B connects anew and is read.
  answer = { ...exchangeResult, accepted: false, tenantMatch: false, stage: "connect", transport: "skipped", organization: "skipped",
    failure: { httpStatus: 403 } };
  assert.equal(plain(await collectors.exchange(loaded, request(), token(), tenant, verified)).transport, "permission_denied");
  answer = exchangeResult;
  const second = plain(await collectors.exchange(loaded, requestB(), tokenB(), tenantB, verifiedB));
  assert.deepEqual([second.tenant, second.operatorId, second.transport], [tenantB, operatorB, "ok"]);
  answer = defenderResult;
  const defended = plain(await collectors.defender(loaded, requestB(), tokenB(), tenantB, verifiedB));
  assert.deepEqual([defended.verifiedTenantId, defended.verifiedOperatorId], [tenantB, operatorB]);
  assert.deepEqual(seen, [[tenant, upn], [tenantB, verifiedB.upn], [tenantB, verifiedB.upn]]);
  // A worker that reports a session of another tenant gives no result.
  answer = { ...exchangeResult, tenantMatch: false, stage: "identity" };
  await assert.rejects(collectors.exchange(loaded, requestB(), tokenB(), tenantB, verifiedB), error => error.status === 502);
  answer = { ...defenderResult, sessionIdentity: "mismatch" };
  await assert.rejects(collectors.defender(loaded, requestB(), tokenB(), tenantB, verifiedB), error => error.status === 502);
});

test("local Windows keeps the tenant of its settings; a verified connection is held to the allowed tenants", async () => {
  const start = env => load({ platform: "win32", worker: exchangeResult, hosted: () => assert.fail("local uses no hosted worker"),
    env: { ...LOCAL, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn, ...env } });
  const page = (headers = {}) => request(headers, "localhost:3000", "http://localhost:3000");
  const pageB = () => page({ "x-exchange-selected-tenant": tenantB, "x-exchange-selected-operator": operatorB });
  for (const account of [undefined, verified]) {
    assert.equal(plain(await collectors.exchange(start(), page(), token(), tenant, account)).tenant, tenant);
  }
  const closed = start();
  await assert.rejects(collectors.exchange(closed, pageB(), tokenB(), tenantB, verifiedB), error => error.status === 403);
  await assert.rejects(collectors.exchange(closed, pageB(), tokenB(), tenantB, undefined), error => error.status === 403);
  assert.equal(closed.calls.length, 0);
  const opened = start({ M365_ALLOWED_TENANTS: tenantB });
  assert.equal(plain(await collectors.exchange(opened, pageB(), tokenB(), tenantB, verifiedB)).tenant, tenantB);
});

// The real queue, private folders and process start of hosted-worker.ts. Node.js stands in for PowerShell: it records what it
// was given and what it can see, leaves a file behind as a module would, and holds until it is released or killed.
const FAKE_POWERSHELL = String.raw`
const fs = require("node:fs"), path = require("node:path");
const [events, held] = process.argv.slice(1);
let input = "";
process.stdin.on("data", data => input += data).on("end", () => {
  const job = JSON.parse(input.slice(input.indexOf("\n") + 1)), home = process.env.HOME;
  const note = event => fs.appendFileSync(events, JSON.stringify({ event, pid: process.pid, tenant: job.tenant, operator: job.operator,
    token: job.token, home, cwd: process.cwd(), files, folders, env: Object.keys(process.env) }) + "\n");
  const files = fs.readdirSync("."), folders = fs.readdirSync(path.dirname(home)).filter(name => name.startsWith("m365-worker-"));
  note("start");
  fs.writeFileSync("tmpEXO_session", job.token);
  const finish = () => {
    if (fs.existsSync(held + job.tenant)) return setTimeout(finish, 20);
    note("end");
    const capturedAt = job.tenant;
    process.stdout.write(JSON.stringify(job.command === "Get-Label" ? { ...${JSON.stringify(purviewResult)}, records: [{ Name: job.tenant }] }
      : job.command
      ? { ...${JSON.stringify(defenderResult)}, records: [{ Name: job.tenant }] }
      : { ...${JSON.stringify(exchangeResult)}, reads: { "Get-TransportConfig": { capturedAt } } }));
  };
  finish();
});`;
function realWorkers() {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "hosted-worker-"));
  const hash = "ab".repeat(32);
  fs.writeFileSync(path.join(root, `m365-runtime-${hash}.tar.gz`), "");
  fs.mkdirSync(path.join(root, `m365-runtime-${hash.slice(0, 16)}`, "pwsh"), { recursive: true });
  const events = path.join(root, "events");
  const held = path.join(root, "held-");
  fs.writeFileSync(events, "");
  const lines = [];
  const worker = { exports: {}, console: { warn: line => lines.push(line) }, Buffer, require: name => name === "node:os"
    ? { tmpdir: () => root, freemem: () => 8 * 1024 ** 3 } : require(name), process: { cwd: () => root } };
  vm.runInNewContext(compiledWorker, worker);
  const programs = [];
  const loaded = load({ env: { ...HOSTED, ...COMPLIANCE_HOSTED, M365_ALLOWED_TENANTS: "*", SECRET_SETTING: "x" }, hosted: worker.exports.withHostedPowerShell,
    exec: (file, args, options, callback) => {
      programs.push(file);
      // Windows needs SystemRoot to start Node.js; everything else is the worker's own environment.
      return execFile(process.execPath, ["-e", FAKE_POWERSHELL, events, held],
        { ...options, env: { ...options.env, ...(process.env.SystemRoot && { SystemRoot: process.env.SystemRoot }) } }, callback);
    } });
  const seen = () => fs.readFileSync(events, "utf8").split("\n").filter(Boolean).map(line => JSON.parse(line));
  const until = async check => {
    for (let round = 0; !check(); round++) {
      assert.ok(round < 750, "the expected worker state was not reached");
      await new Promise(resolve => setTimeout(resolve, 20));
    }
  };
  return { loaded, seen, until, programs, root, lines,
    hold: id => fs.writeFileSync(held + id, ""), release: id => fs.rmSync(held + id, { force: true }),
    folders: () => fs.readdirSync(root).filter(name => name.startsWith("m365-worker-")),
    remove: () => fs.rmSync(root, { recursive: true, force: true, maxRetries: 5 }) };
}
const alive = pid => { try { process.kill(pid, 0); return true; } catch { return false; } };

test("two tenants at the same time: one worker after the other, each with its own job, token and new empty folder", async () => {
  const run = realWorkers();
  try {
    const bearers = { [tenant]: token(), [tenantB]: tokenB() };
    run.hold(tenant);
    const results = Promise.all([
      collectors.exchange(run.loaded, request(), bearers[tenant], tenant, verified),
      collectors.exchange(run.loaded, requestB(), bearers[tenantB], tenantB, verifiedB),
      collectors.defender(run.loaded, request(), bearers[tenant], tenant, verified),
      collectors.defender(run.loaded, requestB(), bearers[tenantB], tenantB, verifiedB),
      collectors.purview(run.loaded, request(), bearers[tenant], tenant, verified),
      collectors.purview(run.loaded, requestB(), bearers[tenantB], tenantB, verifiedB),
    ]);
    await run.until(() => run.seen().length === 1);
    await new Promise(resolve => setTimeout(resolve, 300));
    assert.equal(run.seen().length, 1); // B waits while the worker of A runs.
    run.release(tenant);
    const [a, b, defenderA, defenderB, purviewA, purviewB] = plain(await results);
    for (const [result, id, account] of [[a, tenant, operator], [b, tenantB, operatorB]]) {
      assert.deepEqual([result.tenant, result.operatorId, result.sources["Get-TransportConfig"].capturedAt], [id, account, id]);
    }
    for (const [result, id, account] of [[defenderA, tenant, operator], [defenderB, tenantB, operatorB],
      [purviewA, tenant, operator], [purviewB, tenantB, operatorB]]) {
      assert.deepEqual([result.verifiedTenantId, result.verifiedOperatorId, result.payload.results[0].records], [id, account, [{ Name: id }]]);
    }
    const seen = run.seen();
    const starts = seen.filter(({ event }) => event === "start");
    assert.equal(starts.length, 6);
    assert.deepEqual(new Set(starts.map(start => start.tenant)), new Set([tenant, tenantB]));
    seen.forEach((entry, index) => { // Strictly start, end, start, end; both of the same process.
      assert.equal(entry.event, index % 2 ? "end" : "start");
      if (index % 2) assert.equal(entry.pid, seen[index - 1].pid);
    });
    assert.equal(new Set(starts.map(start => start.home)).size, 6);
    for (const start of starts) {
      assert.deepEqual([start.operator, start.token], [start.tenant === tenant ? upn : verifiedB.upn, bearers[start.tenant]]);
      assert.equal(fs.existsSync(start.home), false);
      assert.deepEqual(start.files, ["Documents"]);
      assert.deepEqual(start.folders, [path.basename(start.home)]); // Nothing of an earlier worker is left.
      assert.deepEqual(start.env.filter(name => /SECRET|EXCHANGE|M365|AZURE|TENANT|TOKEN|NEXT/i.test(name)), []);
    }
    assert.deepEqual([new Set(run.programs).size, run.programs[0].startsWith(run.root)], [1, true]);
    assert.deepEqual(run.lines, ['[m365-runtime] {"outcome":"ready","archive":"abababababababab"}']); // once, not per worker
    assert.deepEqual(run.folders(), []);
  } finally { run.remove(); }
});

test("cancelling one tenant ends only its own worker or its place in the queue; the other tenant is collected", async () => {
  const run = realWorkers();
  try {
    // A is cancelled while its worker runs and B waits.
    run.hold(tenant);
    const cancelRunning = new AbortController();
    const running = collectors.exchange(run.loaded, request(), token(), tenant, verified, cancelRunning.signal);
    await run.until(() => run.seen().length === 1);
    const waiting = collectors.exchange(run.loaded, requestB(), tokenB(), tenantB, verifiedB, new AbortController().signal);
    cancelRunning.abort();
    await assert.rejects(running, error => error.status === 502);
    assert.equal(alive(run.seen()[0].pid), false);
    assert.equal(plain(await waiting).sources["Get-TransportConfig"].capturedAt, tenantB);
    // A is cancelled while it waits behind B: it never starts, and the next collection of B still runs.
    run.hold(tenantB);
    const first = collectors.exchange(run.loaded, requestB(), tokenB(), tenantB, verifiedB, new AbortController().signal);
    const cancelWaiting = new AbortController();
    const queued = assert.rejects(collectors.exchange(run.loaded, request(), token(), tenant, verified, cancelWaiting.signal), error => error.status === 502);
    const last = collectors.exchange(run.loaded, requestB(), tokenB(), tenantB, verifiedB, new AbortController().signal);
    await run.until(() => run.seen().filter(({ event }) => event === "start").length === 3);
    cancelWaiting.abort();
    run.release(tenantB);
    await Promise.all([first, queued, last]);
    assert.deepEqual(run.seen().map(({ event, tenant: id }) => [event, id === tenant ? "A" : "B"]),
      [["start", "A"], ["start", "B"], ["end", "B"], ["start", "B"], ["end", "B"], ["start", "B"], ["end", "B"]]);
    for (const { event, files, folders } of run.seen()) if (event === "start") assert.deepEqual([files, folders.length], [["Documents"], 1]);
    assert.deepEqual(run.folders(), []);
    // The same for a Purview worker: ended, and its token file gone.
    run.hold(tenant);
    const cancelPurview = new AbortController();
    const labels = assert.rejects(collectors.purview(run.loaded, request(), token(), tenant, verified, cancelPurview.signal), error => error.status === 502);
    await run.until(() => run.seen().length === 8);
    cancelPurview.abort();
    await labels;
    assert.deepEqual([alive(run.seen()[7].pid), run.folders()], [false, []]);
  } finally { run.remove(); }
});

test("the real worker scripts read nothing from a session of another tenant than the verified one",
  { skip: process.platform !== "win32" }, async () => {
    const loaded = load({ worker: exchangeResult });
    await exchange(loaded);
    await defender(load({ worker: defenderResult, exec: (file, args, options, callback) => {
      loaded.calls.push({ args });
      return { stdin: { on() {}, end() { callback(null, JSON.stringify(defenderResult)); } } };
    } }));
    const [mailFlow, dkim] = loaded.calls.map(call => {
      const script = Buffer.from(call.args.at(-1), "base64").toString("utf16le");
      const packed = script.startsWith("$bytes=") && /FromBase64String\('([^']+)'\)/.exec(script);
      return packed ? gunzipSync(Buffer.from(packed[1], "base64")).toString("utf8") : script;
    });
    // As in ExchangeOnlineManagement 3.11.1, the session reports the tenant of its token and the account it was given.
    const standIn = String.raw`
$global:ran = @(); $global:connections = @()
function global:Import-Module { param($Name, $RequiredVersion, $ErrorAction) }
function global:Get-ConnectionInformation { $global:connections }
function global:Connect-ExchangeOnline { param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting, $ErrorAction)
    $part = $AccessToken.Split('.')[1].Replace('-', '+').Replace('_', '/')
    $claims = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($part.PadRight([Math]::Ceiling($part.Length / 4) * 4, '='))) | ConvertFrom-Json
    $global:connections = @([pscustomobject]@{ State = 'Connected'; TokenStatus = 'Active'; TenantID = $claims.tid; IsEopSession = $false
        CertificateAuthentication = $false; UserPrincipalName = $UserPrincipalName })
    New-Module -Name tmpEXO_test -ScriptBlock {
        function Get-TransportConfig { $global:ran += 'transport'; [pscustomobject]@{} }
        function Get-OrganizationConfig { $global:ran += 'organization'; [pscustomobject]@{} }
        function Get-DkimSigningConfig { $global:ran += 'dkim'; [pscustomobject]@{ Name = 's'; Enabled = $true } }
        Export-ModuleMember -Function *
    } | Microsoft.PowerShell.Core\Import-Module -Global
}
function global:Disconnect-ExchangeOnline { param([switch]$Confirm, $ErrorAction) $global:connections = @() }
`;
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), "session-tenant-"));
    const run = (name, script, job) => new Promise((resolve, reject) => {
      const file = path.join(folder, name + ".ps1");
      fs.writeFileSync(file, "\uFEFF" + standIn + script + "\n[ordered]@{ ran = $global:ran } | ConvertTo-Json -Compress\n", "utf8");
      execFile("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], { timeout: 60_000 },
        (error, stdout) => error ? reject(error) : resolve(stdout.trim().split(/\r?\n/).map(line => JSON.parse(line)))).stdin.end(JSON.stringify(job));
    });
    try {
      const jobs = { a: { token: token(), tenant, operator: upn }, b: { token: tokenB(), tenant: tenantB, operator: verifiedB.upn },
        crossed: { token: token(), tenant: tenantB, operator: verifiedB.upn } };
      const results = Object.fromEntries(await Promise.all(Object.entries(jobs).map(async ([name, job]) => [name, await Promise.all([
        run(name + "-exchange", mailFlow, { ...job, categories: ["exchange:mail-flow"] }),
        run(name + "-defender", dkim, { ...job, categories: [], command: "Get-DkimSigningConfig", digestKey: "AAAA", collect: true }),
      ])])));
      for (const name of ["a", "b"]) {
        const [[mail, mailRan], [defended, defenderRan]] = results[name];
        assert.deepEqual([mail.tenantMatch, mail.stage, mail.disconnected, mailRan.ran], [true, "reads", true, ["transport", "organization"]], name);
        assert.deepEqual([defended.sessionIdentity, defended.cleanup, defenderRan.ran], ["verified", "confirmed", ["dkim"]], name);
      }
      const [[mail, mailRan], [defended, defenderRan]] = results.crossed;
      assert.deepEqual([mail.tenantMatch, mail.stage, mail.disconnected, mail.reads, mailRan.ran], [false, "identity", true, {}, []]);
      assert.deepEqual([defended.sessionIdentity, defended.execution, defended.cleanup, defenderRan.ran],
        ["mismatch", "not_attempted", "confirmed", []]);
    } finally { fs.rmSync(folder, { recursive: true, force: true }); }
  });
