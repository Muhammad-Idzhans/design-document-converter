import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";
import { execFile, spawnSync } from "node:child_process";
import { gunzipSync } from "node:zlib";
import { createRequire } from "node:module";

// Offline only. The server logic runs with fake workers. Nothing here contacts Microsoft.
const require = createRequire(import.meta.url);
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const upn = "operator@example.invalid";
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com", scp: "Exchange.Manage",
  tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;
const plain = value => JSON.parse(JSON.stringify(value));
const verified = { tenant, operator, upn };
const ENV = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", EXCHANGE_COLLECTION_ENABLED: "1",
  ALERT_POLICY_COLLECTION_ENABLED: "1", DEFENDER_COLLECTION_ENABLED: "1", PURVIEW_COLLECTION_ENABLED: "1",
  EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn,
  NEXT_PUBLIC_AZURE_CLIENT_ID: client, NEXTAUTH_SECRET: "x".repeat(32), SystemRoot: "C:\\Windows" };

// outputs: one entry per PowerShell launch (an object, a string of stdout, or a function of the job).
function load(overrides = {}, outputs = [], execOverride) {
  const env = { ...ENV, ...overrides };
  for (const key of Object.keys(env)) if (env[key] === undefined) delete env[key];
  const calls = [];
  const logs = [];
  const exec = { execFile: execOverride ?? ((file, args, options, callback) => {
    const call = { file, args, options };
    calls.push(call);
    const output = typeof outputs === "function" ? outputs(call, calls.length) : outputs[calls.length - 1];
    return { stdin: { on() {}, end(input) {
      call.job = JSON.parse(input.split("\n").pop()); // the Purview worker sends its script as a first line
      const value = typeof output === "function" ? output(call.job) : output;
      callback(null, typeof value === "string" ? value : JSON.stringify(value ?? null));
    } } };
  }) };
  const base = { Buffer, URL, Date, TextDecoder, AbortSignal, process: { env, platform: "win32" },
    console: { warn: line => logs.push(String(line)) } };
  const stubs = { "node:child_process": exec, "next-auth/jwt": { getToken: async () => ({ sub: "owner" }) },
    "../runtime": runtimeModule(base.process) };
  const mail = { ...base, exports: {}, require: name => stubs[name] ?? require(name) };
  vm.runInNewContext(compile("../app/api/m365/exchange/mail-flow.ts"), mail);
  return { mail: mail.exports, calls, logs };
}

const request = () => new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST",
  headers: { host: "localhost:3000", origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
    "x-exchange-selected-tenant": tenant, "x-exchange-selected-operator": operator } });

const exoOutput = (overrides = {}) => ({ accepted: true, tenantMatch: true, stage: "reads", disconnected: true, transport: "ok",
  organization: "ok", mailboxes: "skipped", groups: {}, failure: null, reads: {
    "Get-TransportConfig": { capturedAt: "x", properties: {} }, "Get-OrganizationConfig": { capturedAt: "x", properties: {} } }, ...overrides });
const alertOutput = (overrides = {}) => ({ connection: "accepted", sessionIdentity: "verified", imported: true, stage: "complete",
  execution: "captured", cleanup: "confirmed", count: 0, limitExceeded: false, capturedAt: "2026-12-09T07:11:32.0000000Z",
  records: [], excluded: { otherCategory: 0, disabled: 0, unclassified: 0 }, failure: null, ...overrides });
const refusedAlert = failure => alertOutput({ connection: "not_attempted", sessionIdentity: "unverified", stage: "connect",
  execution: "not_attempted", failure });

test("Stage C isolates a refused Security & Compliance session for Alert Policies; Stage B and unverified sessions still fail closed", async () => {
  const run = async (output, verifiedOperator) => {
    const loaded = load({}, [output]);
    return { loaded, collection: plain(await loaded.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], verifiedOperator)) };
  };
  const denied = await run(refusedAlert({ httpStatus: 403, category: "NotSpecified", exceptionType: "X" }), verified);
  assert.equal(denied.collection.alertPolicies, "permission_denied");
  assert.deepEqual(denied.collection.sources["Get-ProtectionAlert"].records, []);
  assert.equal(denied.collection.sources["Get-ProtectionAlert"].policiesRead, 0);
  assert.equal((await run(refusedAlert({ httpStatus: 0, category: "ConnectionError" }), verified)).collection.alertPolicies, "failed");
  assert.match(denied.loaded.logs.join("\n"), /\[exchange-worker\].*"service":"alert-policies"/);
  // Stage B keeps the refusal fail-closed.
  await assert.rejects(run(refusedAlert({ httpStatus: 403 }), undefined), error => error.status === 502);
  // Even in Stage C these are not refusals: unconfirmed cleanup, a mismatched identity, or a failure after the connect step.
  for (const output of [alertOutput({ cleanup: "unconfirmed" }), alertOutput({ sessionIdentity: "mismatch" }),
    { ...refusedAlert({ httpStatus: 403 }), cleanup: "unconfirmed" }, { ...refusedAlert({ httpStatus: 403 }), stage: "identity" },
    { ...refusedAlert({ httpStatus: 403 }), sessionIdentity: "mismatch" }]) {
    await assert.rejects(run(output, verified), error => error.status === 502, JSON.stringify(output).slice(0, 80));
  }
});

test("Stage C isolates a refused Exchange Online session to the selected Exchange categories", async () => {
  const refusal = failure => exoOutput({ accepted: false, tenantMatch: false, stage: "connect", transport: "skipped",
    organization: "skipped", failure });
  const categories = ["exchange:mail-flow", "exchange:mailboxes", "exchange:groups"];
  const loaded = load({}, [refusal({ httpStatus: 403 })]);
  const collection = plain(await loaded.mail.readExchangeConfiguration(request(), token(), tenant, categories, verified));
  assert.deepEqual([collection.transport, collection.organization, collection.mailboxes], ["permission_denied", "permission_denied", "permission_denied"]);
  assert.deepEqual(collection.groups, { "Get-DistributionGroup": "permission_denied", "Get-UnifiedGroup": "permission_denied",
    "Get-DynamicDistributionGroup": "permission_denied" });
  assert.deepEqual(Object.keys(collection.sources).sort(), ["Get-DistributionGroup", "Get-DynamicDistributionGroup",
    "Get-EXOMailbox", "Get-OrganizationConfig", "Get-TransportConfig", "Get-UnifiedGroup"]);
  assert.equal(collection.sources["Get-TransportConfig"].properties, null);
  assert.deepEqual(collection.sources["Get-EXOMailbox"].records, []);
  const generic = plain(await load({}, [refusal({ httpStatus: 0 })]).mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:mail-flow"], verified));
  assert.deepEqual([generic.transport, generic.organization, "mailboxes" in generic], ["failed", "failed", false]);
  for (const [output, operatorArg] of [[refusal({ httpStatus: 403 }), undefined], [{ ...refusal({ httpStatus: 403 }), disconnected: false }, verified],
    [exoOutput({ tenantMatch: false, stage: "identity" }), verified], [exoOutput({ disconnected: false }), verified]]) {
    await assert.rejects(load({}, [output]).mail.readExchangeConfiguration(request(), token(), tenant, categories, operatorArg),
      error => error.status === 502);
  }
});

test("Defender and Purview isolate a refused session per category and keep cleanup and identity failures closed", async () => {
  const defenderRefused = failure => ({ connection: "failed", sessionIdentity: "unverified", imported: false, cleanup: "confirmed",
    stage: "connect", failure, execution: "not_attempted", count: 0, limitExceeded: false, records: [] });
  for (const [failure, status] of [[{ httpStatus: 403 }, "permission_denied"], [{ httpStatus: 0, category: "ConnectionError" }, "retrieval_failed"]]) {
    const loaded = load({}, [defenderRefused(failure)]);
    const { payload } = plain(await loaded.mail.collectInitialDefenderConfiguration(request(), token(), tenant, ["defender:dkim"], verified));
    assert.deepEqual([payload.results[0].status, payload.results[0].records], [status, []]);
    assert.match(loaded.logs.join("\n"), /"service":"defender"/);
  }
  for (const output of [{ ...defenderRefused({ httpStatus: 403 }), cleanup: "unconfirmed" },
    { ...defenderRefused({}), sessionIdentity: "mismatch" }]) {
    await assert.rejects(load({}, [output]).mail.collectInitialDefenderConfiguration(request(), token(), tenant, ["defender:dkim"], verified),
      error => error.status === 502);
  }
  const purviewRefused = failure => ({ connection: "not_attempted", sessionIdentity: "unverified", imports: {}, cleanup: "confirmed",
    stage: "connect", execution: "not_attempted", count: 0, invalidRecords: 0, limitExceeded: false, records: [], failure });
  const labels = ["purview:sensitivity-labels", "purview:dlp-rules"];
  for (const [failure, status] of [[{ httpStatus: 403 }, "permission_denied"], [{ httpStatus: 0 }, "retrieval_failed"]]) {
    const loaded = load({}, () => purviewRefused(failure));
    const { payload } = plain(await loaded.mail.collectPurviewConfiguration(request(), token(), tenant, labels, verified));
    assert.deepEqual(payload.results.map(result => [result.categoryId, result.status, result.records, result.invalidRecords]),
      labels.map(category => [category, status, [], 0]));
    assert.equal(loaded.calls.length, 1); // after the first refusal the same connection is not launched again for the other categories
  }
  for (const [output, operatorArg] of [[purviewRefused({ httpStatus: 403 }), undefined],
    [{ ...purviewRefused({ httpStatus: 403 }), cleanup: "unconfirmed" }, verified], [{ ...purviewRefused({}), sessionIdentity: "mismatch" }, verified]]) {
    await assert.rejects(load({}, [output]).mail.collectPurviewConfiguration(request(), token(), tenant, ["purview:dlp-rules"], operatorArg),
      error => error.status === 502);
  }
});

test("stray console text before a worker's result no longer turns a verified result into a failure", async () => {
  const stdout = "Correlation id for this request : abc\r\n" + JSON.stringify(alertOutput());
  const loaded = load({}, [stdout]);
  assert.equal(plain(await loaded.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], verified)).alertPolicies, "ok");
  for (const bad of ["Correlation id for this request : abc", "{ not json", "[1, 2]", JSON.stringify(alertOutput()) + "\ntrailing text"]) {
    // Unreadable output is still never a result: "not collected" on a verified connection, a closed failure without one.
    const unread = plain(await load({}, [bad]).mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], verified));
    assert.deepEqual([unread.alertPolicies, unread.sources["Get-ProtectionAlert"].records], ["failed", []], bad.slice(0, 30));
    await assert.rejects(load({}, [bad]).mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"]),
      error => error.status === 502, bad.slice(0, 30));
  }
});

// The real preflight worker under Windows PowerShell, with the Exchange cmdlets stubbed.

// Real Windows PowerShell 5.1 run of the failure classifier that every worker embeds (no module, no network).
function safeFailureSource() {
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8").replace(/\r\n/g, "\n");
  const start = source.indexOf("function Get-SafeFailure($err) {");
  const end = source.indexOf("\n}\n", start) + 3;
  assert.ok(start > 0 && end > start);
  // Every worker embeds the same classifier, so testing one copy covers them all.
  assert.equal(source.split("function Get-SafeFailure($err) {").length, source.split(source.slice(start, end)).length);
  return source.slice(start, end);
}

test("the worker failure classifier reports a local file-system refusal by kind and origin only, never the path or message",
  { skip: process.platform !== "win32" }, () => {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "safe-failure-")), "classify.ps1");
    fs.writeFileSync(file, "\uFEFF" + safeFailureSource() + String.raw`
$ErrorActionPreference = 'Stop'
$out = [ordered]@{}
try { [IO.File]::WriteAllText($env:TEMP, 'x') } catch { $out.file = Get-SafeFailure $_ }
try { throw [System.UnauthorizedAccessException]::new('secret service message') } catch { $out.service = Get-SafeFailure $_ }
$out | ConvertTo-Json -Depth 6 -Compress
`, "utf8");
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000 });
    fs.rmSync(path.dirname(file), { recursive: true, force: true });
    const result = JSON.parse(run.stdout);
    assert.doesNotMatch(run.stdout, /secret service message|Access to the path|\\/); // no message and no path at all
    // A file-system refusal names its location (here the temp folder): only its kind is reported.
    assert.deepEqual([result.file.pathScope, result.file.httpStatus], ["temp", 0]);
    assert.ok(result.file.origin.length > 0 && result.file.origin.every(name => /^[A-Za-z_][A-Za-z0-9_.<>+]*$/.test(name)));
    // An UnauthorizedAccessException whose message names no path is not a file-system refusal.
    assert.deepEqual([result.service.exceptionType, result.service.pathScope], ["UnauthorizedAccessException", "unnamed"]);
  });

test("the worker failure classifier recognizes a location whose environment variable is a short or unnormalized path",
  { skip: process.platform !== "win32" }, t => {
    // A GitHub-hosted Windows runner sets TEMP to C:\\Users\\RUNNER~1\\AppData\\Local\\Temp and LOCALAPPDATA to the long form.
    const root = fs.mkdtempSync(path.join(os.tmpdir(), "safe-failure-"));
    const profile = path.join(root, "runneradmin");
    const local = path.join(profile, "AppData", "Local");
    const temp = path.join(local, "Temp");
    for (const folder of [temp, path.join(local, "Other"), path.join(root, "Outside")]) fs.mkdirSync(folder, { recursive: true });
    const file = path.join(root, "classify.ps1");
    fs.writeFileSync(file, "\uFEFF" + safeFailureSource() + String.raw`
$ErrorActionPreference = 'Stop'
function Get-Scope($target) { try { [IO.File]::WriteAllText($target, 'x') } catch { return (Get-SafeFailure $_).pathScope } }
$long = [IO.Path]::GetFullPath($env:TEMP)
$env:LOCALAPPDATA = [IO.Path]::GetFullPath($env:LOCALAPPDATA)
$short = (New-Object -ComObject Scripting.FileSystemObject).GetFolder($long).ShortPath
$out = [ordered]@{ hasShort = $short -ne $long }
foreach ($form in @(@('long', $long), @('short', $short), @('dots', "$long\..\Temp"))) {
    $env:TEMP = $form[1]
    $out[$form[0]] = @((Get-Scope $env:TEMP), (Get-Scope "$env:LOCALAPPDATA\Other"), (Get-Scope "$PSScriptRoot\Outside"))
}
$env:TEMP = 'C:\bad|path'
$out.invalid = Get-Scope $long
$out | ConvertTo-Json -Depth 6 -Compress
`, "utf8");
    // Only the variables that the check depends on are synthetic; "Outside" is in none of the known locations.
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000, env: { ...process.env, USERPROFILE: profile, LOCALAPPDATA: local, TEMP: temp, TMP: temp } });
    fs.rmSync(root, { recursive: true, force: true });
    const { hasShort, ...scopes } = JSON.parse(run.stdout);
    if (!hasShort) t.diagnostic("this volume has no 8.3 names; the unnormalized path covers the same comparison");
    const expected = ["temp", "localappdata", "other"];
    assert.deepEqual(scopes, { long: expected, short: expected, dots: expected, invalid: "localappdata" });
  });

const everyWorker = async (loaded, verifiedOperator = verified) => {
  const attempt = promise => promise.catch(() => null);
  await attempt(loaded.mail.readExchangeConfiguration(request(), token(), tenant,
    ["exchange:mail-flow", "exchange:mailboxes", "exchange:groups", "exchange:alert-policies"], verifiedOperator));
  await attempt(loaded.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], verifiedOperator));
  await attempt(loaded.mail.collectInitialDefenderConfiguration(request(), token(), tenant, ["defender:dkim"], verifiedOperator));
  await attempt(loaded.mail.collectPurviewConfiguration(request(), token(), tenant, ["purview:dlp-rules", "purview:sensitivity-labels"], verifiedOperator));
  await attempt(loaded.mail.discoverExchangeFamilyAccess(token(), { tenant, operator: upn }, new AbortController().signal));
};

test("every PowerShell worker is launched with a command line well under the Windows limit", async () => {
  const loaded = load({}, () => ({}));
  await everyWorker(loaded);
  assert.ok(loaded.calls.length >= 5, String(loaded.calls.length));
  for (const call of loaded.calls) {
    const commandLine = [call.file, ...call.args].map(part => `"${part}"`).join(" ");
    assert.ok(commandLine.length < 30_000, `${commandLine.length} characters`);
  }
});

test("a worker that cannot be started is logged with its name and Node error code, never hidden behind the generic 502", async () => {
  const launchError = () => { throw Object.assign(new Error("spawn ENAMETOOLONG C:\\secret\\path"), { code: "ENAMETOOLONG" }); };
  const loaded = load({}, launchError);
  await assert.rejects(loaded.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:mail-flow"], verified),
    error => error.status === 502 && /could not be started/.test(error.message));
  const log = loaded.logs.join("\n");
  assert.match(log, /\[exchange-worker\].*"service":"exchange-online".*"worker":\{"stage":"worker_launch","reason":"ENAMETOOLONG"\}/);
  assert.equal(/secret|spawn/.test(log), false);
});

const MODULE_FRAME = "Microsoft.Exchange.Management.ExoPowershellSnapin.NewEXOModule.ProcessRecord";
const moduleRefusal = (origin = [MODULE_FRAME, "System.Management.Automation.CommandProcessor.ProcessRecord"]) => ({
  category: "OperationStopped", exceptionType: "UnauthorizedAccessException", innerType: "none", webStatus: "none",
  httpStatus: 0, aadstsCodes: [], origin, pathScope: "unnamed" });

test("the module's own refusal of the service is Microsoft's HTTP 403; a local or other failure is never a denial", () => {
  const refusal = failure => plain(load().mail.connectionRefusal({ connection: "failed", sessionIdentity: "unverified",
    cleanup: "confirmed", stage: "connect", failure }));
  assert.equal(refusal(moduleRefusal()), "permission_denied");
  assert.equal(refusal({ httpStatus: 403 }), "permission_denied");
  assert.equal(refusal({ category: "PermissionDenied" }), "permission_denied");
  // The module's other UnauthorizedAccessException source (a 401 without a claims challenge) has another first frame.
  assert.equal(refusal(moduleRefusal(["Microsoft.Exchange.Management.ExoPowershellSnapin.NewEXOModule.CheckResponseHeadersAndGetNewTokenIfNeeded"])), "retrieval_failed");
  assert.equal(refusal(moduleRefusal([])), "retrieval_failed");
  assert.equal(refusal({ ...moduleRefusal(), exceptionType: "IOException" }), "retrieval_failed");
  assert.equal(refusal({ ...moduleRefusal(), httpStatus: 401 }), "retrieval_failed");
  assert.equal(refusal({ httpStatus: 0, category: "ConnectionError" }), "retrieval_failed");
  assert.equal(refusal(null), "retrieval_failed");
  // Only a refused connection with a confirmed end state is a refusal at all.
  const base = { connection: "failed", sessionIdentity: "unverified", cleanup: "confirmed", stage: "connect", failure: moduleRefusal() };
  for (const broken of [{ cleanup: "unconfirmed" }, { sessionIdentity: "mismatch" }, { stage: "identity" }, { connection: "accepted" }]) {
    assert.equal(load().mail.connectionRefusal({ ...base, ...broken }), null, JSON.stringify(broken));
  }
});

test("a connection Microsoft refused is reused only for the rest of that request, and only on a verified Stage C connection", async () => {
  const refusedOnce = () => refusedAlert(moduleRefusal());
  // Alert Policies is refused (the module's HTTP 403): Purview then launches nothing and carries the same status.
  const refusals = {};
  const alert = load({}, refusedOnce);
  const collection = plain(await alert.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], verified, undefined, refusals));
  assert.equal(collection.alertPolicies, "permission_denied");
  assert.deepEqual(plain(refusals), { compliance: "permission_denied" });
  assert.equal(alert.calls.length, 1);
  const purview = load({}, () => { throw new Error("no worker may start"); });
  const { payload } = plain(await purview.mail.collectPurviewConfiguration(request(), token(), tenant,
    ["purview:sensitivity-labels", "purview:dlp-rules"], verified, undefined, refusals));
  assert.deepEqual(payload.results.map(result => [result.categoryId, result.status, result.records.length]),
    [["purview:sensitivity-labels", "permission_denied", 0], ["purview:dlp-rules", "permission_denied", 0]]);
  assert.equal(purview.calls.length, 0);
  // The Exchange Online session is a different connection: Defender and Exchange Online are still attempted and read.
  const defender = load({}, () => ({ connection: "accepted", sessionIdentity: "verified", imported: true, cleanup: "confirmed",
    stage: "complete", execution: "succeeded", count: 0, limitExceeded: false, records: [] }));
  await defender.mail.collectInitialDefenderConfiguration(request(), token(), tenant, ["defender:dkim"], verified, undefined, refusals);
  assert.equal(defender.calls.length, 1);
  // An Exchange Online refusal is likewise reused for Defender, with the status it was refused with.
  const exchangeRefusals = {};
  const exo = load({}, () => exoOutput({ accepted: false, tenantMatch: false, stage: "connect", transport: "skipped", organization: "skipped",
    failure: { httpStatus: 0, category: "ConnectionError" } }));
  const online = plain(await exo.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:mail-flow"], verified, undefined, exchangeRefusals));
  assert.deepEqual([online.transport, plain(exchangeRefusals)], ["failed", { exchange: "retrieval_failed" }]);
  const skippedDefender = plain(await exo.mail.collectInitialDefenderConfiguration(request(), token(), tenant, ["defender:dkim"], verified, undefined, exchangeRefusals));
  assert.deepEqual(skippedDefender.payload.results.map(result => result.status), ["retrieval_failed"]);
  assert.equal(exo.calls.length, 1);
  // Stage B (no verified connection): nothing is isolated, reused or skipped, and the refusal stays a closed failure.
  const stageB = load({}, refusedOnce);
  await assert.rejects(stageB.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:alert-policies"], undefined, undefined, {}),
    error => error.status === 502);
  // Cleanup or identity failures are never a refusal, so nothing is remembered and the request fails closed.
  const broken = {};
  await assert.rejects(load({}, () => ({ ...refusedOnce(), cleanup: "unconfirmed" })).mail.readExchangeConfiguration(request(), token(), tenant,
    ["exchange:alert-policies"], verified, undefined, broken), error => error.status === 502);
  assert.deepEqual(plain(broken), {});
});


// ---- Inventory size: nothing in collection limits the result to one record (2026-12-18) ----
function inventorySource(name, next) {
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8").replace(/\r\n/g, "\n");
  const start = source.indexOf(`function ${name}`);
  const end = source.indexOf(next, start);
  assert.ok(start > 0 && end > start, name);
  return source.slice(start, end);
}

test("the real Exchange Online mailbox and group readers pass the 2,001 result size and keep every record Microsoft returns",
  { skip: process.platform !== "win32" }, () => {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "inventory-")), "inventory.ps1");
    fs.writeFileSync(file, "\uFEFF" + String.raw`
$ErrorActionPreference = 'Stop'
$result = [ordered]@{ reads = [ordered]@{} }
$global:seen = @{}
$null = New-Module -Name FakeExchange -ScriptBlock {
    function Get-EXOMailbox { param($Properties, $ResultSize, $ErrorAction)
        $global:seen['mailbox'] = [string]$ResultSize
        1..$global:mailboxCount | ForEach-Object { [pscustomobject]@{ ExternalDirectoryObjectId = [guid]::NewGuid().ToString(); DisplayName = "Mailbox $_"
            PrimarySmtpAddress = "m$_@example.invalid"; RecipientTypeDetails = 'UserMailbox'; ArchiveStatus = 'None'; WhenChangedUTC = [datetime]'2026-01-01' } } }
    function Get-DistributionGroup { param($ResultSize, $ErrorAction)
        $global:seen['group'] = [string]$ResultSize
        1..$global:groupCount | ForEach-Object { [pscustomobject]@{ ExternalDirectoryObjectId = [guid]::NewGuid().ToString(); Guid = [guid]::NewGuid()
            DisplayName = "Group $_"; Alias = "g$_"; PrimarySmtpAddress = "g$_@example.invalid"; IsDirSynced = $false; RecipientTypeDetails = 'MailUniversalSecurityGroup' } } }
    function Get-UnifiedGroup { param($ResultSize, $ErrorAction) }
    function Get-DynamicDistributionGroup { param($ResultSize, $ErrorAction) }
    Export-ModuleMember -Function *
} | Import-Module
` + inventorySource("Read-Mailboxes", "$attempted = $false") + String.raw`
$out = [ordered]@{}
foreach ($size in 1, 150) {
    $global:mailboxCount = $size; $global:groupCount = $size
    $mailboxState = Read-Mailboxes
    $groupState = Read-Groups 'Get-DistributionGroup'
    $out["n$size"] = [ordered]@{ mailboxState = $mailboxState; mailboxes = @($result.reads['Get-EXOMailbox'].records).Count;
        groupState = $groupState; groups = @($result.reads['Get-DistributionGroup'].records).Count; asked = $global:seen }
}
$out | ConvertTo-Json -Depth 6 -Compress
`, "utf8");
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000 });
    fs.rmSync(path.dirname(file), { recursive: true, force: true });
    const result = JSON.parse(run.stdout);
    for (const size of [1, 150]) {
      assert.deepEqual([result[`n${size}`].mailboxState, result[`n${size}`].mailboxes, result[`n${size}`].groupState, result[`n${size}`].groups],
        ["ok", size, "ok", size]);
      assert.deepEqual(result[`n${size}`].asked, { mailbox: "2001", group: "2001" });
    }
  });

test("the Defender worker tells preset, built-in and custom policies apart by documented properties and copies only expected values",
  { skip: process.platform !== "win32" }, () => {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "defender-class-")), "class.ps1");
    fs.writeFileSync(file, "\uFEFF" + "$ErrorActionPreference = 'Stop'\n"
      + inventorySource("Add-DefenderClass", "$result = [ordered]@{") + String.raw`
function Get-Row($name, $item, $row) { $command = $name; Add-DefenderClass ([pscustomobject]$item) $row; return ,$row }
$out = [ordered]@{
    standard = Get-Row 'Get-HostedContentFilterPolicy' @{ RecommendedPolicyType = 'Standard'; IsBuiltInProtection = $false } ([ordered]@{ IsDefault = $false })
    custom = Get-Row 'Get-AntiPhishPolicy' @{ RecommendedPolicyType = 'Custom' } ([ordered]@{ IsDefault = $false })
    builtIn = Get-Row 'Get-SafeLinksPolicy' @{ RecommendedPolicyType = 'Custom'; IsBuiltInProtection = $true } ([ordered]@{ Name = 'x' })
    default = Get-Row 'Get-MalwareFilterPolicy' @{ RecommendedPolicyType = 'Custom'; IsBuiltInProtection = $true } ([ordered]@{ IsDefault = $true })
    unknown = Get-Row 'Get-SafeAttachmentPolicy' @{ RecommendedPolicyType = @(1, 2); IsBuiltInProtection = 'yes' } ([ordered]@{ IsDefault = $false })
    absent = Get-Row 'Get-SafeAttachmentPolicy' @{ Name = 'x' } ([ordered]@{ IsDefault = $false })
    unread = Get-Row 'Get-AntiPhishPolicy' @{ RecommendedPolicyType = 'Custom' } ([ordered]@{ Name = 'x' })
    rule = Get-Row 'Get-HostedContentFilterRule' @{ State = 'Disabled' } ([ordered]@{ Name = 'x' })
    oddRule = Get-Row 'Get-HostedContentFilterRule' @{ State = @{ a = 1 } } ([ordered]@{ Name = 'x' })
}
$out | ConvertTo-Json -Depth 4 -Compress
`, "utf8");
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000 });
    fs.rmSync(path.dirname(file), { recursive: true, force: true });
    assert.deepEqual(JSON.parse(run.stdout), {
      standard: { IsDefault: false, Kind: "preset", RecommendedPolicyType: "Standard" },
      custom: { IsDefault: false, Kind: "custom" }, builtIn: { Name: "x", Kind: "built_in" }, default: { IsDefault: true },
      unknown: { IsDefault: false }, absent: { IsDefault: false }, unread: { Name: "x" },
      rule: { Name: "x", State: "Disabled" }, oddRule: { Name: "x" } });
  });

test("the Exchange read coverage log reports the state and record count of each read and nothing else", async () => {
  const loaded = load({}, [exoOutput({ mailboxes: "ok", groups: { "Get-DistributionGroup": "ok", "Get-UnifiedGroup": "empty", "Get-DynamicDistributionGroup": "empty" },
    reads: { "Get-EXOMailbox": { capturedAt: "x", records: [{ DisplayName: "Private Person", PrimarySmtpAddress: "private@example.invalid" }] },
      "Get-DistributionGroup": { capturedAt: "x", records: [{ DisplayName: "Private Group" }] },
      "Get-UnifiedGroup": { capturedAt: "x", records: [] }, "Get-DynamicDistributionGroup": { capturedAt: "x", records: [] } } })]);
  await loaded.mail.readExchangeConfiguration(request(), token(), tenant, ["exchange:mailboxes", "exchange:groups"], verified);
  const line = loaded.logs.find(item => item.startsWith("[exchange-collect]"));
  assert.deepEqual(plain(JSON.parse(line.slice("[exchange-collect] ".length))), {
    "Get-EXOMailbox": { state: "ok", count: 1 }, "Get-DistributionGroup": { state: "ok", count: 1 },
    "Get-UnifiedGroup": { state: "empty", count: 0 }, "Get-DynamicDistributionGroup": { state: "empty", count: 0 } });
  assert.doesNotMatch(loaded.logs.join("\n"), /Private|example\.invalid/);
});

// ---- Defender: the module's "no usable command definitions" failure is identified by its fixed class only ----
test("the worker failure classifier tells the module's own 'module not formed' throw apart by a fixed class, never message text",
  { skip: process.platform !== "win32" }, () => {
    const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "safe-failure-")), "classify.ps1");
    fs.writeFileSync(file, "\uFEFF" + safeFailureSource() + String.raw`
$ErrorActionPreference = 'Stop'
$out = [ordered]@{}
try { throw 'Module could not be correctly formed. Please run Connect-ExchangeOnline again.' } catch { $out.formed = Get-SafeFailure $_ }
try { throw 'Another failure with secret@example.invalid' } catch { $out.other = Get-SafeFailure $_ }
$out | ConvertTo-Json -Depth 6 -Compress
`, "utf8");
    const run = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { encoding: "utf8", timeout: 120000 });
    fs.rmSync(path.dirname(file), { recursive: true, force: true });
    const result = JSON.parse(run.stdout);
    assert.deepEqual([result.formed.exceptionType, result.formed.messageClass], ["RuntimeException", "module_not_formed"]);
    assert.deepEqual([result.other.exceptionType, result.other.messageClass], ["RuntimeException", "none"]);
    assert.doesNotMatch(run.stdout, /secret@example|Another failure/);
    const loaded = load();
    const facts = raw => plain(loaded.mail.workerFacts(raw)).failure;
    assert.equal(facts({ failure: { ...result.formed } }).messageClass, "module_not_formed");
    assert.equal(facts({ failure: { ...result.other } }).messageClass, null);
    assert.equal(facts({ failure: { exceptionType: "RuntimeException", messageClass: "Module could not be correctly formed." } }).messageClass, null);
    // Neither is a denial: a refused connection needs Microsoft's HTTP 403, PermissionDenied or the verified module refusal.
    for (const failure of [result.formed, result.other]) {
      assert.equal(loaded.mail.connectionRefusal({ connection: "failed", sessionIdentity: "unverified", cleanup: "confirmed", stage: "connect", failure }), "retrieval_failed");
    }
  });

// ---- Denials the selector may remember: only Microsoft's explicit refusal of every read behind a category ----
test("an Exchange-family category is remembered as denied only when every read behind it was refused by Microsoft", () => {
  const { mail } = load();
  const denied = (service, reads, selected) => plain(mail.deniedExchangeFamilyCategories(service, reads, selected));
  const exchange = { transport: "permission_denied", organization: "permission_denied", mailboxes: "ok",
    groups: { "Get-DistributionGroup": "ok", "Get-UnifiedGroup": "permission_denied", "Get-DynamicDistributionGroup": "permission_denied" },
    alertPolicies: "permission_denied" };
  const selected = ["exchange:mail-flow", "exchange:mailboxes", "exchange:groups", "exchange:alert-policies"];
  assert.deepEqual(denied("exchange", exchange, selected), { checked: selected, denied: ["exchange:mail-flow", "exchange:alert-policies"] });
  // One group command readable, one mail-flow read merely failing, a failed or unavailable read: none is a denial.
  assert.deepEqual(denied("exchange", { ...exchange, organization: "failed", alertPolicies: "failed", mailboxes: "unavailable",
    groups: Object.fromEntries(["Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup"].map(name => [name, "permission_denied"])) }, selected).denied,
  ["exchange:groups"]);
  assert.deepEqual(denied("exchange", { mailboxes: "permission_denied" }, ["exchange:mailboxes"]).denied, ["exchange:mailboxes"]);
  const defender = { payload: { results: [
    { categoryId: "defender:dkim", command: "A", status: "permission_denied" },
    { categoryId: "defender:anti-spam", command: "B", status: "permission_denied" },
    { categoryId: "defender:anti-spam", command: "C", status: "captured" },
    { categoryId: "defender:anti-phishing", command: "D", status: "retrieval_failed" }] } };
  assert.deepEqual(denied("defender", defender, []), { checked: ["defender:dkim", "defender:anti-spam", "defender:anti-phishing"], denied: ["defender:dkim"] });
  assert.deepEqual(denied("purview", { payload: { results: [{ categoryId: "purview:dlp-policies", status: "permission_denied" },
    { categoryId: "purview:sensitivity-labels", status: "unavailable" }] } }, []).denied, ["purview:dlp-policies"]);
  for (const reads of [null, {}, { payload: null }, { payload: { results: "x" } }]) assert.deepEqual(denied("purview", reads, []), { checked: [], denied: [] });
});

// ---- Access discovery for the selector: command lists only, two isolated sessions in one worker ----
const PHASE3H = { DEFENDER_PHASE3H_COLLECTION: "1" };
const identity = { tenant, operator: upn };
const session = (commands, overrides = {}) => ({ connection: "accepted", sessionIdentity: "verified", cleanup: "confirmed",
  stage: "complete", complete: true, commands, failure: null, ...overrides });
const failedSession = failure => session([], { connection: "failed", sessionIdentity: "unverified", stage: "connect", complete: false, failure });
const MODULE_403 = { category: "NotSpecified", exceptionType: "UnauthorizedAccessException", httpStatus: 0, aadstsCodes: [],
  pathScope: "unnamed", origin: ["Microsoft.Exchange.Management.ExoPowershellSnapin.NewEXOModule.ProcessRecord"] };
const NOT_FORMED = { category: "OperationStopped", exceptionType: "RuntimeException", httpStatus: 0, aadstsCodes: [],
  pathScope: "none", origin: [], messageClass: "module_not_formed" };
const GROUP_READS = ["Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup"];
const discover = async (output, env = PHASE3H, exec) => {
  const loaded = load(env, [output], exec);
  const statuses = plain(await loaded.mail.discoverExchangeFamilyAccess(token(), identity, new AbortController().signal));
  return { ...loaded, statuses, plan: plain(loaded.mail.exchangeFamilyDiscoveryPlan()) };
};
const everything = plan => ({ module: true, exchange: session(plan.exchange), compliance: session(plan.compliance) });
const planOf = env => plain(load(env).mail.exchangeFamilyDiscoveryPlan());

test("access discovery greys only what the operator's verified command list reliably shows as not granted", async () => {
  const plan = planOf(PHASE3H);
  assert.deepEqual(plan.always, ["exchange:mailboxes", "exchange:groups"]);
  // The inspected names are the collectors' own; the always-present Get-EXO commands are never evidence.
  assert.ok(![...plan.exchange, ...plan.compliance].some(name => /^Get-EXO/.test(name) || !/^Get-[A-Za-z]+$/.test(name)));
  assert.deepEqual((await discover(everything(plan))).statuses, {});
  // Partial access: one granted command of a category keeps it selectable; a category with none is denied.
  const partial = await discover({ ...everything(plan), exchange: session([...GROUP_READS, "Get-TransportConfig", "Get-AntiPhishPolicy"]) });
  assert.deepEqual(partial.statuses, Object.fromEntries(["defender:anti-spam", "defender:dkim", "defender:connection-filter",
    "defender:outbound-anti-spam", "defender:anti-malware"].map(category => [category, "denied"])));
  // Licensing ambiguity: Safe Links, Safe Attachments, Tenant Allow/Block List and single compliance commands stay selectable.
  const none = await discover({ ...everything(plan), exchange: session(GROUP_READS), compliance: session(["Get-Label"]) });
  assert.deepEqual(Object.keys(none.statuses).sort(), ["defender:anti-malware", "defender:anti-phishing", "defender:anti-spam",
    "defender:connection-filter", "defender:dkim", "defender:outbound-anti-spam", "exchange:mail-flow"]);
  // Microsoft's own refusal of the whole Security & Compliance session is reliable for everything read through it.
  const refused = await discover({ ...everything(plan), compliance: failedSession(MODULE_403) });
  assert.deepEqual(Object.keys(refused.statuses).sort(), Object.keys(plan.sources).filter(key => plan.sources[key].session === "compliance").sort());
  assert.ok(refused.statuses["exchange:alert-policies"] === "denied" && Object.values(refused.statuses).every(value => value === "denied"));
  // All Mailboxes and Groups stay selectable even when the Exchange Online session itself is refused.
  const exchangeRefused = (await discover({ ...everything(plan), exchange: failedSession(MODULE_403) })).statuses;
  assert.equal(exchangeRefused["exchange:mail-flow"], "denied");
  assert.ok(!("exchange:mailboxes" in exchangeRefused) && !("exchange:groups" in exchangeRefused));
});

test("access discovery leaves ambiguous outcomes unknown: unusable module, no command at all, local or generic failure", async () => {
  const plan = planOf(PHASE3H);
  for (const exchange of [failedSession(NOT_FORMED), failedSession({ ...NOT_FORMED, messageClass: "other" }), failedSession(null), session([]),
    session(["Get-Unrelated"]), session([], { complete: false }), failedSession({ ...MODULE_403, origin: ["System.IO.File.WriteAllText"] }),
    failedSession({ ...MODULE_403, category: "PermissionDenied", origin: ["System.IO.File.WriteAllText"], pathScope: "temp" })]) {
    assert.deepEqual((await discover({ ...everything(plan), exchange })).statuses, {}, JSON.stringify(exchange));
  }
  assert.deepEqual((await discover({ module: false, exchange: null, compliance: null })).statuses, {}); // nothing connected
});

test("access discovery fails closed on identity, token, cleanup and integrity failures, never as ordinary unknown access", async () => {
  const plan = planOf(PHASE3H);
  const closed = Object.fromEntries([...Object.keys(plan.sources), ...plan.always].map(category => [category, "unverified"]));
  const good = everything(plan);
  for (const [name, output] of Object.entries({
    mismatch: { ...good, exchange: session([], { sessionIdentity: "mismatch", stage: "identity", complete: false }), compliance: null },
    secondMismatch: { ...good, compliance: session([], { sessionIdentity: "mismatch", stage: "identity", complete: false }) },
    cleanup: { ...good, exchange: session(plan.exchange, { cleanup: "unconfirmed" }), compliance: null },
    secondCleanup: { ...good, compliance: session(plan.compliance, { cleanup: "unconfirmed" }) },
    refusedWithoutCleanup: { ...good, compliance: { ...failedSession(MODULE_403), cleanup: "unconfirmed" } },
    invalidToken: { ...good, exchange: failedSession({ ...NOT_FORMED, httpStatus: 401 }) },
    entraError: { ...good, exchange: failedSession({ ...NOT_FORMED, aadstsCodes: ["AADSTS50013"] }) },
    skippedSession: { ...good, compliance: null }, leftover: { ...good, exchange: session([], { connection: "not_attempted",
      sessionIdentity: "unverified", stage: "runtime", complete: false }) },
    unreadable: "not json", empty: "", shape: { module: "yes" },
  })) assert.deepEqual((await discover(output)).statuses, closed, name);
});

test("access discovery: a timeout is unknown only when the worker has ended; cancellation and unconfirmed exits fail closed", async () => {
  // Real Node process handling with a stand-in program, so the exit evidence is what Node reports after a timeout.
  const slow = (timeout, seen) => (file, args, options, callback) => {
    seen.push(options.timeout);
    return execFile(process.execPath, ["-e", "setInterval(() => {}, 1000)"], { timeout, signal: options.signal }, callback);
  };
  const seen = [];
  const killed = await discover(null, PHASE3H, slow(300, seen));
  assert.deepEqual([killed.statuses, seen], [{}, [60_000]]);
  assert.match(killed.logs.join("\n"), /"worker":\{"stage":"worker_execution","reason":"timeout_or_terminated","exited":true\}/);
  const stuck = await discover(null, PHASE3H, (file, args, options, callback) => {
    setImmediate(() => callback(Object.assign(new Error("x"), { killed: true })));
    return { exitCode: null, signalCode: null, stdin: { on() {}, end() {} } };
  });
  assert.ok(Object.values(stuck.statuses).length > 5 && Object.values(stuck.statuses).every(value => value === "unverified"));
  // Disconnecting ends the worker with the connection.
  const loaded = load(PHASE3H, [], slow(30_000, []));
  const connection = new AbortController();
  setTimeout(() => connection.abort(), 200);
  const aborted = plain(await loaded.mail.discoverExchangeFamilyAccess(token(), identity, connection.signal));
  assert.ok(Object.values(aborted).every(value => value === "unverified"));
});

test("access discovery inspects only enabled services, keeps the token out of the command line and logs no identity", async () => {
  const quiet = await discover(null, { EXCHANGE_COLLECTION_ENABLED: undefined, DEFENDER_COLLECTION_ENABLED: undefined, PURVIEW_COLLECTION_ENABLED: undefined });
  assert.deepEqual([quiet.statuses, quiet.calls.length], [{}, 0]);
  const purview = planOf({ EXCHANGE_COLLECTION_ENABLED: undefined, DEFENDER_COLLECTION_ENABLED: undefined });
  assert.deepEqual([purview.exchange, purview.always], [[], []]);
  assert.ok(!("defender:safe-links" in planOf({}).sources) && "defender:safe-links" in planOf(PHASE3H).sources);
  const run = await discover(everything(planOf(PHASE3H)));
  assert.equal(run.calls.length, 1);
  assert.equal(run.calls[0].job.tenant, tenant);
  const line = [run.calls[0].file, ...run.calls[0].args].join(" ");
  assert.ok(line.length < 30_000, String(line.length));
  assert.equal(launched(run.calls[0]).includes(run.calls[0].job.token), false);
  const log = run.logs.join("\n");
  assert.match(log, /\[exchange-access\]/);
  for (const secret of [run.calls[0].job.token, tenant, operator, upn]) assert.equal(log.includes(secret), false);
});

test("access discovery accepts only the verified connection's own Exchange token, tenant, account and origin", () => {
  const { mail } = load(PHASE3H);
  assert.deepEqual(plain(mail.approvedDiscoveryIdentity(request(), token(), tenant, verified)), { tenant, operator: upn });
  const foreign = new Request(request(), { headers: { ...Object.fromEntries(request().headers), origin: "https://example.invalid" } });
  for (const [req, bearer, connection] of [[request(), token({ oid: other }), tenant], [request(), token({ tid: other }), tenant],
    [request(), token({ exp: 1 }), tenant], [request(), "", tenant], [request(), token(), other], [foreign, token(), tenant]]) {
    assert.throws(() => mail.approvedDiscoveryIdentity(req, bearer, connection, verified), error => [400, 401, 403].includes(error.status));
  }
});

function launched(call) {
  const source = Buffer.from(call.args.at(-1), "base64").toString("utf16le");
  const packed = /FromBase64String\('([^']+)'\)/.exec(source);
  return packed && source.startsWith("$bytes=") ? gunzipSync(Buffer.from(packed[1], "base64")).toString("utf8") : source;
}

// The real worker script under Windows PowerShell 5.1 with a stand-in module that builds and removes tmpEXO_* modules
// the way ExchangeOnlineManagement does. Every configuration command would record that it ran.
const STAND_IN = String.raw`
$global:log = @(); $global:ran = @(); $global:connections = @(); $global:count = 0
function global:Import-Module { param($Name, $RequiredVersion, $ErrorAction) $global:log += "import:$Name@$RequiredVersion" }
function global:Get-ConnectionInformation { $global:connections }
function global:Open-Fake($service, $token, $upn, $wanted) {
    $global:log += "connect:$($service):$($wanted.Count):$($token -eq 'fake-token'):$upn"
    $plan = $global:scenario.$service
    if ($plan.error -eq 'refused') { throw [System.UnauthorizedAccessException]::new('secret service text') }
    if ($plan.error -eq 'not_formed') { throw 'Module could not be correctly formed. Please run Connect-ExchangeOnline again.' }
    $global:count++
    $id = if ($plan.sameId) { 'id-1' } else { "id-$($global:count)" }
    $tid = if ($plan.tenant) { $plan.tenant } else { '${tenant}' }
    $global:connections += [pscustomobject]@{ ConnectionId = $id; State = 'Connected'; TokenStatus = 'Active'; TenantID = $tid
        IsEopSession = ($service -eq 'compliance'); CertificateAuthentication = $false }
    $body = ($plan.commands | ForEach-Object { "function $_ { ` + "`$global:ran += '$_'" + String.raw` }" }) -join "` + "`n" + String.raw`"
    New-Module -Name "tmpEXO_$($global:count)" -ScriptBlock ([ScriptBlock]::Create($body + "` + "`n" + String.raw`Export-ModuleMember -Function *")) |
        Microsoft.PowerShell.Core\Import-Module -Global
}
function global:Connect-ExchangeOnline { param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting, $ErrorAction)
    Open-Fake 'exchange' $AccessToken $UserPrincipalName $CommandName }
function global:Connect-IPPSSession { param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting, $ErrorAction)
    Open-Fake 'compliance' $AccessToken $UserPrincipalName $CommandName }
function global:Disconnect-ExchangeOnline { param([switch]$Confirm, $ErrorAction)
    $global:log += 'disconnect'
    if ($global:scenario.leave -ne 'connection') { $global:connections = @() }
    if ($global:scenario.leave -ne 'module') { Get-Module -Name 'tmpEXO_*' | Remove-Module -Force }
}
`;

test("the real discovery worker isolates its two sessions, runs no configuration command and confirms cleanup",
  { skip: process.platform !== "win32" }, async () => {
    const loaded = load(PHASE3H, [{}]);
    await loaded.mail.discoverExchangeFamilyAccess(token(), identity, new AbortController().signal);
    const plan = loaded.mail.exchangeFamilyDiscoveryPlan();
    const source = launched(loaded.calls[0]);
    const folder = fs.mkdtempSync(path.join(os.tmpdir(), "discovery-"));
    const run = (name, scenario) => new Promise(resolve => {
      const file = path.join(folder, `${name}.ps1`);
      fs.writeFileSync(file, "\uFEFF" + STAND_IN + `$global:scenario = '${JSON.stringify(scenario)}' | ConvertFrom-Json\n`
        + (scenario.before ?? "") + source + "\n[ordered]@{ log = $global:log; ran = $global:ran } | ConvertTo-Json -Compress\n", "utf8");
      const child = execFile("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
        { timeout: 60_000 }, (error, stdout, stderr) => {
          assert.equal(error, null, `${name}: ${stderr}`);
          assert.equal(/secret service text|fake-token/.test(stdout), false);
          const [result, trace] = stdout.trim().split(/\r?\n/).map(line => JSON.parse(line));
          assert.deepEqual(trace.ran, [], name);
          resolve({ result, log: trace.log, statuses: plain(loaded.mail.classifyExchangeFamilyAccess(result, plan)) });
        });
      child.stdin.end(JSON.stringify({ token: "fake-token", tenant, operator: upn }));
    });
    const exchange = { commands: ["Get-UnifiedGroup", "Get-TransportConfig", "Get-SafeLinksPolicy"] };
    const compliance = { commands: ["Get-Label"] };
    const closed = plain(loaded.mail.unverifiedExchangeFamilyAccess());
    try {
      const [normal, module, connection, sameId, wrongTenant, refused, notFormed, preloaded] = await Promise.all([
        run("normal", { exchange, compliance }),
        run("module", { exchange, compliance, leave: "module" }),
        run("connection", { exchange, compliance, leave: "connection" }),
        run("sameId", { exchange, compliance: { ...compliance, sameId: true } }),
        run("wrongTenant", { exchange: { ...exchange, tenant: other }, compliance }),
        run("refused", { exchange, compliance: { error: "refused" } }),
        run("notFormed", { exchange: { error: "not_formed" }, compliance }),
        run("preloaded", { exchange, compliance, before: "function global:Get-Label { }\nNew-Module -Name Old -ScriptBlock { function Get-DkimSigningConfig { } } | Microsoft.PowerShell.Core\\Import-Module -Global\n" }),
      ]);
      // Each session shows only its own commands, and the second starts only after the first is disconnected.
      assert.deepEqual([normal.result.exchange.commands.sort(), normal.result.compliance.commands], [[...exchange.commands].sort(), ["Get-Label"]]);
      assert.deepEqual([normal.result.exchange.cleanup, normal.result.compliance.cleanup], ["confirmed", "confirmed"]);
      assert.deepEqual(normal.log, ["import:ExchangeOnlineManagement@3.11.1", `connect:exchange:${plan.exchange.length}:True:${upn}`, "disconnect",
        `connect:compliance:${plan.compliance.length}:True:${upn}`, "disconnect"]);
      assert.equal(normal.statuses["defender:dkim"], "denied");
      assert.ok(!("exchange:mail-flow" in normal.statuses) && !("defender:safe-attachments" in normal.statuses) && !("purview:dlp-policies" in normal.statuses));
      // A leftover module or connection, another tenant or a preloaded command stops before the second session.
      for (const [name, stopped] of Object.entries({ module, connection, wrongTenant, preloaded })) {
        assert.equal(stopped.result.compliance, null, name);
        assert.ok(!stopped.log.some(line => line.startsWith("connect:compliance")), name);
        assert.deepEqual(stopped.statuses, closed, name);
      }
      assert.ok(!preloaded.log.some(line => line.startsWith("connect:")));
      // A second session that still carries the first one's identity is a mismatch.
      assert.equal(sameId.result.compliance.sessionIdentity, "mismatch");
      assert.deepEqual(sameId.statuses, closed);
      assert.deepEqual([refused.result.compliance.connection, refused.result.compliance.cleanup, refused.result.compliance.commands], ["failed", "confirmed", []]);
      assert.equal(notFormed.result.exchange.failure.messageClass, "module_not_formed");
      assert.deepEqual([notFormed.result.compliance.commands, notFormed.statuses], [["Get-Label"], {}]);
    } finally { fs.rmSync(folder, { recursive: true, force: true }); }
  });
