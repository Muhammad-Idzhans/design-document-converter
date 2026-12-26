import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";
import { spawnSync } from "node:child_process";
import { createRequire } from "node:module";

// Offline only. The server gates run with a recording execFile stub; the real worker script runs under Windows
// PowerShell with stub cmdlets. Nothing here contacts Microsoft.
const require = createRequire(import.meta.url);
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com",
  scp: "Exchange.Manage", tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;

function load(overrides = {}, workerOutput = "null") {
  const calls = [];
  const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", EXCHANGE_COLLECTION_ENABLED: "1",
    ALERT_POLICY_DIAGNOSTIC: "1", EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
    EXCHANGE_PROBE_OPERATOR_UPN: "operator@example.invalid", NEXT_PUBLIC_AZURE_CLIENT_ID: client, SystemRoot: "C:\\Windows",
    ...overrides };
  for (const key of Object.keys(env)) if (env[key] === undefined) delete env[key];
  const context = { exports: {}, Buffer, URL, Date, TextDecoder, process: { env, platform: "win32" }, require: name => {
    if (name === "../runtime") return runtimeModule(context.process);
    if (name === "node:child_process") return { execFile: (file, args, options, callback) => {
      const call = { file, args, options };
      calls.push(call);
      return { stdin: { on() {}, end(input) { call.job = JSON.parse(input); callback(null, workerOutput); } } };
    } };
    return require(name);
  } };
  vm.runInNewContext(compile("../app/api/m365/exchange/mail-flow.ts"), context);
  return { ...context.exports, calls };
}

function request({ selectedTenant = tenant, selectedOperator = operator, origin = "http://localhost:3000" } = {}) {
  return new Request("http://localhost:3000/api/m365/exchange/alert-policy-diagnostic", { method: "POST",
    headers: { host: "localhost:3000", origin, "sec-fetch-site": "same-origin",
      "x-exchange-selected-tenant": selectedTenant, "x-exchange-selected-operator": selectedOperator } });
}

async function rejects(promise, status) {
  await assert.rejects(promise, error => error.status === status);
}

test("the diagnostic is refused before PowerShell unless every gate and the identity binding pass", async () => {
  for (const [overrides, status] of [
    [{ ALERT_POLICY_DIAGNOSTIC: undefined }, 404], [{ ALERT_POLICY_DIAGNOSTIC: "true" }, 404],
    [{ EXCHANGE_COLLECTION_ENABLED: undefined, PURVIEW_COLLECTION_ENABLED: "1" }, 404],
    [{ EXCHANGE_COLLECTION_ENABLED: undefined }, 404], [{ NODE_ENV: "production" }, 404],
    [{ NEXTAUTH_URL: "https://example.invalid" }, 404], [{ EXCHANGE_PROBE_OPERATOR_UPN: undefined }, 503],
  ]) {
    const loaded = load(overrides);
    await rejects(loaded.readAlertPolicyDiagnostic(request(), token(), tenant), status);
    assert.equal(loaded.calls.length, 0, JSON.stringify(overrides));
  }
  for (const [req, tok, selected, status] of [
    [request({ selectedOperator: other }), token(), tenant, 403],
    [request({ selectedTenant: other }), token(), tenant, 403],
    [request(), token(), other, 403],
    [request({ origin: "http://evil.invalid" }), token(), tenant, 403],
    [request(), token({ tid: other }), tenant, 403],
    [request(), token({ oid: other }), tenant, 403],
    [request(), token({ aud: "https://graph.microsoft.com" }), tenant, 403],
    [request(), token({ scp: "User.Read" }), tenant, 403],
    [request(), token({ exp: 1 }), tenant, 403],
  ]) {
    const loaded = load();
    await rejects(loaded.readAlertPolicyDiagnostic(req, tok, selected), status);
    assert.equal(loaded.calls.length, 0);
  }
});

test("one fixed command runs in an isolated Windows PowerShell process with the token on stdin only", async () => {
  const worker = JSON.stringify({ connection: "accepted", sessionIdentity: "verified", imported: true, stage: "complete",
    execution: "captured", cleanup: "confirmed", count: 2, limitExceeded: false, capturedAt: "2026-12-09T00:00:00.000Z",
    properties: { Name: { present: 2, null: 0, missing: 0, types: ["System.String"] }, "Bad Name": { present: 1, null: 0, missing: 1, types: [] } },
    values: { Category: { counts: { MailFlow: 2, "has space": 1 }, overflow: 0 }, Name: { counts: { Secret: 1 }, overflow: 0 } },
    categoryByDisabled: { "MailFlow|false": 2, "a|b|c": 1 }, propertiesTruncated: false, invalidPropertyNames: 0,
    records: [{ Name: "Secret policy" }], extra: "drop-me", failure: null });
  const loaded = load({}, worker);
  const bearer = token(); // One token: its expiry comes from the current second.
  const result = JSON.parse(JSON.stringify(await loaded.readAlertPolicyDiagnostic(request(), bearer, tenant)));
  assert.equal(loaded.calls.length, 1);
  const [{ file, args, options, job }] = loaded.calls;
  assert.match(file, /WindowsPowerShell\\v1\.0\\powershell\.exe$/);
  assert.ok(["-NoProfile", "-NonInteractive", "-NoLogo"].every(flag => args.includes(flag)));
  assert.equal(args.join(" ").includes(bearer), false);
  assert.equal(options.timeout, 75000);
  assert.equal(options.maxBuffer, 512 * 1024);
  assert.equal(job.command, "Get-ProtectionAlert");
  assert.equal(job.token, bearer);
  assert.deepEqual(Object.keys(result.properties), ["Name"]);
  assert.deepEqual(result.values, { Category: { counts: { MailFlow: 2 }, overflow: 0 } });
  assert.deepEqual(result.categoryByDisabled, { "MailFlow|false": 2 });
  assert.equal(result.droppedEntries, 4);
  assert.equal(JSON.stringify(result).includes("Secret"), false);
  assert.equal("records" in result || "extra" in result, false);
  assert.deepEqual([result.execution, result.cleanup, result.count, result.recordLimit], ["captured", "confirmed", 2, 2000]);
  // An unparseable worker result is a failure, never an empty success.
  await rejects(load({}, "not json").readAlertPolicyDiagnostic(request(), token(), tenant), 502);
});

test("the Purview worker and its four sources are unchanged", () => {
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8");
  assert.match(source, /\$commands = @\('Get-Label', 'Get-LabelPolicy', 'Get-DlpCompliancePolicy', 'Get-DlpComplianceRule'\)/);
  assert.equal(/purview:[a-z-]+": "Get-ProtectionAlert"/.test(source), false);
  const { ALERT_POLICY_DIAGNOSTIC_SCRIPT } = load();
  assert.equal(/Set-|New-|Remove-|Enable-|Disable-ProtectionAlert|Invoke-Expression/.test(
    ALERT_POLICY_DIAGNOSTIC_SCRIPT.replace(/Disconnect-ExchangeOnline/g, "")), false);
  // The Generate selector gate for Alert Policies is covered in alert-policy-collection.test.mjs.
});

const prelude = String.raw`
$Scenario = $env:ALERT_TEST_SCENARIO
$global:connected = $false
function Import-Module { param([Parameter(ValueFromRemainingArguments)]$rest) }
function Get-ConnectionInformation {
    if (-not $global:connected) { return }
    $tid = if ($Scenario -eq 'identity-mismatch') { '99999999-9999-9999-9999-999999999999' } else { $env:ALERT_TEST_TENANT }
    [pscustomobject]@{ State = 'Connected'; TokenStatus = 'Active'; IsEopSession = $true; CertificateAuthentication = $false; TenantID = $tid } }
function Connect-IPPSSession { param($AccessToken, $UserPrincipalName, $CommandName, $ShowBanner, $EnableErrorReporting, $ErrorAction)
    if ($CommandName.Count -ne 1 -or $CommandName[0] -ne 'Get-ProtectionAlert') { throw 'unexpected command list' }
    $global:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm, $ErrorAction) $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported, $ErrorAction)
    if ($Scenario -ne 'unavailable') { [pscustomobject]@{ Name = $Name } } }
function Get-ProtectionAlert { [CmdletBinding()] param()
    if ($Scenario -eq 'denied') { Write-Error -Message 'Access is denied.' -Category PermissionDenied -ErrorAction Stop }
    if ($Scenario -eq 'empty') { return }
    $count = if ($Scenario -eq 'limit') { 2001 } else { 1 }
    for ($i = 0; $i -lt $count; $i++) {
        $policy = [pscustomobject]@{ Name = 'Secret Reply-all storm policy'; Description = 'Secret description'; Category = 'MailFlow';
            Severity = 'Medium'; Disabled = $false; IsSystemRule = $true; NotifyUser = @('person@example.invalid'); Comment = $null;
            ThreatType = 'Secret threat text with spaces' }
        $policy | Add-Member -NotePropertyName 'Bad Name' -NotePropertyValue 'Secret'
        $policy
        [pscustomobject]@{ Name = 'Secret phish policy'; Category = 'ThreatManagement'; Severity = 'High'; Disabled = $true }
    } }
`;

function runWorker(scenario) {
  const { ALERT_POLICY_DIAGNOSTIC_SCRIPT } = load();
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "alert-diagnostic-")), "worker.ps1");
  fs.writeFileSync(file, "\uFEFF" + prelude + ALERT_POLICY_DIAGNOSTIC_SCRIPT, "utf8");
  const result = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
    input: JSON.stringify({ token: "exchange-token-secret", tenant, operator: "operator@example.invalid", categories: [],
      command: "Get-ProtectionAlert", readOnly: true }),
    env: { ...process.env, ALERT_TEST_SCENARIO: scenario, ALERT_TEST_TENANT: tenant }, encoding: "utf8", timeout: 120000 });
  fs.rmSync(path.dirname(file), { recursive: true, force: true });
  for (const secret of ["exchange-token-secret", "Secret", "person@", "example.invalid"]) {
    assert.equal(result.stdout.includes(secret), false, `${scenario}: ${secret}`);
  }
  return JSON.parse(result.stdout.trim());
}

test("real worker returns only field metadata and classification counts, then disconnects",
  { skip: process.platform !== "win32" }, () => {
    const out = runWorker("normal");
    assert.deepEqual([out.connection, out.sessionIdentity, out.imported, out.execution, out.stage, out.cleanup, out.count],
      ["accepted", "verified", true, "captured", "complete", "confirmed", 2]);
    assert.deepEqual(out.properties.Name, { present: 2, null: 0, missing: 0, types: ["System.String"] });
    assert.deepEqual(out.properties.Comment, { present: 0, null: 1, missing: 1, types: [] });
    assert.deepEqual(out.properties.NotifyUser.types, ["System.Object[]"]);
    assert.equal(out.invalidPropertyNames, 1);
    assert.deepEqual(out.values.Category.counts, { MailFlow: 1, ThreatManagement: 1 });
    assert.deepEqual(out.values.Disabled.counts, { false: 1, true: 1 });
    assert.deepEqual(out.values.ThreatType.counts, { other: 1 });
    assert.deepEqual(out.categoryByDisabled, { "MailFlow|false": 1, "ThreatManagement|true": 1 });
    assert.equal("Name" in out.values || "Description" in out.values, false);
    const normalized = load().normalizeAlertPolicyDiagnostic(out);
    assert.equal(normalized.droppedEntries, 0);
  });

test("real worker reports limits, denial, unavailability and identity mismatch explicitly",
  { skip: process.platform !== "win32" }, () => {
    const limit = runWorker("limit");
    assert.deepEqual([limit.limitExceeded, limit.execution, limit.count, limit.cleanup], [true, "partial", 2000, "confirmed"]);
    const denied = runWorker("denied");
    assert.deepEqual([denied.execution, denied.count, denied.cleanup, denied.failure.category],
      ["permission_denied", 0, "confirmed", "PermissionDenied"]);
    const unavailable = runWorker("unavailable");
    assert.deepEqual([unavailable.imported, unavailable.execution, unavailable.cleanup], [false, "unavailable", "confirmed"]);
    const empty = runWorker("empty");
    assert.deepEqual([empty.execution, empty.count], ["empty", 0]);
    const mismatch = runWorker("identity-mismatch");
    assert.deepEqual([mismatch.sessionIdentity, mismatch.execution, mismatch.stage, mismatch.cleanup],
      ["unverified", "not_attempted", "identity", "confirmed"]);
  });
