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

// Offline only. Server gates run with a recording execFile stub; the real worker runs under Windows PowerShell with
// stub cmdlets. Nothing here contacts Microsoft.
const require = createRequire(import.meta.url);
const read = file => fs.readFileSync(new URL(file, import.meta.url), "utf8");
const compile = file => ts.transpileModule(read(file), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com", scp: "Exchange.Manage",
  tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600 })}.sig`;

function load(overrides = {}, outputs = []) {
  const calls = [];
  const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", EXCHANGE_COLLECTION_ENABLED: "1",
    ALERT_POLICY_COLLECTION_ENABLED: "1", EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
    EXCHANGE_PROBE_OPERATOR_UPN: "operator@example.invalid", NEXT_PUBLIC_AZURE_CLIENT_ID: client, SystemRoot: "C:\\Windows",
    ...overrides };
  for (const key of Object.keys(env)) if (env[key] === undefined) delete env[key];
  const context = { exports: {}, Buffer, URL, Date, TextDecoder, process: { env, platform: "win32" }, require: name => {
    if (name === "../runtime") return runtimeModule(context.process);
    if (name === "node:child_process") return { execFile: (file, args, options, callback) => {
      const call = { file, args, options };
      calls.push(call);
      const output = outputs[calls.length - 1];
      return { stdin: { on() {}, end(input) { call.job = JSON.parse(input);
        callback(null, typeof output === "string" ? output : JSON.stringify(output ?? null)); } } };
    } };
    return require(name);
  } };
  vm.runInNewContext(compile("../app/api/m365/exchange/mail-flow.ts"), context);
  return { ...context.exports, calls };
}

const request = () => new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST",
  headers: { host: "localhost:3000", origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
    "x-exchange-selected-tenant": tenant, "x-exchange-selected-operator": operator } });
const alertOutput = (overrides = {}) => ({ connection: "accepted", sessionIdentity: "verified", imported: true,
  stage: "complete", execution: "captured", cleanup: "confirmed", count: 3, limitExceeded: false,
  capturedAt: "2026-12-09T07:11:32.0000000Z", records: [{ Guid: tenant, Name: "Policy", Category: "MailFlow", Disabled: false }],
  excluded: { otherCategory: 1, disabled: 1, unclassified: 0 }, failure: null, ...overrides });
const exoOutput = { accepted: true, tenantMatch: true, stage: "reads", disconnected: true, transport: "ok",
  organization: "ok", mailboxes: "skipped", groups: {}, reads: { "Get-TransportConfig": { capturedAt: "x", properties: {} },
    "Get-OrganizationConfig": { capturedAt: "x", properties: {} } } };
const plain = value => JSON.parse(JSON.stringify(value));

test("Alert Policies is refused before any PowerShell process unless the server-only gate is on", async () => {
  for (const overrides of [{ ALERT_POLICY_COLLECTION_ENABLED: undefined }, { ALERT_POLICY_COLLECTION_ENABLED: "true" },
    { NEXT_PUBLIC_ALERT_POLICY_COLLECTION: "1", ALERT_POLICY_COLLECTION_ENABLED: undefined }]) {
    const loaded = load(overrides, [alertOutput()]);
    await assert.rejects(loaded.readExchangeConfiguration(request(), token, tenant, ["exchange:alert-policies"]),
      error => error.status === 503);
    assert.equal(loaded.calls.length, 0);
  }
  const loaded = load({ EXCHANGE_COLLECTION_ENABLED: undefined, PURVIEW_COLLECTION_ENABLED: "1" }, [alertOutput()]);
  await assert.rejects(loaded.readExchangeConfiguration(request(), token, tenant, ["exchange:alert-policies"]),
    error => error.status === 404);
  assert.equal(loaded.calls.length, 0);
});

test("Alert Policies selected alone runs only the Security & Compliance worker in collect mode", async () => {
  const loaded = load({}, [alertOutput()]);
  assert.equal(loaded.isExchangeCollectionCategory("exchange:alert-policies"), true);
  const collection = plain(await loaded.readExchangeConfiguration(request(), token, tenant, ["exchange:alert-policies"]));
  assert.equal(loaded.calls.length, 1);
  const [{ job, options, args }] = loaded.calls;
  assert.deepEqual([job.command, job.collect, job.categories], ["Get-ProtectionAlert", true, []]);
  assert.equal(args.join(" ").includes(token), false);
  assert.equal(options.timeout, 75000);
  assert.equal(options.maxBuffer, 7 * 1024 * 1024 + 8192);
  assert.deepEqual(collection, { tenant, operatorId: operator, alertPolicies: "ok", sources: { "Get-ProtectionAlert": {
    capturedAt: "2026-12-09T07:11:32.0000000Z", records: alertOutput().records, policiesRead: 3,
    excluded: { otherCategory: 1, disabled: 1, unclassified: 0 } } } });
});

test("mixed Exchange requests keep the Exchange Online worker and add the separate alert worker", async () => {
  const loaded = load({}, [exoOutput, alertOutput()]);
  const collection = plain(await loaded.readExchangeConfiguration(request(), token, tenant,
    ["exchange:mail-flow", "exchange:alert-policies"]));
  assert.equal(loaded.calls.length, 2);
  assert.deepEqual(loaded.calls[0].job.categories, ["exchange:mail-flow"]);
  assert.equal("command" in loaded.calls[0].job, false);
  assert.equal(loaded.calls[1].job.collect, true);
  assert.deepEqual(Object.keys(collection.sources).sort(), ["Get-OrganizationConfig", "Get-ProtectionAlert", "Get-TransportConfig"]);
  assert.deepEqual([collection.transport, collection.organization, collection.alertPolicies], ["ok", "ok", "ok"]);
  // Without Alert Policies the Exchange Online path is unchanged and no alert worker starts.
  const other = load({ ALERT_POLICY_COLLECTION_ENABLED: undefined }, [exoOutput]);
  const plainCollection = plain(await other.readExchangeConfiguration(request(), token, tenant, ["exchange:mail-flow"]));
  assert.equal(other.calls.length, 1);
  assert.equal("alertPolicies" in plainCollection, false);
});

test("coverage states pass through; failed cleanup, identity, limits and malformed output fail closed", async () => {
  for (const [execution, state] of [["empty", "empty"], ["partial", "partial"], ["permission_denied", "permission_denied"],
    ["unavailable", "unavailable"], ["retrieval_failed", "failed"]]) {
    const loaded = load({}, [alertOutput({ execution, records: [] })]);
    const collection = await loaded.readExchangeConfiguration(request(), token, tenant, ["exchange:alert-policies"]);
    assert.equal(collection.alertPolicies, state);
  }
  for (const [overrides, status] of [
    [{ cleanup: "unconfirmed" }, 502], [{ sessionIdentity: "unverified" }, 502], [{ connection: "not_attempted" }, 502],
    [{ limitExceeded: true, execution: "partial" }, 413], [{ records: "x" }, 502], [{ stage: "read" }, 502],
    [{ excluded: { otherCategory: 1 } }, 502], [{ execution: "unknown" }, 502],
  ]) {
    const loaded = load({}, [alertOutput(overrides)]);
    await assert.rejects(loaded.readExchangeConfiguration(request(), token, tenant, ["exchange:alert-policies"]),
      error => error.status === status, JSON.stringify(overrides));
  }
  await assert.rejects(load({}, ["not json"]).readExchangeConfiguration(request(), token, tenant, ["exchange:alert-policies"]),
    error => error.status === 502);
});

test("the selector, browser helper and Generate route gate Alert Policies behind default-off switches", () => {
  const selector = read("../lib/entra-final-config.ts");
  assert.match(selector, /"exchange:alert-policies": "Alert Policies",\r?\n  "exchange:mail-flow"/);
  assert.match(selector, /localExchangeEnabled\(\) && process\.env\.NEXT_PUBLIC_ALERT_POLICY_COLLECTION === "1"/);
  assert.match(selector, /selected\.includes\(ALERT_POLICIES_CATEGORY\) && !localAlertPolicyCollectionEnabled\(\)/);
  const explorer = read("../components/tasks/EntraExplorer.tsx");
  assert.match(explorer, /children: exchangeLeaves\.filter\(leaf => leaf\.key !== ALERT_POLICIES_CATEGORY\)/);
  assert.match(explorer, /alertPoliciesOffered = alertPoliciesEnabled && [\s\S]{0,200}alertPoliciesOffered \? exchangeAlertNode : exchangeNode/);
  const route = read("../app/api/m365/entra/generate/route.ts");
  const gate = route.indexOf("exchangeCategories.includes(ALERT_POLICIES) && !alertPolicyCollectionEnabled()");
  assert.ok(gate > 0 && gate < route.indexOf("readExchangeConfiguration(request"));
  const page = read("../app/(authenticated)/generate/final-config/page.tsx");
  assert.match(page, /checkedM365Keys\.includes\(ALERT_POLICIES_CATEGORY\) && !alertPolicyCollectionEnabled/);
});

const prelude = String.raw`
$Scenario = $env:ALERT_TEST_SCENARIO
$global:connected = $false
function Import-Module { param([Parameter(ValueFromRemainingArguments)]$rest) }
function Get-ConnectionInformation {
    if (-not $global:connected) { return }
    [pscustomobject]@{ State = 'Connected'; TokenStatus = 'Active'; IsEopSession = $true; CertificateAuthentication = $false; TenantID = $env:ALERT_TEST_TENANT } }
function Connect-IPPSSession { param($AccessToken, $UserPrincipalName, $CommandName, $ShowBanner, $EnableErrorReporting, $ErrorAction)
    if ($CommandName.Count -ne 1 -or $CommandName[0] -ne 'Get-ProtectionAlert') { throw 'unexpected command list' }
    $global:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm, $ErrorAction) if ($Scenario -eq 'cleanup') { throw 'disconnect failed' } $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported, $ErrorAction) [pscustomobject]@{ Name = $Name } }
function Get-ProtectionAlert { [CmdletBinding()] param()
    if ($Scenario -eq 'denied') { Write-Error -Message 'Access is denied.' -Category PermissionDenied -ErrorAction Stop }
    $repeat = if ($Scenario -eq 'limit') { 500 } else { 1 }
    for ($i = 0; $i -lt $repeat; $i++) {
        $operations = [Collections.ArrayList]::new(); $null = $operations.Add('MailRedirect')
        $notify = [Collections.ArrayList]::new(); $null = $notify.Add('admin@contoso.test')
        [pscustomobject]@{ Guid = [guid]'aaaaaaaa-0000-0000-0000-00000000000a'; Name = 'Active mail flow policy'; Category = 'MailFlow';
            Severity = 'Low'; Disabled = $false; IsSystemRule = $true; ThreatType = 'MailFlow'; Comment = 'Policy comment';
            Filter = $null; Operation = $operations; AggregationType = 'None'; Threshold = 3; TimeWindow = 60;
            NotificationEnabled = $false; NotifyUser = $notify; Description = 'never forwarded'; CreatedBy = 'never forwarded';
            WhenChangedUTC = [datetime]::new(2025, 9, 30, 6, 17, 49, [DateTimeKind]::Unspecified) }
        [pscustomobject]@{ Name = 'Disabled mail flow policy'; Category = 'MailFlow'; Disabled = $true }
        [pscustomobject]@{ Name = 'Threat policy'; Category = 'ThreatManagement'; Disabled = $false }
        [pscustomobject]@{ Name = 'Unclassified category'; Category = $null; Disabled = $false }
        [pscustomobject]@{ Name = 'Unclassified state'; Category = 'MailFlow'; Disabled = 'False' }
    } }
`;

function runWorker(scenario) {
  const { ALERT_POLICY_DIAGNOSTIC_SCRIPT } = load();
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "alert-collect-")), "worker.ps1");
  fs.writeFileSync(file, "\uFEFF" + prelude + ALERT_POLICY_DIAGNOSTIC_SCRIPT, "utf8");
  const result = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
    input: JSON.stringify({ token: "exchange-token-secret", tenant, operator: "operator@example.invalid", categories: [],
      command: "Get-ProtectionAlert", collect: true, readOnly: true }),
    env: { ...process.env, ALERT_TEST_SCENARIO: scenario, ALERT_TEST_TENANT: tenant }, encoding: "utf8", timeout: 120000 });
  fs.rmSync(path.dirname(file), { recursive: true, force: true });
  for (const secret of ["exchange-token-secret", "never forwarded", "Disabled mail flow policy", "Threat policy", "Unclassified"]) {
    assert.equal(result.stdout.includes(secret), false, `${scenario}: ${secret}`);
  }
  return JSON.parse(result.stdout.trim());
}

test("real worker forwards only active MailFlow policies with allowlisted, converted properties",
  { skip: process.platform !== "win32" }, () => {
    const out = runWorker("normal");
    assert.deepEqual([out.connection, out.sessionIdentity, out.execution, out.stage, out.cleanup, out.count],
      ["accepted", "verified", "captured", "complete", "confirmed", 5]);
    assert.deepEqual(out.excluded, { otherCategory: 1, disabled: 1, unclassified: 2 });
    assert.deepEqual(out.records, [{ Guid: "aaaaaaaa-0000-0000-0000-00000000000a", Name: "Active mail flow policy",
      Category: "MailFlow", Severity: "Low", Disabled: false, IsSystemRule: true, ThreatType: "MailFlow",
      Comment: "Policy comment", Filter: null, Operation: ["MailRedirect"], AggregationType: "None", Threshold: 3,
      TimeWindow: 60, NotificationEnabled: false, NotifyUser: ["admin@contoso.test"], WhenChangedUTC: "2025-09-30T06:17:49.0000000Z" }]);
    // Collect mode does not emit the diagnostic metadata.
    assert.deepEqual([Object.keys(out.properties).length, Object.keys(out.values).length], [0, 0]);
  });

test("real worker reports limit, denial and failed cleanup explicitly", { skip: process.platform !== "win32" }, () => {
  const limit = runWorker("limit");
  assert.deepEqual([limit.limitExceeded, limit.execution, limit.count, limit.cleanup], [true, "partial", 2000, "confirmed"]);
  const denied = runWorker("denied");
  assert.deepEqual([denied.execution, denied.records, denied.cleanup], ["permission_denied", [], "confirmed"]);
  const cleanup = runWorker("cleanup");
  assert.deepEqual([cleanup.execution, cleanup.cleanup], ["captured", "unconfirmed"]);
});
