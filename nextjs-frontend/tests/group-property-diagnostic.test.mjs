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

// Offline only. The server gates run with a recording execFile stub; the real worker runs under Windows PowerShell with
// stub cmdlets; the Graph summary runs on synthetic objects. Nothing here contacts Microsoft.
const require = createRequire(import.meta.url);
const compile = (text) => ts.transpileModule(text, {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com",
  scp: "Exchange.Manage", tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;
const COMMANDS = ["Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup"];

function load(overrides = {}, workerOutput = "null") {
  const calls = [];
  const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", EXCHANGE_COLLECTION_ENABLED: "1",
    GROUP_PROPERTY_DIAGNOSTIC: "1", EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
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
  vm.runInNewContext(compile(fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8")), context);
  return { ...context.exports, calls };
}

function request({ selectedTenant = tenant, selectedOperator = operator, origin = "http://localhost:3000" } = {}) {
  return new Request("http://localhost:3000/api/m365/exchange/group-property-diagnostic", { method: "POST",
    headers: { host: "localhost:3000", origin, "sec-fetch-site": "same-origin",
      "x-exchange-selected-tenant": selectedTenant, "x-exchange-selected-operator": selectedOperator } });
}

async function rejects(promise, status) {
  await assert.rejects(promise, error => error.status === status);
}

test("the Groups diagnostic is refused before PowerShell unless every gate and the identity binding pass", async () => {
  for (const [overrides, status] of [
    [{ GROUP_PROPERTY_DIAGNOSTIC: undefined }, 404], [{ GROUP_PROPERTY_DIAGNOSTIC: "true" }, 404],
    [{ GROUP_PROPERTY_DIAGNOSTIC: undefined, ALERT_POLICY_DIAGNOSTIC: "1" }, 404],
    [{ EXCHANGE_COLLECTION_ENABLED: undefined }, 404], [{ NODE_ENV: "production" }, 404],
    [{ NEXTAUTH_URL: "https://example.invalid" }, 404], [{ EXCHANGE_PROBE_OPERATOR_UPN: undefined }, 503],
  ]) {
    const loaded = load(overrides);
    await rejects(loaded.readGroupPropertyDiagnostic(request(), token(), tenant), status);
    assert.equal(loaded.calls.length, 0, JSON.stringify(overrides));
  }
  for (const [req, tok, selected] of [
    [request({ selectedOperator: other }), token(), tenant], [request({ selectedTenant: other }), token(), tenant],
    [request(), token(), other], [request({ origin: "http://evil.invalid" }), token(), tenant],
    [request(), token({ tid: other }), tenant], [request(), token({ oid: other }), tenant],
    [request(), token({ aud: "https://graph.microsoft.com" }), tenant], [request(), token({ exp: 1 }), tenant],
  ]) {
    const loaded = load();
    await rejects(loaded.readGroupPropertyDiagnostic(req, tok, selected), 403);
    assert.equal(loaded.calls.length, 0);
  }
  // The Alert Policies diagnostic switch does not open this diagnostic, and the reverse.
  await rejects(load({ GROUP_PROPERTY_DIAGNOSTIC: "1", ALERT_POLICY_DIAGNOSTIC: undefined })
    .readAlertPolicyDiagnostic(request(), token(), tenant), 404);
});

test("the server keeps only allowlisted counts and type names from the worker", async () => {
  const worker = JSON.stringify({ connection: "accepted", sessionIdentity: "verified", stage: "complete", cleanup: "confirmed",
    capturedAt: "2026-12-10T00:00:00.000Z", extra: "Secret", commands: {
      "Get-DistributionGroup": { execution: "captured", count: 1, limitReached: false, records: [{ DisplayName: "Secret" }],
        properties: { Description: { missing: 0, shapes: { collection: 1, "Secret shape": 1 },
          types: { "System.Collections.ArrayList": 1, "Secret type with spaces": 1 }, itemTypes: { "System.String": 1 } },
          DisplayName: { missing: 0, shapes: { string: 1 }, types: { "System.String": 1 }, itemTypes: {} } },
        values: { RecipientTypeDetails: { MailUniversalDistributionGroup: 1, "secret@example.invalid": 1 },
          DisplayName: { Secret: 1 } },
        emailAddresses: { primarySmtp: 1, secondarySmtp: 0, recordsPrimaryOnly: 1, "secret@example.invalid": 1 } },
      "Get-Secret": { execution: "captured" } } });
  const loaded = load({}, worker);
  const bearer = token(); // One token: its expiry comes from the current second.
  const result = JSON.parse(JSON.stringify(await loaded.readGroupPropertyDiagnostic(request(), bearer, tenant)));
  assert.equal(loaded.calls.length, 1);
  const [{ file, args, options, job }] = loaded.calls;
  assert.match(file, /WindowsPowerShell\\v1\.0\\powershell\.exe$/);
  assert.equal(args.join(" ").includes(bearer), false);
  assert.equal(options.maxBuffer, 512 * 1024);
  assert.equal(job.token, bearer);
  assert.deepEqual(Object.keys(result.commands), COMMANDS);
  const distribution = result.commands["Get-DistributionGroup"];
  assert.deepEqual(distribution.properties.Description, { missing: 0, shapes: { collection: 1 },
    types: { "System.Collections.ArrayList": 1 }, itemTypes: { "System.String": 1 } });
  assert.equal("DisplayName" in distribution.properties || "DisplayName" in distribution.values, false);
  assert.deepEqual(distribution.values, { RecipientTypeDetails: { MailUniversalDistributionGroup: 1 } });
  assert.deepEqual(distribution.emailAddresses, { primarySmtp: 1, secondarySmtp: 0, recordsPrimaryOnly: 1 });
  assert.equal(result.commands["Get-UnifiedGroup"].execution, "not_attempted");
  assert.equal(JSON.stringify(result).includes("Secret") || JSON.stringify(result).includes("secret"), false);
  await rejects(load({}, "not json").readGroupPropertyDiagnostic(request(), token(), tenant), 502);
});

test("the worker is read-only and the Generate collector reads only the approved group properties", () => {
  const { GROUP_PROPERTY_DIAGNOSTIC_SCRIPT } = load();
  assert.equal(/Set-|New-|Remove-|Add-DistributionGroupMember|Invoke-Expression/.test(GROUP_PROPERTY_DIAGNOSTIC_SCRIPT), false);
  assert.match(GROUP_PROPERTY_DIAGNOSTIC_SCRIPT, /\$limit = 200/);
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8");
  assert.match(source, /\$properties = @\('ExternalDirectoryObjectId', 'Guid', 'DisplayName', 'Alias', 'PrimarySmtpAddress',\s+'Notes', 'EmailAddresses', 'IsDirSynced', 'WhenCreatedUTC'\)/);
  assert.match(source, /if \(\$command -eq 'Get-UnifiedGroup'\) \{ \$properties \+= @\('AccessType', 'ResourceProvisioningOptions', 'IsMembershipDynamic'\) \}/);
  assert.match(source, /else \{ \$properties \+= @\('Description', 'RecipientTypeDetails'\) \}/);
});

const prelude = String.raw`
$Scenario = $env:GROUP_TEST_SCENARIO
$global:connected = $false
function Import-Module { param([Parameter(ValueFromRemainingArguments)]$rest) }
function Get-ConnectionInformation {
    if (-not $global:connected) { return }
    $tid = if ($Scenario -eq 'identity-mismatch') { '99999999-9999-9999-9999-999999999999' } else { $env:GROUP_TEST_TENANT }
    [pscustomobject]@{ State = 'Connected'; TokenStatus = 'Active'; IsEopSession = $false; CertificateAuthentication = $false; TenantID = $tid } }
function Connect-ExchangeOnline { param($AccessToken, $UserPrincipalName, $CommandName, $ShowBanner, $EnableErrorReporting, $ErrorAction)
    if (($CommandName -join ',') -ne 'Get-DistributionGroup,Get-UnifiedGroup,Get-DynamicDistributionGroup') { throw 'unexpected command list' }
    $global:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm, $ErrorAction) $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported, $ErrorAction) [pscustomobject]@{ Name = $Name } }
function Get-DistributionGroup { [CmdletBinding()] param($ResultSize)
    if ($ResultSize -ne 200) { throw 'unbounded' }
    $description = [Collections.ArrayList]@('Secret description line')
    [pscustomobject]@{ DisplayName = 'Secret group'; PrimarySmtpAddress = 'secret@example.invalid';
        EmailAddresses = @('SMTP:secret@example.invalid', 'smtp:alias@example.invalid', 'X500:/o=Secret', 'SPO:SPO_secret');
        Description = $description; RecipientTypeDetails = 'MailUniversalDistributionGroup'; GroupType = 'Universal' }
    [pscustomobject]@{ DisplayName = 'Secret security'; PrimarySmtpAddress = 'sec@example.invalid';
        EmailAddresses = @('SMTP:sec@example.invalid', 'smtp:sec@example.invalid'); Description = [Collections.ArrayList]@();
        RecipientTypeDetails = 'MailUniversalSecurityGroup'; GroupType = 'Universal, SecurityEnabled' } }
function Get-UnifiedGroup { [CmdletBinding()] param($ResultSize)
    if ($Scenario -eq 'denied') { Write-Error -Message 'Access is denied.' -Category PermissionDenied -ErrorAction Stop }
    [pscustomobject]@{ DisplayName = 'Secret team'; PrimarySmtpAddress = 'team@example.invalid'; Notes = 'Secret notes';
        EmailAddresses = @('SMTP:team@example.invalid'); ResourceProvisioningOptions = @('Team'); IsMembershipDynamic = $false;
        AccessType = 'Private' } }
function Get-DynamicDistributionGroup { [CmdletBinding()] param($ResultSize) }
`;

function runWorker(scenario) {
  const { GROUP_PROPERTY_DIAGNOSTIC_SCRIPT } = load();
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "group-diagnostic-")), "worker.ps1");
  fs.writeFileSync(file, "\uFEFF" + prelude + GROUP_PROPERTY_DIAGNOSTIC_SCRIPT, "utf8");
  const result = spawnSync("powershell.exe", ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
    input: JSON.stringify({ token: "exchange-token-secret", tenant, operator: "operator@example.invalid", categories: [] }),
    env: { ...process.env, GROUP_TEST_SCENARIO: scenario, GROUP_TEST_TENANT: tenant }, encoding: "utf8", timeout: 120000 });
  fs.rmSync(path.dirname(file), { recursive: true, force: true });
  for (const secret of ["exchange-token-secret", "Secret", "secret", "example.invalid", "alias@"]) {
    assert.equal(result.stdout.includes(secret), false, `${scenario}: ${secret}`);
  }
  return JSON.parse(result.stdout.trim());
}

test("real worker returns property shapes and address prefix counts only, then disconnects",
  { skip: process.platform !== "win32" }, () => {
    const out = runWorker("normal");
    assert.deepEqual([out.connection, out.sessionIdentity, out.stage, out.cleanup], ["accepted", "verified", "complete", "confirmed"]);
    const distribution = out.commands["Get-DistributionGroup"];
    assert.deepEqual([distribution.execution, distribution.count, distribution.limitReached], ["captured", 2, false]);
    assert.deepEqual(distribution.emailAddresses, { primarySmtp: 2, secondarySmtp: 1, secondarySmtpMatchingPrimary: 1,
      x500: 1, spo: 1, otherPrefix: 0, nonString: 0, recordsWithSecondarySmtp: 1, recordsPrimaryOnly: 1 });
    assert.deepEqual(distribution.properties.Description.shapes, { collection: 1, emptyCollection: 1 });
    assert.deepEqual(distribution.properties.Description.itemTypes, { "System.String": 1 });
    assert.deepEqual(distribution.values.GroupType, { Universal: 1, "Universal,SecurityEnabled": 1 });
    const unified = out.commands["Get-UnifiedGroup"];
    assert.deepEqual(unified.values.ResourceProvisioningOptions, { Team: 1 });
    assert.deepEqual(unified.values.IsMembershipDynamic, { False: 1 });
    assert.equal(out.commands["Get-DynamicDistributionGroup"].execution, "empty");
    const normalized = JSON.parse(JSON.stringify(load().normalizeGroupPropertyDiagnostic(out)));
    assert.deepEqual(normalized.commands["Get-DistributionGroup"].emailAddresses, distribution.emailAddresses);
  });

test("real worker reports denial and identity mismatch explicitly", { skip: process.platform !== "win32" }, () => {
  const denied = runWorker("denied");
  assert.deepEqual([denied.commands["Get-UnifiedGroup"].execution, denied.cleanup], ["permission_denied", "confirmed"]);
  const mismatch = runWorker("identity-mismatch");
  assert.deepEqual([mismatch.sessionIdentity, mismatch.stage, mismatch.cleanup, Object.keys(mismatch.commands).length],
    ["unverified", "identity", "confirmed", 0]);
});

test("the Graph summary is one bounded v1.0 read that returns counts only", () => {
  const source = fs.readFileSync(new URL("../lib/entra-final-config.ts", import.meta.url), "utf8")
    + "\nexports.__test = { summarizeGraphGroups, GRAPH_GROUP_DIAGNOSTIC_PATH };\n";
  const sandbox = { exports: {} };
  const graph = { exports: {} };
  vm.runInNewContext(compile(fs.readFileSync(new URL("../lib/entra-graph-collection.ts", import.meta.url), "utf8")), graph);
  vm.runInNewContext(compile(source), { module: sandbox, exports: sandbox.exports, process: { env: {} }, URL,
    encodeURIComponent, Promise, Set, Map, Object, Array, JSON, Error, String, RegExp, require: name => {
      if (name === "@azure/msal-browser") return { InteractionRequiredAuthError: class extends Error {} };
      if (name === "@/lib/msal") return { msalInstance: new Proxy({}, { get() { throw new Error("MSAL must not be used"); } }) };
      if (name === "./entra-graph-collection") return graph.exports;
      throw new Error("unexpected import " + name);
    } });
  const { summarizeGraphGroups, GRAPH_GROUP_DIAGNOSTIC_PATH } = sandbox.exports.__test;
  const { ENTRA_GRAPH_SCOPES: SCOPES } = graph.exports;
  assert.equal(GRAPH_GROUP_DIAGNOSTIC_PATH, "/groups?$select=id,groupTypes,mailEnabled,securityEnabled,isAssignableToRole,"
    + "resourceProvisioningOptions,proxyAddresses&$top=25");
  assert.equal(GRAPH_GROUP_DIAGNOSTIC_PATH.includes("/beta"), false);
  assert.deepEqual([...SCOPES].map(scope => scope.split("/").pop()),
    ["Organization.Read.All", "Policy.Read.All", "User.Read.All", "Domain.Read.All", "Group.ReadBasic.All"]);
  const summary = JSON.parse(JSON.stringify(summarizeGraphGroups([
    { id: "secret-id", groupTypes: ["Unified", "DynamicMembership"], securityEnabled: false, mailEnabled: true,
      isAssignableToRole: null, resourceProvisioningOptions: ["Team"],
      proxyAddresses: ["SMTP:secret@example.invalid", "smtp:alias@example.invalid", "SPO:SPO_x"] },
    { id: "secret-2", groupTypes: [], securityEnabled: true },
    ...Array.from({ length: 30 }, () => ({ id: "x" })),
  ])));
  assert.equal(summary.count, 25);
  assert.deepEqual(summary.groupTypes, { unified: 1, dynamicMembership: 1 });
  assert.deepEqual(summary.properties.securityEnabled, { missing: 23, null: 0, boolean: 2, array: 0, other: 0, trueCount: 1 });
  assert.deepEqual(summary.properties.isAssignableToRole, { missing: 24, null: 1, boolean: 0, array: 0, other: 0, trueCount: 0 });
  assert.deepEqual(summary.proxyAddresses, { primarySmtp: 1, secondarySmtp: 1, x500: 0, spo: 1, otherPrefix: 0 });
  assert.deepEqual(summary.resourceProvisioning, { team: 1, other: 0 });
  assert.equal(/secret|alias|example/.test(JSON.stringify(summary)), false);
});
