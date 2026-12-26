import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import { spawnSync } from "node:child_process";
import { createRequire } from "node:module";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";

// Mocked worker output and stubbed PowerShell commands only; no Teams connection is ever attempted.
const require = createRequire(import.meta.url);
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const identity = { tenant, operator, upn: "operator@example.invalid" };
const PWSH = path.join("C:\\Program Files", "PowerShell", "7", "pwsh.exe");
const ALIAS = path.join("C:\\Users\\synthetic\\AppData\\Local", "Microsoft", "WindowsApps", "pwsh.exe");
function load(execFile, { pwshInstalled = true, installed = pwshInstalled ? [PWSH] : [] } = {}) {
  const source = ts.transpileModule(fs.readFileSync(new URL("../app/api/m365/teams/collector.ts", import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const logs = [];
  const context = { exports: {}, Buffer, process: { env: { SystemRoot: "C:\\Windows", ProgramFiles: "C:\\Program Files",
    LOCALAPPDATA: "C:\\Users\\synthetic\\AppData\\Local" } },
    console: { warn: line => logs.push(line) }, setImmediate,
    require: name => name === "node:child_process" ? { execFile }
      : name === "node:fs" ? { existsSync: file => installed.includes(file),
        lstatSync: file => installed.includes(file) ? {} : undefined }
      : name === "../runtime" ? runtimeModule(context.process) : require(name) };
  vm.runInNewContext(source, context);
  return Object.assign(context.exports, { logs });
}
const all = ["teams:guest-access", "teams:external-access", "teams:messaging-policies", "teams:messaging-settings",
  "teams:meeting-policies"];
function complete(categories = all) {
  const { TEAMS_SOURCES } = load();
  const responses = {};
  for (const category of categories) for (const command of TEAMS_SOURCES[category]) {
    responses[`${category}:${command}`] = { status: "captured", records: [{}], truncated: false };
  }
  return { connected: true, tenantMatch: true, accountMatch: true, serviceTenant: "matched", disconnected: true, stage: "complete",
    runtime: "Core 7.7.0", responses };
}

test("collector forwards only a complete, identity-matched worker result", async () => {
  const { collectTeams } = load();
  let job;
  const result = await collectTeams("graph-token", "teams-token", identity, all, "2026-12-08T00:00:00.000Z",
    async received => (job = received, complete()));
  assert.equal(Object.keys(result.responses).length, 8);
  assert.equal(result.capturedAt, "2026-12-08T00:00:00.000Z");
  assert.deepEqual({ ...job, categories: [...job.categories] }, { graphToken: "graph-token", teamsToken: "teams-token",
    tenant, upn: "operator@example.invalid", categories: all });
});

test("collector fails closed for rejected tokens, wrong tenant or operator, and incomplete output", async () => {
  const { collectTeams } = load();
  const run = output => collectTeams("g", "t", identity, ["teams:messaging-settings"], "2026-12-08T00:00:00.000Z",
    async () => output);
  const base = complete(["teams:messaging-settings"]);
  const cases = [
    [null, 502], [{ ...base, connected: false }, 502],
    [{ ...base, tenantMatch: false }, 403], [{ ...base, accountMatch: false }, 403],
    [{ ...base, stage: "read" }, 502], [{ ...base, responses: {} }, 502],
    [{ ...base, responses: { ...base.responses, "teams:guest-access:Get-CsTenant": base.responses["teams:messaging-settings:Get-CsTeamsMessagingConfiguration"] } }, 502],
    [{ ...base, responses: { "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": { status: "ok", records: [], truncated: false } } }, 502],
  ];
  for (const [output, status] of cases) {
    await assert.rejects(run(output), error => error.status === status, JSON.stringify(output)?.slice(0, 80));
  }
  await assert.rejects(collectTeams("g", "t", identity, ["teams:unsupported"], "x", async () => complete()),
    error => error.status === 400);
});

test("Stage C delegated proof requires confirmed worker cleanup", async () => {
  const { collectTeams } = load();
  const selected = ["teams:messaging-settings"];
  await assert.rejects(collectTeams("g", "t", identity, selected, "x",
    async () => ({ ...complete(selected), disconnected: false }), undefined, () => {}, true),
  /did not confirm session cleanup/);
});

test("worker receives tokens only through stdin, never on the command line", async () => {
  let call;
  const { runTeamsWorker } = load((file, args, options, callback) => {
    const stdin = { written: "", on() {}, end(value) { this.written = value; callback(null, JSON.stringify({ connected: false })); } };
    call = { file, args, options, stdin };
    return { stdin };
  });
  await runTeamsWorker({ graphToken: "graph-secret", teamsToken: "teams-secret", tenant, upn: "u@example.invalid",
    categories: ["teams:guest-access"] });
  assert.equal(call.file, PWSH, "only PowerShell 7 at its fixed install path");
  assert.equal(call.options.env.POWERSHELL_TELEMETRY_OPTOUT, "1");
  assert.equal(call.options.env.POWERSHELL_UPDATECHECK, "Off");
  assert.ok(!call.args.join(" ").includes("secret"));
  assert.ok([call.file, ...call.args].join(" ").length < 32600, "Windows refuses a command line of 32,767 characters or more");
  assert.ok(call.stdin.written.includes("graph-secret") && call.stdin.written.includes("teams-secret"));
  assert.equal(Object.keys(call.options.env).includes("NEXTAUTH_SECRET"), false);
});

// Runs the real static worker script under Windows PowerShell with every Teams command stubbed.
const prelude = String.raw`
Add-Type -TypeDefinition @'
namespace Microsoft.Teams.Policy.Administration.Cmdlets.Core { public enum CommunicationWithExternalOrgs { OrganizationDefault, AllowAllExternalDomains, AllowSpecificExternalDomains, BlockSpecificExternalDomains, BlockAllExternalDomains } }
namespace Decoy { public enum CommunicationWithExternalOrgs { OrganizationDefault, BlockAllExternalDomains } }
'@
$Scenario = $env:TEAMS_TEST_SCENARIO
function Deny { if ($Scenario -eq 'all-denied') { throw 'Access denied for this operation' } }
function Get-CsTenant { param($ErrorAction)
    if ($Scenario -eq 'service-denied') { throw 'Access denied for this operation' }
    if ($Scenario -eq 'service-failed') { throw [System.UnauthorizedAccessException]::new('token not accepted') }
    # MicrosoftTeams writes this line straight to the console after a refused request (module ModuleCustom.cs).
    if ($Scenario -eq 'service-refused') { [Console]::WriteLine('Correlation id for this request : 11111111-aaaa-bbbb-cccc-222222222222'); throw 'Access denied for this operation' }
    if ($Scenario -eq 'service-401') { throw 'Response status code does not indicate success: 401 (Unauthorized).' }
    if ($Scenario -eq 'service-403') { throw 'Response status code does not indicate success: 403 (Forbidden).' }
    $tid = if ($Scenario -eq 'service-mismatch') { '99999999-9999-9999-9999-999999999999' } else { $env:TEAMS_TEST_TENANT }
    [pscustomobject]@{ TenantId = [guid]$tid; DisplayName = 'drop-me' } }
function Import-Module { param([Parameter(ValueFromRemainingArguments)]$rest) }
function Disconnect-MicrosoftTeams { param($ErrorAction) }
function Connect-MicrosoftTeams { param($TenantId, $AccessTokens, [switch]$DisableWAM, $ErrorAction)
    if (-not $PSBoundParameters.ContainsKey('AccessTokens')) {
        # Interactive sign-in stub (no window): requires the approved tenant and DisableWAM, then returns the module's
        # account and tenant readback for the scenario.
        if ($TenantId -ne $env:TEAMS_TEST_TENANT -or -not $DisableWAM) { throw 'Interactive stub expects the approved tenant and DisableWAM.' }
        if ($Scenario -eq 'signin-cancelled') { throw [System.OperationCanceledException]::new('User canceled authentication.') }
        $id = if ($Scenario -eq 'wrong-account') { 'other@example.invalid' } else { 'operator@example.invalid' }
        $tid = if ($Scenario -eq 'wrong-tenant') { '99999999-9999-9999-9999-999999999999' } else { $env:TEAMS_TEST_TENANT }
        $account = if ($Scenario -eq 'no-account') { $null } else { [pscustomobject]@{ Id = $id } }
        return [pscustomobject]@{ Account = $account; TenantId = [guid]$tid }
    }
    # Mirrors MicrosoftTeams 8.1.0: any -TenantId with -AccessTokens is rejected; the tenant comes from the tokens.
    if ($PSBoundParameters.ContainsKey('TenantId')) { throw [System.ArgumentException]::new('Not supported tenant type.') }
    if ($Scenario -eq 'connect-fails') { throw [System.UnauthorizedAccessException]::new('token rejected') }
    if ($Scenario -eq 'connect-detailed') {
        $inner = [System.UnauthorizedAccessException]::new('AADSTS700016: app 33333333-3333-3333-3333-333333333333 not found for operator@example.invalid')
        throw [System.InvalidOperationException]::new('Response status code does not indicate success: 401 (Unauthorized). Bearer eyJhbGciOi.eyJzdWIiOi.c2lnbmF0dXJl https://api.interfaces.records.teams.microsoft.com/path?tenant=11111111-1111-1111-1111-111111111111 ' + ('A' * 40), $inner) }
    if ($AccessTokens.Count -ne 2) { throw 'two tokens expected' }
    $tid = if ($Scenario -eq 'wrong-tenant') { '99999999-9999-9999-9999-999999999999' } else { $env:TEAMS_TEST_TENANT }
    [pscustomobject]@{ Account = [pscustomobject]@{ Id = 'operator@example.invalid' }; TenantId = [guid]$tid } }
function Get-CsTeamsGuestMessagingConfiguration { param($ErrorAction) Deny;
    [pscustomobject]@{ Identity = 'Global'; AllowUserChat = $true; AllowGiphy = $null; GiphyRatingType = 'Moderate'; AllowMemes = [pscustomobject]@{ x = 1 }; Secret = 'drop-me' } }
function Get-CsTeamsGuestMeetingConfiguration { param($ErrorAction) Deny; [pscustomobject]@{ AllowIPVideo = $false } }
function Get-CsTeamsGuestCallingConfiguration { param($ErrorAction) Deny; [pscustomobject]@{ AllowPrivateCalling = $false } }
# Objects as MicrosoftTeams 8.1.0 returns them: its script names the types and keeps the entries in AllowedDomain and Domain.
function Domains([string[]]$names) { ,[Collections.ArrayList]@($names | ForEach-Object { [pscustomobject]@{ Domain = $_ } }) }
function Get-CsTenantFederationConfiguration { param($ErrorAction) Deny;
    $edge = 'Deserialized.Microsoft.Rtc.Management.WritableConfig.Settings.Edge.'
    if ($Scenario -notlike 'domains-*') { return }
    $allowed = if ($Scenario -eq 'domains-all') { [pscustomobject]@{} } elseif ($Scenario -eq 'domains-other') { [pscustomobject]@{ AllowedDomain = 5 } }
        else { [pscustomobject]@{ AllowedDomain = [Collections.ArrayList]@() } }
    if ($Scenario -eq 'domains-list') { $allowed.AllowedDomain = Domains @('a.example') }
    if ($Scenario -ne 'domains-other') { $allowed.PSObject.TypeNames.Insert(0, $edge + $(if ($Scenario -eq 'domains-all') { 'AllowAllKnownDomains' } else { 'AllowList' })) }
    $blocked = if ($Scenario -eq 'domains-all') { Domains @('b.example', 'c.example') } elseif ($Scenario -eq 'domains-other') { 'text' } else { ,[Collections.ArrayList]@() }
    [pscustomobject]@{ AllowFederatedUsers = $true; AllowedDomains = $allowed; BlockedDomains = $blocked } }
function Get-CsExternalAccessPolicy { param($ErrorAction) Deny;
    [pscustomobject]@{ Identity = 'Global'; EnableFederationAccess = $true; CommunicationWithExternalOrgs = [Microsoft.Teams.Policy.Administration.Cmdlets.Core.CommunicationWithExternalOrgs]::BlockAllExternalDomains }
    [pscustomobject]@{ Identity = 'Tag:Decoy'; CommunicationWithExternalOrgs = [Decoy.CommunicationWithExternalOrgs]::BlockAllExternalDomains }
    [pscustomobject]@{ Identity = 'Tag:Number'; CommunicationWithExternalOrgs = 4 } }
function Get-CsTeamsMessagingPolicy { param($ErrorAction) Deny; throw 'Access denied for this operation' }
function Get-CsTeamsMessagingConfiguration { param($ErrorAction) Deny; throw [System.Management.Automation.CommandNotFoundException]::new('missing') }
function Get-CsTeamsMeetingPolicy { param($ErrorAction) Deny; 1..201 | ForEach-Object { [pscustomobject]@{ Identity = "Tag:P$_"; AllowMeetNow = $true; MeetingChatEnabledType = 'Enabled'; AllowMeetingReactions = [Nullable[bool]]$false; AllowWatermarkForCameraVideo = 1 } } }
`;
function runWorker(scenario, categories = all, tokens = { graphToken: "graph-secret", teamsToken: "teams-secret" }, exe = "powershell.exe") {
  return runJob(scenario, { ...tokens, tenant, upn: "operator@example.invalid", categories }, exe);
}
function runJob(scenario, job, exe = "powershell.exe", raw = false, connected = tenant) {
  const { TEAMS_WORKER_SCRIPT } = load();
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "teams-worker-")), "worker.ps1");
  fs.writeFileSync(file, "\uFEFF" + prelude + TEAMS_WORKER_SCRIPT, "utf8");
  const result = spawnSync(exe, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
    input: JSON.stringify(job),
    env: { ...process.env, TEAMS_TEST_SCENARIO: scenario, TEAMS_TEST_TENANT: connected }, encoding: "utf8", timeout: 120000 });
  fs.rmSync(path.dirname(file), { recursive: true, force: true });
  assert.ok(!result.stdout.includes("secret"), "tokens never appear in worker output");
  return raw ? result.stdout : JSON.parse(result.stdout.trim());
}

test("worker projects fields, enum names, statuses and limits, then disconnects", { skip: process.platform !== "win32" }, () => {
  const out = runWorker("success");
  assert.equal(out.connected && out.tenantMatch && out.accountMatch && out.disconnected, true);
  assert.equal(out.serviceTenant, "matched");
  assert.equal(out.stage, "complete");
  assert.equal(JSON.stringify(out).includes("drop-me"), false, "Get-CsTenant values other than the match are never output");
  const guest = out.responses["teams:guest-access:Get-CsTeamsGuestMessagingConfiguration"];
  assert.deepEqual(guest, { status: "captured", records: [{ AllowUserChat: true, AllowGiphy: null, GiphyRatingType: "Moderate" }], truncated: false });
  const external = out.responses["teams:external-access:Get-CsExternalAccessPolicy"].records;
  assert.equal(external[0].CommunicationWithExternalOrgs, "BlockAllExternalDomains", "verified enum is projected to its name");
  assert.equal("CommunicationWithExternalOrgs" in external[1], false, "a same-named enum of another type is omitted");
  assert.equal("CommunicationWithExternalOrgs" in external[2], false, "an integer is omitted, never mapped");
  assert.deepEqual(out.responses["teams:external-access:Get-CsTenantFederationConfiguration"], { status: "empty", records: [], truncated: false });
  assert.equal(out.responses["teams:messaging-policies:Get-CsTeamsMessagingPolicy"].status, "permission_denied");
  assert.equal(out.responses["teams:messaging-settings:Get-CsTeamsMessagingConfiguration"].status, "unsupported");
  const meeting = out.responses["teams:meeting-policies:Get-CsTeamsMeetingPolicy"];
  assert.equal(meeting.records.length, 200);
  // Meeting engagement and content protection: a value of another type is left out, only that field is lost.
  assert.deepEqual(meeting.records[0], { Identity: "Tag:P1", AllowMeetNow: true, MeetingChatEnabledType: "Enabled",
    AllowMeetingReactions: false });
  assert.equal(meeting.truncated, true);
});

test("worker reads the allowed and blocked domains and leaves out any other shape", { skip: process.platform !== "win32" }, () => {
  for (const [scenario, expected] of [
    ["domains-all", { AllowedDomains: "AllowAllKnownDomains", BlockedDomains: ["b.example", "c.example"] }],
    ["domains-list", { AllowedDomains: ["a.example"], BlockedDomains: [] }],
    ["domains-none", { AllowedDomains: [], BlockedDomains: [] }],
    ["domains-other", {}],
  ]) {
    const out = runWorker(scenario, ["teams:external-access"]);
    assert.deepEqual(out.responses["teams:external-access:Get-CsTenantFederationConfiguration"],
      { status: "captured", records: [{ AllowFederatedUsers: true, ...expected }], truncated: false }, scenario);
  }
});

test("worker stops before reads on tenant mismatch, connection failure or unsupported category", { skip: process.platform !== "win32" }, () => {
  const mismatch = runWorker("wrong-tenant");
  assert.deepEqual([mismatch.connected, mismatch.tenantMatch, mismatch.disconnected], [true, false, true]);
  assert.deepEqual(mismatch.responses, {});
  const failed = runWorker("connect-fails");
  assert.deepEqual([failed.connected, failed.disconnected, failed.failure], [false, false, "UnauthorizedAccessException"]);
  assert.deepEqual(failed.responses, {});
  const unsupported = runWorker("success", ["teams:unsupported"]);
  assert.equal(unsupported.stage, "runtime");
  assert.equal(unsupported.connected, false);
});

test("collector requires Teams service confirmation and at least one accepted configuration read", async () => {
  const { collectTeams } = load();
  const categories = ["teams:guest-access", "teams:messaging-settings"];
  const base = complete(categories);
  const keys = Object.keys(base.responses);
  const withStatuses = statuses => ({ ...base, responses: Object.fromEntries(keys.map((key, index) =>
    [key, { status: statuses[index % statuses.length], records: statuses[index % statuses.length] === "captured" ? [{}] : [],
      truncated: false }])) });
  let calls = 0;
  const run = output => collectTeams("g", "t", identity, categories, "2026-12-09T00:00:00.000Z", async () => (calls++, output));
  for (const [output, status] of [
    [{ ...base, serviceTenant: "mismatch" }, 403], [{ ...base, serviceTenant: "missing" }, 403],
    [{ ...base, serviceTenant: "permission_denied" }, 502], [{ ...base, serviceTenant: "retrieval_failed" }, 502],
    [{ ...base, serviceTenant: "not_attempted" }, 502], [{ ...base, serviceTenant: undefined }, 502],
    [withStatuses(["permission_denied"]), 502], [withStatuses(["retrieval_failed"]), 502],
    [withStatuses(["permission_denied", "unsupported", "retrieval_failed"]), 502],
  ]) {
    await assert.rejects(run(output), error => error.status === status, JSON.stringify(output.serviceTenant ?? output));
  }
  // Successful empty results and partial collection are accepted with their per-source statuses.
  const empty = await run(withStatuses(["empty"]));
  assert.ok(Object.values(empty.responses).every(value => value.status === "empty"));
  const partial = await run(withStatuses(["captured", "permission_denied"]));
  assert.deepEqual([...new Set(Object.values(partial.responses).map(value => value.status))].sort(), ["captured", "permission_denied"]);
  // Missing or reused tokens never reach the worker.
  calls = 0;
  for (const [g, t] of [["", "t"], ["g", ""], [undefined, "t"], ["same", "same"]]) {
    await assert.rejects(collectTeams(g, t, identity, categories, "x", async () => (calls++, base)), error => error.status === 400);
  }
  assert.equal(calls, 0);
});

test("worker connects only with the supplied tokens or, in interactive mode, to the approved tenant; no other sign-in path", () => {
  const { TEAMS_WORKER_SCRIPT, runTeamsWorker } = load((file, args, options, callback) => {
    seen = args; callback(null, "null"); return { stdin: { on() {}, end() {} } };
  });
  let seen;
  runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [] });
  assert.ok(["-NoProfile", "-NonInteractive", "-NoLogo"].every(flag => seen.includes(flag)));
  const connects = TEAMS_WORKER_SCRIPT.match(/Connect-MicrosoftTeams[^\n]*/g);
  assert.deepEqual(connects, ["Connect-MicrosoftTeams -TenantId ([string]$job.tenant) -DisableWAM -ErrorAction Stop)",
    "Connect-MicrosoftTeams -AccessTokens @($job.graphToken, $job.teamsToken) -ErrorAction Stop)"]);
  // DisableWAM appears only on the interactive connect line.
  assert.equal(TEAMS_WORKER_SCRIPT.match(/-DisableWAM/gi).length, 1);
  for (const forbidden of [/-Credential/i, /-UseDeviceAuthentication/i, /-AccountId/i, /Get-Credential/i,
    /-Identity\b/i, /-ManagedIdentity/i, /-Certificate/i, /Invoke-Expression|iex\b/i, /Set-Cs|New-Cs|Remove-Cs|Grant-Cs/]) {
    assert.equal(forbidden.test(TEAMS_WORKER_SCRIPT), false, String(forbidden));
  }
});

test("worker confirms the tenant through the Teams service before any read and rejects invalid token pairs",
  { skip: process.platform !== "win32" }, () => {
    for (const [scenario, serviceTenant] of [["service-mismatch", "mismatch"], ["service-denied", "permission_denied"],
      ["service-failed", "retrieval_failed"]]) {
      const out = runWorker(scenario);
      assert.deepEqual([out.connected, out.serviceTenant, out.stage, out.disconnected], [true, serviceTenant, "service", true], scenario);
      assert.deepEqual(out.responses, {}, scenario);
    }
    // All configuration reads denied: the worker reports them; the collector rejects (tested above).
    const denied = runWorker("all-denied");
    assert.equal(denied.serviceTenant, "matched");
    assert.ok(Object.values(denied.responses).every(value => value.status === "permission_denied"));
    for (const tokens of [{ graphToken: "same-secret", teamsToken: "same-secret" }, { graphToken: "", teamsToken: "teams-secret" },
      { teamsToken: "teams-secret" }]) {
      const out = runWorker("success", ["teams:messaging-settings"], tokens);
      assert.deepEqual([out.connected, out.serviceTenant, out.stage], [false, "not_attempted", "runtime"], JSON.stringify(Object.keys(tokens)));
    }
  });

test("worker reads only when the connected tenant and Get-CsTenant are the tenant of the verified connection, for any tenant",
  { skip: process.platform !== "win32" }, () => {
    const second = "aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa";
    const job = { graphToken: "graph-secret", teamsToken: "teams-secret", tenant: second, upn: "operator@example.invalid",
      categories: ["teams:guest-access"] };
    const own = runJob("success", job, undefined, undefined, second);
    assert.deepEqual([own.tenantMatch, own.serviceTenant, own.stage, own.disconnected], [true, "matched", "complete", true]);
    // The tokens lead to the first tenant: nothing is read.
    const first = runJob("success", job, undefined, undefined, tenant);
    assert.deepEqual([first.connected, first.tenantMatch, first.serviceTenant, first.disconnected], [true, false, "not_attempted", true]);
    assert.deepEqual(first.responses, {});
    // The module reports the second tenant, but the Teams service answers for another one.
    const service = runJob("service-mismatch", job, undefined, undefined, second);
    assert.deepEqual([service.tenantMatch, service.serviceTenant, service.stage, service.disconnected], [true, "mismatch", "service", true]);
    assert.deepEqual(service.responses, {});
  });

test("worker reports sanitized Teams connection failures without tokens, identifiers or URL paths",
  { skip: process.platform !== "win32" }, () => {
    const out = runWorker("connect-detailed");
    assert.deepEqual([out.connected, out.stage, out.failure], [false, "connect", "InvalidOperationException"]);
    assert.equal(out.error.type, "System.InvalidOperationException");
    assert.equal(out.error.innerType, "System.UnauthorizedAccessException");
    assert.deepEqual([...out.error.aadstsCodes], ["AADSTS700016"]);
    assert.equal(out.error.httpStatus, 401);
    assert.ok(out.error.message.length <= 300);
    for (const leaked of ["eyJ", "33333333-3333", "11111111-1111", "operator@example.invalid", "/path", "tenant=",
      "AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA"]) {
      assert.equal(JSON.stringify(out).includes(leaked), false, leaked);
    }
    assert.ok(out.error.message.includes("<token>") && out.error.message.includes("<guid>") && out.error.message.includes("<upn>"));
    assert.ok(out.error.message.includes("https://api.interfaces.records.teams.microsoft.com"));
    assert.equal("moduleVersion" in out, true);
  });

test("collector logs one allowlisted diagnostic line and worker-level failures carry no output", async () => {
  const loaded = load();
  const output = { connected: false, stage: "connect", failure: "HttpRequestException", moduleVersion: "8.1.0",
    error: { type: "T", httpStatus: 401, aadstsCodes: ["AADSTS700016"], message: "m", raw: "graph-secret" },
    responses: { x: { records: ["record-value"] } } };
  await assert.rejects(loaded.collectTeams("g", "t", identity, ["teams:messaging-settings"], "x", async () => output),
    error => error.status === 502);
  assert.equal(loaded.logs.length, 1);
  const entry = JSON.parse(loaded.logs[0].replace("[teams-worker] ", ""));
  assert.deepEqual([entry.stage, entry.connected, entry.failure, entry.moduleVersion, entry.error.httpStatus, [...entry.error.aadstsCodes]],
    ["connect", false, "HttpRequestException", "8.1.0", 401, ["AADSTS700016"]]);
  assert.equal(loaded.logs[0].includes("graph-secret") || loaded.logs[0].includes("record-value"), false);
  // Worker exit, timeout and unparseable output are classified; stdout content is never returned.
  for (const [error, stdout, kind] of [[Object.assign(new Error("x"), { code: 1 }), "partial secret text", "exit"],
    [Object.assign(new Error("x"), { killed: true }), "", "timeout"], [null, "Banner text {", "unparseable-output"]]) {
    const { runTeamsWorker } = load((_file, _args, _options, callback) => {
      setImmediate(() => callback(error, stdout)); return { stdin: { on() {}, end() {} } };
    });
    const result = await runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [] });
    assert.equal(result.workerError, kind);
    assert.equal(result.stdoutLength, stdout.length);
    assert.equal(JSON.stringify(result).includes("secret") || JSON.stringify(result).includes("Banner"), false);
  }
});

test("PowerShell 7 is required: without it the worker never starts and the collector fails clearly", async () => {
  let started = false;
  const loaded = load(() => { started = true; return { stdin: { on() {}, end() {} } }; }, { pwshInstalled: false });
  const result = await loaded.runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [] });
  assert.deepEqual([result.connected, result.workerError, started], [false, "runtime-unavailable", false]);
  await assert.rejects(loaded.collectTeams("g", "t", identity, ["teams:messaging-settings"], "x"),
    error => error.status === 503 && /PowerShell 7/.test(error.message));
  assert.equal(JSON.parse(loaded.logs[0].replace("[teams-worker] ", "")).workerError, "runtime-unavailable");
  // Windows PowerShell is never used as a fallback.
  assert.equal(/WindowsPowerShell\\v1\.0|powershell\.exe/i.test(loaded.teamsPowerShellPath()), false);
});

const LOCAL_PWSH = [path.join(process.env.ProgramFiles || "C:\\Program Files", "PowerShell", "7", "pwsh.exe"),
  path.join(process.env.LOCALAPPDATA || "", "Microsoft", "WindowsApps", "pwsh.exe")]
  .find(file => fs.existsSync(file) || Boolean(fs.lstatSync(file, { throwIfNoEntry: false })));
test("worker runs under PowerShell 7 when installed", { skip: !LOCAL_PWSH }, () => {
  const out = runWorker("success", ["teams:messaging-settings"], undefined, LOCAL_PWSH);
  assert.match(out.runtime, /^Core 7\./);
  assert.deepEqual([out.connected, out.serviceTenant, out.stage, out.disconnected], [true, "matched", "complete", true]);
  // Interactive connection-only job (stubbed sign-in) under the same PowerShell 7 runtime.
  const check = runJob("success", { mode: "interactive", tenant, upn: "operator@example.invalid", categories: ["teams:guest-access"],
    connectOnly: true }, LOCAL_PWSH);
  assert.deepEqual([check.connected, check.tenantMatch, check.accountMatch, check.serviceTenant, check.stage, check.disconnected],
    [true, true, true, "matched", "verified", true]);
  assert.deepEqual(check.responses, {});
});

test("PowerShell 7 is taken from the machine install first, then the Store alias, and must report a 7.x runtime", async () => {
  const launched = installed => new Promise(done => {
    const loaded = load((file, _args, _options, callback) => {
      done(file); callback(null, "null"); return { stdin: { on() {}, end() {} } };
    }, { installed });
    loaded.runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [] });
  });
  assert.equal(await launched([PWSH, ALIAS]), PWSH);
  assert.equal(await launched([ALIAS]), ALIAS);
  // A connected result from any runtime other than PowerShell 7 is refused before its data is used.
  const { collectTeams } = load();
  for (const runtime of ["Desktop 5.1.26100.9818", "Core 6.2.7", undefined, ""]) {
    await assert.rejects(collectTeams("g", "t", identity, ["teams:messaging-settings"], "x",
      async () => ({ ...complete(["teams:messaging-settings"]), runtime })), error => error.status === 503, String(runtime));
  }
});

// Native interactive sign-in (2026-12-14). Stubbed module only: no sign-in window opens and no tenant is contacted.
const approved = { tenant, operator, upn: "operator@example.invalid" };
const interactiveJob = (extra = {}) => ({ mode: "interactive", tenant, upn: "operator@example.invalid", categories: all,
  connectOnly: false, ...extra });

test("interactive worker signs in to the approved tenant, verifies account and tenant, reads and disconnects",
  { skip: process.platform !== "win32" }, () => {
    const out = runJob("success", interactiveJob());
    assert.deepEqual([out.connected, out.tenantMatch, out.accountMatch, out.serviceTenant, out.stage, out.disconnected],
      [true, true, true, "matched", "complete", true]);
    assert.equal(Object.keys(out.responses).length, 8);
    // Connection-only validation: verified, disconnected, and no configuration command ran.
    const check = runJob("success", interactiveJob({ connectOnly: true }));
    assert.deepEqual([check.connected, check.tenantMatch, check.accountMatch, check.serviceTenant, check.stage, check.disconnected],
      [true, true, true, "matched", "verified", true]);
    assert.deepEqual(check.responses, {});
    // Only a Boolean true stops before reads.
    assert.equal(runJob("success", interactiveJob({ connectOnly: ["x"] })).stage, "complete");
  });

test("interactive worker fails closed on account, tenant or service mismatch, missing identity and cancellation",
  { skip: process.platform !== "win32" }, () => {
    for (const [scenario, tenantMatch, accountMatch] of [["wrong-account", true, false], ["no-account", true, false],
      ["wrong-tenant", false, true]]) {
      for (const connectOnly of [false, true]) {
        const out = runJob(scenario, interactiveJob({ connectOnly }));
        assert.deepEqual([out.connected, out.tenantMatch, out.accountMatch, out.serviceTenant, out.disconnected],
          [true, tenantMatch, accountMatch, "not_attempted", true], `${scenario} ${connectOnly}`);
        assert.deepEqual(out.responses, {}, scenario);
      }
    }
    const service = runJob("service-mismatch", interactiveJob({ connectOnly: true }));
    assert.deepEqual([service.serviceTenant, service.stage, service.disconnected], ["mismatch", "service", true]);
    assert.deepEqual(service.responses, {});
    const cancelled = runJob("signin-cancelled", interactiveJob());
    assert.deepEqual([cancelled.connected, cancelled.stage, cancelled.failure, cancelled.disconnected],
      [false, "connect", "OperationCanceledException", false]);
    assert.deepEqual(cancelled.responses, {});
  });

test("interactive worker refuses tokens, a non-GUID tenant, a missing account and unknown modes before connecting",
  { skip: process.platform !== "win32" }, () => {
    for (const job of [interactiveJob({ graphToken: "graph-secret" }), interactiveJob({ teamsToken: "teams-secret" }),
      interactiveJob({ tenant: "contoso.onmicrosoft.com" }), interactiveJob({ upn: "" }), interactiveJob({ upn: undefined }),
      interactiveJob({ mode: "Interactive" }), interactiveJob({ mode: "device" }), interactiveJob({ mode: ["interactive"] })]) {
      const out = runJob("success", job);
      assert.deepEqual([out.connected, out.stage, out.serviceTenant], [false, "runtime", "not_attempted"], JSON.stringify(job.mode));
      assert.deepEqual(out.responses, {});
    }
  });

test("interactive collector sends no token, binds the approved identity and fails closed", async () => {
  const { collectTeamsInteractive } = load();
  let job;
  const result = await collectTeamsInteractive(approved, all, "2026-12-14T00:00:00.000Z", async received => (job = received, complete()));
  assert.equal(Object.keys(result.responses).length, 8);
  assert.deepEqual({ ...job, categories: [...job.categories] }, { mode: "interactive", tenant, upn: "operator@example.invalid",
    categories: all, connectOnly: false });
  const base = complete(["teams:messaging-settings"]);
  const run = output => collectTeamsInteractive(approved, ["teams:messaging-settings"], "x", async () => output);
  for (const [output, status, message] of [
    [{ connected: false, stage: "connect", failure: "OperationCanceledException" }, 502, /cancelled or did not complete/],
    [{ connected: false, workerError: "timeout" }, 502, /time limit/],
    [{ ...base, accountMatch: false }, 403, /approved account and tenant/],
    [{ ...base, tenantMatch: false }, 403, /approved account and tenant/],
    [{ ...base, serviceTenant: "mismatch" }, 403, /did not confirm the selected tenant/],
    [{ ...base, serviceTenant: "not_attempted" }, 502, /did not confirm/],
    [{ ...base, stage: "verified", responses: {} }, 502, /incomplete collection/],
    [{ ...base, responses: { "teams:messaging-settings:Get-CsTeamsMessagingConfiguration": { status: "permission_denied", records: [],
      truncated: false } } }, 502, /signed-in operator/],
    [{ ...base, runtime: "Desktop 5.1.26100.9818" }, 503, /PowerShell 7/],
  ]) {
    await assert.rejects(run(output), error => error.status === status && message.test(error.message), JSON.stringify(output).slice(0, 80));
  }
});

test("interactive connection check stops before configuration reads and logs no identity value", async () => {
  const loaded = load();
  let job;
  const verified = { ...complete(["teams:guest-access"]), stage: "verified", responses: {} };
  const result = await loaded.checkTeamsInteractiveConnection(approved, ["teams:guest-access"], async received => (job = received, verified));
  assert.deepEqual({ ...result }, { verified: true, disconnected: true });
  assert.equal(job.connectOnly, true);
  assert.equal("graphToken" in job || "teamsToken" in job, false);
  const entry = JSON.parse(loaded.logs[0].replace("[teams-worker] ", ""));
  assert.deepEqual([entry.mode, entry.connectOnly, entry.stage, entry.serviceTenant], ["interactive", true, "verified", "matched"]);
  assert.equal(loaded.logs[0].includes("operator@example.invalid") || loaded.logs[0].includes(tenant), false);
  // A worker that read configuration, or any identity or service failure, is refused.
  for (const [output, status] of [[complete(["teams:guest-access"]), 502], [{ ...verified, accountMatch: false }, 403],
    [{ ...verified, serviceTenant: "missing" }, 403], [{ connected: false }, 502], [{ ...verified, responses: undefined }, 502]]) {
    await assert.rejects(loaded.checkTeamsInteractiveConnection(approved, ["teams:guest-access"], async () => output),
      error => error.status === status, JSON.stringify(output).slice(0, 60));
  }
  await assert.rejects(loaded.checkTeamsInteractiveConnection(approved, ["teams:unsupported"], async () => verified),
    error => error.status === 400);
});

test("interactive worker gets the sign-in time limit and no token on stdin or the command line", async () => {
  const seen = [];
  const { runTeamsWorker, TEAMS_INTERACTIVE_TIMEOUT_MS } = load((file, args, options, callback) => {
    const stdin = { on() {}, end(value) { seen.push({ args, options, value }); callback(null, "null"); } };
    return { stdin };
  });
  await runTeamsWorker(interactiveJob({ connectOnly: true }));
  await runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [] });
  assert.equal(TEAMS_INTERACTIVE_TIMEOUT_MS, 240000);
  assert.deepEqual(seen.map(call => call.options.timeout), [240000, 120000]);
  assert.ok(["-NoProfile", "-NonInteractive", "-NoLogo"].every(flag => seen[0].args.includes(flag)));
  const sent = JSON.parse(seen[0].value);
  assert.equal("graphToken" in sent || "teamsToken" in sent, false);
  assert.equal(sent.mode, "interactive");
});

test("a Teams service refusal and the module's console line can neither corrupt nor imitate the worker result",
  { skip: process.platform !== "win32" }, () => {
    const marker = "0123456789abcdef0123456789abcdef";
    const exe = LOCAL_PWSH ?? "powershell.exe";
    const job = { graphToken: "graph-secret", teamsToken: "teams-secret", tenant, upn: "operator@example.invalid", categories: all };
    const refused = runJob("service-refused", { ...job, marker }, exe, true).trim();
    assert.ok(refused.startsWith(marker) && refused.endsWith(marker) && !refused.includes("Correlation"), "console text is discarded");
    const out = JSON.parse(refused.slice(marker.length, -marker.length));
    assert.deepEqual([out.connected, out.tenantMatch, out.accountMatch, out.serviceTenant, out.stage, out.disconnected],
      [true, true, true, "permission_denied", "service", true]);
    assert.deepEqual(out.responses, {});
    assert.equal(typeof out.serviceError.message, "string");
    // Without a marker the result is still the only output, so an older caller sees parseable JSON.
    assert.equal(JSON.parse(runJob("service-refused", job, exe, true).trim()).serviceTenant, "permission_denied");
    // A request the Teams service did not authenticate is a failure to retrieve, never an authorization refusal.
    const statuses = scenario => runJob(scenario, job, exe);
    assert.deepEqual([statuses("service-401").serviceTenant, statuses("service-401").serviceError.httpStatus], ["retrieval_failed", 401]);
    assert.deepEqual([statuses("service-403").serviceTenant, statuses("service-403").serviceError.httpStatus], ["permission_denied", 403]);
    // A caller cannot choose the marker the worker writes.
    assert.ok(!runJob("success", { ...job, marker: "ZZ" }, exe, true).includes("ZZ"));
  });

function marked(stdout, { seen } = {}) {
  return load((_file, _args, _options, callback) => ({ stdin: { on() {}, end(value) {
    const { marker } = JSON.parse(value);
    seen?.push(marker);
    setImmediate(() => callback(null, stdout(marker)));
  } } })).runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [] });
}

test("worker output is accepted only as one result between this run's own marker", async () => {
  const body = JSON.stringify({ connected: true, stage: "service" });
  const markers = [];
  const parsed = await marked(marker => `Correlation id for this request : abc\r\n${marker}${body}${marker}\r\n`, { seen: markers });
  assert.deepEqual([parsed.connected, parsed.stage, parsed.strayOutputLength], [true, "service", "Correlation id for this request : abc".length]);
  assert.match(markers[0], /^[0-9a-f]{32}$/);
  assert.equal((await marked(marker => marker + body + marker)).strayOutputLength, undefined);
  for (const stdout of [() => body, marker => `${marker}${body}`, marker => `${marker}${body}${marker}${marker}${body}${marker}`,
    marker => `${marker}not json${marker}`, marker => `${marker}[1]${marker}`, () => body.replace("connected", "x") + body]) {
    const result = await marked(stdout);
    assert.deepEqual([result.connected, result.workerError], [false, "unparseable-output"]);
  }
  // Another run's marker, even a correct-looking result, is not accepted.
  assert.equal((await marked(() => `${"a".repeat(32)}${body}${"a".repeat(32)}`)).workerError, "unparseable-output");
  // The marker is the server's own; a caller-supplied one is replaced.
  let sent;
  await load((_file, _args, _options, callback) => ({ stdin: { on() {}, end(value) { sent = JSON.parse(value); callback(null, ""); } } }))
    .runTeamsWorker({ graphToken: "g", teamsToken: "t", tenant, upn: "u@example.invalid", categories: [], marker: "b".repeat(32) });
  assert.notEqual(sent.marker, "b".repeat(32));
});

test("Stage C reports a Teams denial only for the service's own refusal with confirmed cleanup", async () => {
  const { collectTeams } = load();
  const selected = ["teams:messaging-settings"];
  const refusal = { connected: true, tenantMatch: true, accountMatch: true, serviceTenant: "permission_denied", disconnected: true,
    stage: "service", runtime: "Core 7.7.0", responses: {} };
  const run = (output, requireCleanup) => collectTeams("g", "t", identity, selected, "x", async () => output, undefined, () => {}, requireCleanup);
  await assert.rejects(run(refusal, true), error => error.status === 403 && error.denied === true
    && /do not have access to Microsoft Teams/.test(error.message));
  // Stage B and every other outcome keep the generic failure and are never a denial.
  const notDenied = [[refusal, false, 502], [{ ...refusal, disconnected: false }, true, 502], [{ ...refusal, stage: "read" }, true, 502],
    [{ ...refusal, responses: { x: { status: "captured", records: [], truncated: false } } }, true, 502],
    [{ ...refusal, serviceTenant: "retrieval_failed" }, true, 502], [{ ...refusal, serviceTenant: "mismatch" }, true, 403],
    [{ ...refusal, tenantMatch: false }, true, 403], [{ ...refusal, accountMatch: false }, true, 403],
    [{ ...refusal, runtime: "Desktop 5.1" }, true, 503], [{ connected: false, workerError: "unparseable-output" }, true, 502],
    [{ connected: false, workerError: "exit", exitCode: 1 }, true, 502]];
  for (const [output, requireCleanup, status] of notDenied) {
    await assert.rejects(run(output, requireCleanup), error => error.status === status && !error.denied, JSON.stringify(output).slice(0, 90));
  }
});

test("the Teams connection check runs no configuration command and reports only a confirmed refusal", async () => {
  const { checkTeamsAccess, TEAMS_CATEGORIES } = load();
  const base = { connected: true, tenantMatch: true, accountMatch: true, serviceTenant: "matched", disconnected: true,
    stage: "verified", runtime: "Core 7.7.0", responses: {} };
  const refusal = { ...base, serviceTenant: "permission_denied", stage: "service" };
  let job;
  const check = (output, tokens = ["g", "t"]) => checkTeamsAccess(...tokens, identity, async received => (job = received, output));
  assert.equal(await check(base), "verified");
  assert.equal(job.connectOnly, true);
  assert.deepEqual([...job.categories], [...TEAMS_CATEGORIES]);
  assert.equal(await check(refusal), "denied");
  const failures = [[{ ...base, stage: "complete", responses: { x: {} } }, 502], [{ ...base, disconnected: false }, 502],
    [{ ...base, serviceTenant: "retrieval_failed", stage: "service" }, 502], [{ ...base, tenantMatch: false }, 403],
    [{ ...refusal, disconnected: false }, 502], [{ connected: false, workerError: "unparseable-output" }, 502], [null, 502]];
  for (const [output, status] of failures) {
    await assert.rejects(check(output), error => error.status === status && !error.denied, JSON.stringify(output)?.slice(0, 90));
  }
  for (const tokens of [["", "t"], ["g", ""], ["same", "same"]]) {
    await assert.rejects(check(base, tokens), error => error.status === 400);
  }
});
