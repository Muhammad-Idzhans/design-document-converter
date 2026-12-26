import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import ts from "typescript";
import { spawnSync } from "node:child_process";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);

// Synthetic unsigned tokens and stubbed PnP commands only; nothing here contacts Microsoft or SharePoint.
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const host = "contoso-admin.sharepoint.com";
const upn = "operator@example.invalid";
const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", SHAREPOINT_ACCESS_DIAGNOSTIC: "1",
  EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: upn,
  NEXT_PUBLIC_AZURE_CLIENT_ID: client, SHAREPOINT_PROBE_ADMIN_HOST: host, NEXTAUTH_SECRET: "session" };
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;

function load({ overrides = {}, platform = "win32", execFile, pwsh = "C:\\pwsh.exe" } = {}) {
  const logs = [];
  const started = [];
  const context = { exports: {}, Buffer, Date, process: { env: { ...env, ...overrides }, platform },
    console: { warn: line => logs.push(line) },
    require: name => name === "node:child_process"
      ? { execFile: execFile ?? ((...args) => { started.push(args); throw new Error("no worker expected"); }) }
      : name === "../teams/collector" ? { teamsPowerShellPath: () => pwsh } : require(name) };
  vm.runInNewContext(compile("../app/api/m365/sharepoint/diagnostic.ts"), context);
  return Object.assign(context.exports, { logs, started });
}
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const claims = { tid: tenant, oid: operator, appid: client, idtyp: "user", iss: `https://sts.windows.net/${tenant}/`, ver: "1.0",
  exp: Math.floor(Date.now() / 1000) + 600, upn, aud: `https://${host}`, scp: "AllSites.Read" };
const token = (extra = {}, header = { alg: "RS256" }) => `${b64(header)}.${b64({ ...claims, ...extra })}.signature`;

test("AllSites.Read token is accepted only for the approved operator, tenant, client, admin host and read scope", () => {
  const { verifySharePointToken } = load();
  const { diagnostics, identity } = verifySharePointToken(token(), host, tenant.toUpperCase(), operator);
  assert.deepEqual({ ...identity }, { tenant, operator, upn, adminUrl: `https://${host}` });
  assert.equal(diagnostics.stage, "claims");
  assert.deepEqual([diagnostics.claims.audienceForm, [...diagnostics.claims.toleratedUnexpectedScopes],
    [...diagnostics.claims.unapprovedScopes], [...diagnostics.claims.nonReadOnlyScopes]], ["admin-host", [], [], []]);
  assert.equal(Object.values(diagnostics.checks).every(Boolean), true);
  // The SharePoint Online application ID is the other documented v1.0 audience form; host and tenant stay bound.
  const appId = verifySharePointToken(token({ aud: "00000003-0000-0ff1-ce00-000000000000" }), host, tenant, operator);
  assert.deepEqual([appId.diagnostics.stage, appId.diagnostics.claims.audienceForm, appId.diagnostics.checks.audienceAccepted],
    ["claims", "sharepoint-app-id", true]);
  assert.deepEqual({ ...appId.identity }, { tenant, operator, upn, adminUrl: `https://${host}` });
});

const appIdAudience = "00000003-0000-0ff1-ce00-000000000000";
const graphGrants = ["DeviceManagementApps.Read.All", "DeviceManagementConfiguration.Read.All", "Domain.Read.All",
  "Group.ReadBasic.All", "Organization.Read.All", "Policy.Read.All", "Sites.Read.All", "User.Read", "User.Read.All"];

test("Option 1: AllSites.Read is required; the nine approved Graph names are tolerated, optional and exact", () => {
  const { verifySharePointToken, TOLERATED_GRAPH_SCOPES } = load();
  assert.deepEqual([...TOLERATED_GRAPH_SCOPES].sort(), [...graphGrants].sort());
  const verify = scp => verifySharePointToken(token({ aud: appIdAudience, scp }), host, tenant, operator);
  // AllSites.Read alone, and with every one of the 511 non-empty subsets of the nine tolerated names (any order).
  for (let mask = 0; mask < 1 << graphGrants.length; mask++) {
    const subset = graphGrants.filter((_, bit) => mask & (1 << bit));
    const ordered = mask % 2 ? [...subset, "AllSites.Read"] : ["AllSites.Read", ...subset];
    const { diagnostics, identity } = verify(ordered.join(" "));
    assert.equal(diagnostics.stage, "claims", ordered.join(" "));
    assert.deepEqual({ ...identity }, { tenant, operator, upn, adminUrl: `https://${host}` });
    assert.deepEqual([[...diagnostics.claims.toleratedUnexpectedScopes].sort(), [...diagnostics.claims.unapprovedScopes]],
      [[...subset].sort(), []]);
  }
  // The exact token shape observed on 2026-12-14 (v1.0, SharePoint application ID audience) is now accepted.
  const observed = verify(["AllSites.Read", ...graphGrants].join(" "));
  assert.equal(Object.values(observed.diagnostics.checks).every(Boolean), true);
  assert.deepEqual([observed.diagnostics.claims.audienceForm, [...observed.diagnostics.claims.nonReadOnlyScopes]],
    ["sharepoint-app-id", []]);
  // Missing AllSites.Read: rejected, with or without the tolerated names.
  for (const scp of [graphGrants.join(" "), "User.Read", "Sites.Read.All", "MyFiles.Read", "AllSites.Read.All", "allsites.read"]) {
    const { diagnostics, identity } = verify(scp);
    assert.deepEqual([identity, diagnostics.stage, diagnostics.checks.readScopePresent], [null, "token-claims", false], scp);
  }
  // Exchange.Manage, AllSites.FullControl and any other unapproved scope: rejected, even when it looks read-only, and
  // even alongside every tolerated name. No Read pattern substitutes for the exact list.
  for (const extra of ["Exchange.Manage", "AllSites.FullControl", "AllSites.Write", "AllSites.Manage", "Sites.ReadWrite.All",
    "Sites.FullControl.All", "User.ReadWrite.All", "Mail.Read", "Directory.Read.All", "MyFiles.Read", "TermStore.Read.All",
    "Sites.Selected", "user.read", "User.Read.All.Extra", "user_impersonation"]) {
    for (const scp of [`AllSites.Read ${extra}`, ["AllSites.Read", ...graphGrants, extra].join(" ")]) {
      const { diagnostics, identity } = verify(scp);
      assert.deepEqual([identity, diagnostics.stage, diagnostics.checks.scopesWithinApproved, [...diagnostics.claims.unapprovedScopes]],
        [null, "token-claims", false, [extra]], scp);
    }
  }
  // Tenant, operator, client, audience, UPN and admin host restrictions still apply with the tolerated names present.
  const other = "44444444-4444-4444-4444-444444444444";
  const scp = ["AllSites.Read", ...graphGrants].join(" ");
  for (const [name, args, stage, check] of [
    ["other tenant", [token({ aud: appIdAudience, scp, tid: other }), host, tenant, operator], "token-claims", "tenantMatches"],
    ["other operator", [token({ aud: appIdAudience, scp, oid: other }), host, tenant, operator], "token-claims", "operatorMatches"],
    ["other client", [token({ aud: appIdAudience, scp, appid: other }), host, tenant, operator], "token-claims", "clientMatches"],
    ["Graph audience", [token({ aud: "00000003-0000-0000-c000-000000000000", scp }), host, tenant, operator], "token-claims",
      "audienceAccepted"],
    ["other host audience", [token({ aud: "https://fabrikam-admin.sharepoint.com", scp }), host, tenant, operator], "token-claims",
      "audienceAccepted"],
    ["other UPN", [token({ aud: appIdAudience, scp, upn: "other@example.invalid" }), host, tenant, operator], "token-claims",
      "upnMatchesApproved"],
    ["other admin host", [token({ aud: appIdAudience, scp }), "fabrikam-admin.sharepoint.com", tenant, operator],
      "request-binding", "adminHostApproved"],
    ["selected tenant", [token({ aud: appIdAudience, scp }), host, other, operator], "request-binding", "selectedTenantApproved"],
    ["selected operator", [token({ aud: appIdAudience, scp }), host, tenant, other], "request-binding", "selectedOperatorApproved"],
  ]) {
    const { diagnostics, identity } = verifySharePointToken(...args);
    assert.deepEqual([identity, diagnostics.stage, diagnostics.checks[check]], [null, stage, false], name);
  }
});

test("read-only classification: a second, independent check alongside the exact allowlist", () => {
  const { verifySharePointToken } = load();
  for (const scope of ["AllSites.Write", "AllSites.Manage", "AllSites.FullControl", "Sites.ReadWrite.All", "Sites.Manage.All",
    "Sites.FullControl.All", "Exchange.Manage", "Mail.Send", "Sites.Selected", "Channel.Delete.All", "Sites.Search.All",
    "DeviceManagementApps.ReadWrite.All", "user_impersonation", "AllSites.Read.Write", "Read", ".Read"]) {
    const { diagnostics, identity } = verifySharePointToken(token({ scp: `AllSites.Read ${scope}` }), host, tenant, operator);
    assert.equal(identity, null, scope);
    assert.deepEqual([diagnostics.checks.allScopesReadOnly, diagnostics.checks.scopesWithinApproved,
      [...diagnostics.claims.nonReadOnlyScopes]], [false, false, [scope]], scope);
  }
});

test("AllSites.Read token fails closed for identity, audience, scope, expiry and request mismatches", () => {
  const { verifySharePointToken } = load();
  const other = "44444444-4444-4444-4444-444444444444";
  for (const [name, args, stage, check] of [
    ["other tenant", [token({ tid: other }), host, tenant, operator], "token-claims", "tenantMatches"],
    ["other operator", [token({ oid: other }), host, tenant, operator], "token-claims", "operatorMatches"],
    ["other client", [token({ appid: other }), host, tenant, operator], "token-claims", "clientMatches"],
    ["Teams client", [token({ appid: undefined, azp: other }), host, tenant, operator], "token-claims", "clientMatches"],
    ["Graph application ID audience", [token({ aud: "00000003-0000-0000-c000-000000000000" }), host, tenant, operator],
      "token-claims", "audienceAccepted"],
    ["SharePoint application ID with a suffix", [token({ aud: "00000003-0000-0ff1-ce00-000000000000/contoso-admin.sharepoint.com" }),
      host, tenant, operator], "token-claims", "audienceAccepted"],
    ["root site audience", [token({ aud: "https://contoso.sharepoint.com" }), host, tenant, operator], "token-claims",
      "audienceAccepted"],
    ["Graph audience", [token({ aud: "https://graph.microsoft.com" }), host, tenant, operator], "token-claims",
      "audienceAccepted"],
    ["missing read scope", [token({ scp: "MyFiles.Read" }), host, tenant, operator], "token-claims", "readScopePresent"],
    ["full control", [token({ scp: "AllSites.Read AllSites.FullControl" }), host, tenant, operator], "token-claims",
      "allScopesReadOnly"],
    ["write", [token({ scp: "AllSites.Read AllSites.Write" }), host, tenant, operator], "token-claims", "allScopesReadOnly"],
    ["unexpected read scope", [token({ scp: "AllSites.Read MyFiles.Read" }), host, tenant, operator], "token-claims",
      "scopesWithinApproved"],
    ["other UPN", [token({ upn: "other@example.invalid" }), host, tenant, operator], "token-claims", "upnMatchesApproved"],
    ["expired", [token({ exp: Math.floor(Date.now() / 1000) - 1 }), host, tenant, operator], "token-claims", "unexpired"],
    ["app-only", [token({ idtyp: "app" }), host, tenant, operator], "token-claims", "userToken"],
    ["other issuer", [token({ iss: `https://sts.windows.net/${other}/` }), host, tenant, operator], "token-claims", "issuerValid"],
    ["alg none", [token({}, { alg: "none" }), host, tenant, operator], "token-format", "tokenDecoded"],
    ["malformed", ["not-a-jwt", host, tenant, operator], "token-format", "tokenDecoded"],
    ["oversized", ["a".repeat(16001), host, tenant, operator], "token-format", "tokenDecoded"],
    ["other admin host", [token(), "fabrikam-admin.sharepoint.com", tenant, operator], "request-binding", "adminHostApproved"],
    ["selected tenant", [token(), host, other, operator], "request-binding", "selectedTenantApproved"],
    ["selected operator", [token(), host, tenant, null], "request-binding", "selectedOperatorApproved"],
  ]) {
    const { diagnostics, identity } = verifySharePointToken(...args);
    assert.equal(identity, null, name);
    assert.deepEqual([diagnostics.stage, diagnostics.checks[check]], [stage, false], name);
  }
  const full = verifySharePointToken(token({ scp: "AllSites.Read AllSites.FullControl" }), host, tenant, operator);
  assert.deepEqual([...full.diagnostics.claims.nonReadOnlyScopes], ["AllSites.FullControl"]);
});

test("the diagnostic is refused outside the approved local runtime or without the approved settings", () => {
  for (const [overrides, platform, check] of [
    [{ SHAREPOINT_ACCESS_DIAGNOSTIC: "" }, "win32", "diagnosticEnabled"],
    [{ SHAREPOINT_ACCESS_DIAGNOSTIC: "true" }, "win32", "diagnosticEnabled"],
    [{}, "linux", "diagnosticEnabled"],
    [{ NODE_ENV: "production" }, "win32", "diagnosticEnabled"],
    [{ NEXTAUTH_URL: "http://localhost:3001" }, "win32", "diagnosticEnabled"],
    [{ SHAREPOINT_PROBE_ADMIN_HOST: "" }, "win32", "approvedAdminHostConfigured"],
    [{ SHAREPOINT_PROBE_ADMIN_HOST: "contoso.sharepoint.com" }, "win32", "approvedAdminHostConfigured"],
    [{ SHAREPOINT_PROBE_ADMIN_HOST: "https://contoso-admin.sharepoint.com" }, "win32", "approvedAdminHostConfigured"],
    [{ EXCHANGE_PROBE_OPERATOR_UPN: "" }, "win32", "approvedIdentityConfigured"],
    [{ NEXT_PUBLIC_AZURE_CLIENT_ID: "not-a-guid" }, "win32", "approvedIdentityConfigured"],
  ]) {
    const { verifySharePointToken } = load({ overrides, platform });
    const { diagnostics, identity } = verifySharePointToken(token(), host, tenant, operator);
    assert.equal(identity, null, JSON.stringify(overrides));
    assert.deepEqual([diagnostics.stage, diagnostics.checks[check]], ["server-config", false], JSON.stringify(overrides));
  }
});

const workerOutput = () => ({ stage: "complete", runtime: "Core 7.7.1", moduleVersion: "3.1.0", connected: true,
  serviceUser: "matched", serviceUserFailure: null, deletedLimitParameter: "number", disconnected: true, failure: null,
  leaked: "drop-me", reads: {
    tenant: { status: "succeeded", count: 1, moreThanSample: false, failure: null, properties: {
      SharingCapability: { present: 1, null: 0, missing: 0, value: "drop-me",
        types: ["Microsoft.Online.SharePoint.TenantManagement.SharingCapabilities", "drop me"] },
      Unlisted: { present: 1, null: 0, missing: 0, types: ["System.String"] } } },
    rootSite: { status: "failed", count: 0, moreThanSample: false, properties: {},
      failure: { class: "access_denied", httpStatus: 403, types: ["Microsoft.SharePoint.Client.ServerUnauthorizedAccessException"],
        message: "drop-me https://contoso.sharepoint.com" } },
    unlistedRead: { status: "succeeded", count: 1 } } });

test("worker output is rebuilt from allowlisted names and shapes only", () => {
  const { sanitizeSharePointResult } = load();
  const summary = sanitizeSharePointResult(workerOutput());
  const text = JSON.stringify(summary);
  for (const leak of ["drop-me", "drop me", "Unlisted", "unlistedRead", "leaked", "contoso", "message"]) {
    assert.equal(text.includes(leak), false, leak);
  }
  assert.deepEqual(Object.keys(summary.reads), ["tenant", "rootSite", "deletedSites", "idleSignOut"]);
  assert.deepEqual([...summary.reads.tenant.properties.SharingCapability.types],
    ["Microsoft.Online.SharePoint.TenantManagement.SharingCapabilities", "other"]);
  assert.deepEqual({ ...summary.reads.rootSite.failure, types: [...summary.reads.rootSite.failure.types] },
    { class: "access_denied", httpStatus: 403, types: ["Microsoft.SharePoint.Client.ServerUnauthorizedAccessException"] });
  assert.equal(summary.reads.deletedSites.status, "not_attempted");
  assert.deepEqual([summary.stage, summary.serviceUser, summary.runtime], ["complete", "matched", "Core 7.7.1"]);
  const junk = sanitizeSharePointResult({ stage: "drop-me", runtime: "Core 7.7.1; drop-me", serviceUser: "drop-me",
    workerError: "drop-me", exitCode: "1" });
  assert.deepEqual([junk.stage, junk.runtime, junk.serviceUser, junk.workerError, junk.exitCode], [null, null, null, null, null]);
});

test("runner uses PowerShell 7 with a reduced environment, the token on stdin only, a time limit and PnP telemetry off", async () => {
  const calls = [];
  const execFile = (file, args, options, callback) => {
    const call = { file, args, options, stdin: "" };
    calls.push(call);
    setImmediate(() => callback(null, JSON.stringify(workerOutput())));
    return { stdin: { on() {}, end(data) { call.stdin = data; } } };
  };
  const loaded = load({ execFile });
  const job = { token: "sp-secret", adminUrl: `https://${host}`, upn };
  await loaded.runSharePointWorker(job);
  const [call] = calls;
  assert.equal(call.file, "C:\\pwsh.exe");
  assert.equal(call.args.join(" ").includes("sp-secret"), false, "the token is never on the command line");
  assert.deepEqual(JSON.parse(call.stdin), job);
  assert.equal(call.options.timeout, 120000);
  assert.equal(call.options.windowsHide, true);
  assert.deepEqual([call.options.env.PNPPOWERSHELL_UPDATECHECK, call.options.env.PNPPOWERSHELL_DISABLETELEMETRY,
    call.options.env.POWERSHELL_TELEMETRY_OPTOUT], ["Off", "true", "1"]);
  for (const key of ["NEXTAUTH_SECRET", "EXCHANGE_PROBE_OPERATOR_UPN", "SHAREPOINT_PROBE_ADMIN_HOST"]) {
    assert.equal(key in call.options.env, false, key);
  }
  const missing = load({ pwsh: null });
  assert.deepEqual({ ...await missing.runSharePointWorker(job) }, { workerError: "runtime-unavailable" });
  const summary = await loaded.runSharePointAccessDiagnostic({ tenant, operator, upn, adminUrl: `https://${host}` }, "sp-secret");
  assert.equal(summary.stage, "complete");
  assert.equal(loaded.logs.length, 1);
  for (const value of ["sp-secret", tenant, operator, upn, host, "drop-me"]) assert.equal(loaded.logs[0].includes(value), false, value);
});

function route({ overrides = {}, session = { sub: "owner" }, execFile } = {}) {
  const diagnostic = load({ overrides, execFile: execFile ?? ((file, args, options, callback) => {
    setImmediate(() => callback(null, JSON.stringify(workerOutput())));
    return { stdin: { on() {}, end() {} } };
  }) });
  const logs = [];
  const context = { exports: {}, Response, URL, process: { env: { ...env, ...overrides } }, console: { warn: line => logs.push(line) },
    require: name => name === "next-auth/jwt" ? { getToken: async () => session } : name === "../diagnostic" ? diagnostic : {} };
  vm.runInNewContext(compile("../app/api/m365/sharepoint/access-diagnostic/route.ts"), context);
  return { post: context.exports.POST, logs, diagnostic };
}
const post = (body, headers = {}) => new Request("http://localhost:3000/api/m365/sharepoint/access-diagnostic", {
  method: "POST", body: JSON.stringify(body), headers: { "content-type": "application/json", origin: "http://localhost:3000",
    "sec-fetch-site": "same-origin", "x-sharepoint-selected-tenant": tenant, "x-sharepoint-selected-operator": operator, ...headers } });

test("route: off by default, session and same-origin required, sanitized results, never the token", async () => {
  assert.equal((await route({ overrides: { SHAREPOINT_ACCESS_DIAGNOSTIC: undefined } }).post(post({ token: token(), adminHost: host })))
    .status, 404);
  assert.equal((await route().post(post({ token: token(), adminHost: host }, { "sec-fetch-site": "cross-site" }))).status, 403);
  assert.equal((await route().post(post({ token: token(), adminHost: host }, { authorization: "Bearer x" }))).status, 403);
  assert.equal((await route({ session: null }).post(post({ token: token(), adminHost: host }))).status, 401);
  assert.equal((await route().post(post({ token: token(), adminHost: host, extra: 1 }))).status, 400);
  // Rejected token: sanitized auth result, no PowerShell.
  let started = 0;
  const rejected = route({ execFile: () => { started++; throw new Error("no worker expected"); } });
  const denied = await rejected.post(post({ token: token({ scp: "AllSites.Read AllSites.FullControl" }), adminHost: host }));
  assert.equal(denied.status, 403);
  const deniedBody = await denied.json();
  assert.deepEqual([deniedBody.auth.outcome, deniedBody.auth.stage, deniedBody.auth.powerShellReached],
    ["rejected", "token-claims", false]);
  assert.equal(started, 0);
  // Verified token: the worker runs once and only sanitized results are returned and logged.
  const ok = route();
  const secret = token();
  const response = await ok.post(post({ token: secret, adminHost: host }));
  assert.equal(response.status, 200);
  const body = await response.json();
  assert.deepEqual([body.auth.outcome, body.auth.stage, body.auth.powerShellReached, body.worker.stage],
    ["verified", "claims", true, "complete"]);
  const text = JSON.stringify(body) + ok.logs.join("\n") + ok.diagnostic.logs.join("\n");
  for (const value of [secret, tenant, operator, upn, host, client, "drop-me"]) assert.equal(text.includes(value), false, value);
  assert.equal(ok.logs.filter(line => line.startsWith("[sharepoint-auth] ")).length, 1);
  assert.equal(ok.diagnostic.logs.filter(line => line.startsWith("[sharepoint-worker] ")).length, 1);
});

// Runs the real static worker script under PowerShell 7 with every PnP command stubbed. The stubs live in a dynamic
// module named PnP.PowerShell so that the worker's visible-command allowlist check runs against them (2026-12-15).
const prelude = String.raw`
$pnpStub = New-Module -Name PnP.PowerShell -ScriptBlock {
$Scenario = $env:SP_TEST_SCENARIO
$script:spConnected = $false
function Connect-PnPOnline { param($Url, $AccessToken, $ErrorAction)
    if ($Scenario -eq 'connect-fails') { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 401 (Unauthorized). sp-secret https://contoso-admin.sharepoint.com operator@example.invalid') }
    if ($AccessToken -cne 'sp-secret' -or $Url -cne 'https://contoso-admin.sharepoint.com') { throw 'stub expects the job token and admin URL' }
    $script:spConnected = $true }
function Disconnect-PnPOnline { param($ErrorAction) if (-not $script:spConnected) { throw 'not connected' } }
if ($Scenario -eq 'extra-command') { function Set-PnPBrowserIdleSignout { param($Enabled) throw 'must never be available' } }
function Invoke-PnPSPRestMethod { param($Method, $Url, $ErrorAction)
    if ($Method -cne 'Get') { throw 'the identity read must be an explicit GET' }
    if ($Url -cne '/_api/web/currentuser?$select=UserPrincipalName') { throw 'unexpected REST call' }
    if ($Scenario -eq 'user-denied') { throw 'Access denied. You do not have permission to perform this action or access this resource. drop-me' }
    [pscustomobject]@{ UserPrincipalName = $(if ($Scenario -eq 'identity-mismatch') { 'other@example.invalid' } else { 'Operator@Example.invalid' }) } }
function Deny { if ($Scenario -eq 'reads-denied') { throw 'The remote server returned an error: (403) Forbidden. drop-me' } }
function Get-PnPTenant { param($ErrorAction) Deny
    [pscustomobject]@{ SharingCapability = [System.DayOfWeek]::Monday; OneDriveSharingCapability = 'drop-me'; IPAddressEnforcement = $false; IPAddressAllowList = ''; LegacyAuthProtocolsEnabled = $true; Secret = 'drop-me' } }
function Get-PnPTenantSite { param($Identity, $Filter, $ErrorAction, [switch]$IncludeOneDriveSites) Deny
    # Without -Identity PnP pages through every site: the worker must only ever read the one known root site.
    if ($null -eq $Identity -or $Identity -cne 'https://contoso.sharepoint.com' -or $null -ne $Filter -or $IncludeOneDriveSites) { throw 'unbounded or unexpected site read' }
    [pscustomobject]@{ Url = $Identity; Title = 'drop-me'; Template = 'SITEPAGEPUBLISHING#0'; Owner = $null; StorageUsageCurrent = [int64]5; GroupId = [guid]::Empty } }
if ($Scenario -eq 'deleted-no-limit') {
    function Get-PnPTenantDeletedSite { param([switch]$IncludePersonalSite, $ErrorAction) throw 'must not be called without a numeric limit' }
} else {
    function Get-PnPTenantDeletedSite { param([uint32]$Limit = 200, [switch]$IncludePersonalSite, [switch]$IncludeOnlyPersonalSite, $ErrorAction) Deny
        if ($IncludePersonalSite -or $IncludeOnlyPersonalSite) { throw 'personal sites must not be requested' }
        if ($Limit -ne 6) { throw 'expected -Limit 6' }
        1..2 | ForEach-Object { [pscustomobject]@{ Url = "https://contoso.sharepoint.com/sites/drop-me-deleted-$_"; DeletionTime = [datetime]::UtcNow } } }
}
function Get-PnPBrowserIdleSignout { param($ErrorAction) Deny; [pscustomobject]@{ Enabled = $false; WarnAfter = [timespan]::Zero; SignOutAfter = [timespan]::Zero } }
Export-ModuleMember -Function '*-PnP*'
}
Microsoft.PowerShell.Core\Import-Module $pnpStub
function Import-Module { param($Name, $RequiredVersion, $Cmdlet, $ErrorAction)
    if ($Name -cne 'PnP.PowerShell' -or $RequiredVersion -cne '3.5.0') { throw 'expected the pinned PnP.PowerShell version' }
    $expected = 'Connect-PnPOnline,Disconnect-PnPOnline,Get-PnPBrowserIdleSignout,Get-PnPTenant,Get-PnPTenantDeletedSite,Get-PnPTenantSite,Invoke-PnPSPRestMethod'
    if (((@($Cmdlet) | Sort-Object) -join ',') -cne $expected) { throw 'expected the fixed PnP command allowlist' } }
function Get-Module { param([Parameter(ValueFromRemainingArguments)]$rest) [pscustomobject]@{ Version = [version]'3.5.0' } }
`;
const LOCAL_PWSH = [path.join(process.env.ProgramFiles || "C:\\Program Files", "PowerShell", "7", "pwsh.exe"),
  path.join(process.env.LOCALAPPDATA || "", "Microsoft", "WindowsApps", "pwsh.exe")]
  .find(file => fs.existsSync(file) || Boolean(fs.lstatSync(file, { throwIfNoEntry: false })));
function runWorker(scenario, job = { token: "sp-secret", adminUrl: `https://${host}`, upn }) {
  const { SHAREPOINT_WORKER_SCRIPT, sanitizeSharePointResult } = load();
  const file = path.join(fs.mkdtempSync(path.join(os.tmpdir(), "sharepoint-worker-")), "worker.ps1");
  fs.writeFileSync(file, "\uFEFF" + prelude + SHAREPOINT_WORKER_SCRIPT, "utf8");
  const result = spawnSync(LOCAL_PWSH, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
    input: JSON.stringify(job), env: { ...process.env, SP_TEST_SCENARIO: scenario }, encoding: "utf8", timeout: 120000 });
  fs.rmSync(path.dirname(file), { recursive: true, force: true });
  for (const leak of ["sp-secret", "drop-me", "contoso", "operator@", "Operator@"]) {
    assert.equal(result.stdout.includes(leak), false, `${scenario}: worker output contains ${leak}`);
  }
  const out = JSON.parse(result.stdout.trim());
  return { out, summary: sanitizeSharePointResult(out) };
}

test("worker reads presence and types only, bounded samples, never personal sites, then disconnects", { skip: !LOCAL_PWSH }, () => {
  const { out, summary } = runWorker("success");
  assert.deepEqual([out.connected, out.serviceUser, out.stage, out.disconnected, out.deletedLimitParameter],
    [true, "matched", "complete", true, "number"]);
  assert.deepEqual([out.commandAllowlist, summary.commandAllowlist], ["verified", "verified"]);
  assert.match(out.runtime, /^Core 7\./);
  assert.deepEqual([out.reads.tenant.status, out.reads.tenant.count], ["succeeded", 1]);
  assert.deepEqual(out.reads.tenant.properties.SharingCapability, { present: 1, null: 0, missing: 0, types: ["System.DayOfWeek"] });
  assert.deepEqual(out.reads.tenant.properties.DefaultSharingLinkType, { present: 0, null: 0, missing: 1, types: [] });
  assert.equal("Secret" in out.reads.tenant.properties, false);
  assert.equal(out.moduleVersion, "3.5.0");
  assert.deepEqual([out.reads.rootSite.status, out.reads.rootSite.count, out.reads.rootSite.moreThanSample], ["succeeded", 1, false]);
  assert.deepEqual(out.reads.rootSite.properties.Owner, { present: 0, null: 1, missing: 0, types: [] });
  assert.deepEqual(out.reads.rootSite.properties.StorageUsageCurrent.types, ["System.Int64"]);
  assert.deepEqual(out.reads.rootSite.properties.LockState, { present: 0, null: 0, missing: 1, types: [] });
  assert.deepEqual([out.reads.deletedSites.count, out.reads.deletedSites.moreThanSample], [2, false]);
  assert.deepEqual(out.reads.deletedSites.properties.DeletionTime.types, ["System.DateTime"]);
  assert.deepEqual(out.reads.idleSignOut.properties.WarnAfter.types, ["System.TimeSpan"]);
  assert.equal(summary.stage, "complete");
  // No numeric -Limit: the deleted-sites read is not attempted rather than run unbounded.
  const noLimit = runWorker("deleted-no-limit");
  assert.deepEqual([noLimit.out.deletedLimitParameter, noLimit.out.reads.deletedSites.status, noLimit.out.stage],
    ["absent", "not_attempted", "complete"]);
  assert.equal(noLimit.summary.reads.deletedSites.status, "not_attempted");
  assert.equal(noLimit.out.reads.rootSite.status, "succeeded");
});

test("worker fails closed on an identity mismatch and classifies denied and rejected reads", { skip: !LOCAL_PWSH }, () => {
  const mismatch = runWorker("identity-mismatch").out;
  assert.deepEqual([mismatch.serviceUser, mismatch.stage, Object.keys(mismatch.reads).length, mismatch.disconnected],
    ["mismatch", "identity-mismatch", 0, true]);
  const denied = runWorker("reads-denied").out;
  for (const name of ["tenant", "rootSite", "deletedSites", "idleSignOut"]) {
    assert.deepEqual([denied.reads[name].status, denied.reads[name].failure.class, denied.reads[name].failure.httpStatus],
      ["failed", "access_denied", 403], name);
  }
  assert.equal(denied.disconnected, true);
  const userDenied = runWorker("user-denied").out;
  assert.deepEqual([userDenied.serviceUser, userDenied.serviceUserFailure.class, userDenied.stage], ["failed", "access_denied", "complete"]);
  // Any PnP command beyond the fixed allowlist (here a write command) stops the worker before it connects.
  const extra = runWorker("extra-command").out;
  assert.deepEqual([extra.commandAllowlist, extra.stage, extra.connected, Object.keys(extra.reads).length],
    ["mismatch", "import", false, 0]);
  const rejected = runWorker("connect-fails").out;
  assert.deepEqual([rejected.connected, rejected.stage, rejected.failure.class, rejected.failure.httpStatus, rejected.disconnected],
    [false, "connect", "unauthorized", 401, false]);
  assert.deepEqual(rejected.failure.types, ["System.Net.Http.HttpRequestException"]);
  for (const job of [{ token: "", adminUrl: `https://${host}`, upn }, { token: "sp-secret", adminUrl: "https://contoso.sharepoint.com", upn },
    { token: "sp-secret", adminUrl: `https://${host}/sites/x`, upn }, { token: "sp-secret", adminUrl: `https://${host}` }]) {
    const invalid = runWorker("success", job).out;
    assert.deepEqual([invalid.stage, invalid.connected, invalid.failure.class], ["runtime", false, "failed"], JSON.stringify(job));
  }
});
