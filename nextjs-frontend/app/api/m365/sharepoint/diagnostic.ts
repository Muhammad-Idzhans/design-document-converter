/** One-shot, manually initiated SharePoint AllSites.Read feasibility diagnostic (owner-approved 2026-12-14). */
// Not a collector: it generates no document, forwards nothing to the backend and creates no History record. Normal
// SharePoint collection stays disabled (the generate route still rejects sharepoint: categories). Server-only,
// default-off switch, local Windows development only. It answers one question: can the selected operator's delegated
// SharePoint AllSites.Read token, from the existing app registration, read the SharePoint tenant administration
// settings? Output is sanitized to statuses, counts, property presence and .NET type names. See FINAL_CONFIG_M365_PLAN.md.
import { execFile } from "node:child_process";
import { teamsPowerShellPath } from "../teams/collector";

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const UPN = /^[^@\s]{1,128}@[^@\s]{1,253}$/;
export const SHAREPOINT_ADMIN_HOST = /^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$/;
export const SHAREPOINT_READ_SCOPE = "AllSites.Read";
// Owner-approved Option 1 (2026-12-14), for this local feasibility diagnostic only: explicitly tolerated unexpected
// scopes, never required SharePoint permissions. They are exactly the ARM Login registration's nine read-only Microsoft
// Graph delegated grants (verified grant records, 2026-12-09), which appeared in its SharePoint-audience token. The
// cause of that token issuance is unresolved, and whether SharePoint acts on these names is unverified. Exact,
// case-sensitive names only: no pattern stands in for this list, and every other scope is rejected.
export const TOLERATED_GRAPH_SCOPES: ReadonlySet<string> = new Set(["DeviceManagementApps.Read.All",
  "DeviceManagementConfiguration.Read.All", "Domain.Read.All", "Group.ReadBasic.All", "Organization.Read.All",
  "Policy.Read.All", "Sites.Read.All", "User.Read", "User.Read.All"]);
export const SHAREPOINT_APP_ID = "00000003-0000-0ff1-ce00-000000000000";
// Read-only permission names: "<Resource>.Read" or "<Resource>.ReadBasic", optionally ".All", e.g. AllSites.Read,
// Sites.Read.All, Group.ReadBasic.All, DeviceManagementApps.Read.All. Everything else (Write, ReadWrite, Manage,
// FullControl, Delete, Send, Selected or any unrecognised form) counts as not read-only. Corrected 2026-12-14: the
// earlier substring test flagged "Manage" inside DeviceManagement* names. This is an independent second check: the exact
// allowlist (AllSites.Read plus the tolerated names above) decides which scopes are approved.
const READ_ONLY_SCOPE = /^[A-Za-z][A-Za-z0-9]*\.(Read|ReadBasic)(\.All)?$/;
const SCOPE_NAME = /^[A-Za-z0-9._-]{1,100}$/;
const MAX_TOKEN = 16000;
const MAX_OUTPUT = 256 * 1024;
export const SHAREPOINT_DIAGNOSTIC_TIMEOUT_MS = 120_000;

export function sharePointDiagnosticEnabled() {
  return process.env.SHAREPOINT_ACCESS_DIAGNOSTIC === "1" && process.env.NODE_ENV === "development"
    && process.platform === "win32" && process.env.NEXTAUTH_URL === "http://localhost:3000";
}

type Log = (line: string) => void;
type Diagnostics = { stage: string; checks: Record<string, boolean>; claims: Record<string, string | string[]> };
export type SharePointIdentity = { tenant: string; operator: string; upn: string; adminUrl: string };

function decode(token: unknown) {
  if (typeof token !== "string" || token.length > MAX_TOKEN) return null;
  const parts = token.split(".");
  if (parts.length !== 3 || parts.some(part => !/^[A-Za-z0-9_-]+$/.test(part))) return null;
  try {
    const header: unknown = JSON.parse(Buffer.from(parts[0], "base64url").toString("utf8"));
    const claims: unknown = JSON.parse(Buffer.from(parts[1], "base64url").toString("utf8"));
    const alg = header && typeof header === "object" ? (header as { alg?: unknown }).alg : undefined;
    if (typeof alg !== "string" || !alg || alg.toLowerCase() === "none") return null;
    return claims && typeof claims === "object" && !Array.isArray(claims) ? claims as Record<string, unknown> : null;
  } catch { return null; }
}

function same(value: unknown, expected: string) {
  return typeof value === "string" && GUID.test(value) && value.toLowerCase() === expected.toLowerCase();
}

function validIssuer(c: Record<string, unknown>, tenant: string) {
  const tid = tenant.toLowerCase();
  const iss = typeof c.iss === "string" ? c.iss.toLowerCase() : "";
  const notBefore = c.nbf === undefined || (typeof c.nbf === "number" && c.nbf <= Date.now() / 1000 + 300);
  return notBefore && (c.ver === "2.0" ? iss === `https://login.microsoftonline.com/${tid}/v2.0`
    : iss === `https://sts.windows.net/${tid}/`);
}

// Shared with the separate privileged gate in admin-auth.ts (2026-12-15); this file's AllSites.Read gate is unchanged.
export { decode as decodeTokenClaims, same as sameGuid, validIssuer as validTokenIssuer };
export const isReadOnlyScope = (scope: string) => READ_ONLY_SCOPE.test(scope);

const failed = (checks: Record<string, boolean>) => Object.values(checks).some(value => !value);
const names = (scopes: string[]) => scopes.map(scope => SCOPE_NAME.test(scope) ? scope : "malformed").slice(0, 20);

// Reject-only claim gate before PowerShell. The expected operator, tenant and admin host come only from approved
// server-side settings (the same EXCHANGE_PROBE_* identity the accepted services use, plus SHAREPOINT_PROBE_ADMIN_HOST);
// the browser's selected Client Tenant Connection and admin host must equal them. Decoded claims are not proof of
// identity: SharePoint itself validates the token on the first read, and the worker compares the user SharePoint
// reports with the approved UPN.
export function verifySharePointToken(token: unknown, adminHost: unknown, selectedTenant: string | null,
  selectedOperator: string | null): { diagnostics: Diagnostics; identity: SharePointIdentity | null } {
  const d: Diagnostics = { stage: "server-config", checks: {}, claims: {} };
  const approvedTenant = process.env.EXCHANGE_PROBE_TENANT_ID?.trim() ?? "";
  const approvedOperator = process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim() ?? "";
  const approvedUpn = process.env.EXCHANGE_PROBE_OPERATOR_UPN?.trim() ?? "";
  const client = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim() ?? "";
  const approvedHost = process.env.SHAREPOINT_PROBE_ADMIN_HOST?.trim().toLowerCase() ?? "";
  Object.assign(d.checks, { diagnosticEnabled: sharePointDiagnosticEnabled(),
    approvedIdentityConfigured: GUID.test(approvedTenant) && GUID.test(approvedOperator) && UPN.test(approvedUpn)
      && GUID.test(client),
    approvedAdminHostConfigured: SHAREPOINT_ADMIN_HOST.test(approvedHost) });
  if (failed(d.checks)) return { diagnostics: d, identity: null };
  d.stage = "request-binding";
  Object.assign(d.checks, { selectedTenantApproved: same(selectedTenant, approvedTenant),
    selectedOperatorApproved: same(selectedOperator, approvedOperator),
    adminHostApproved: typeof adminHost === "string" && adminHost.toLowerCase() === approvedHost });
  if (failed(d.checks)) return { diagnostics: d, identity: null };
  d.stage = "token-format";
  const c = decode(token);
  d.checks.tokenDecoded = !!c;
  if (!c) return { diagnostics: d, identity: null };
  const scopes = typeof c.scp === "string" ? c.scp.split(/\s+/).filter(Boolean) : [];
  const upn = typeof c.upn === "string" ? c.upn : typeof c.unique_name === "string" ? c.unique_name : "";
  const audience = String(c.aud);
  const audienceForm = audience === `https://${approvedHost}` || audience === `https://${approvedHost}/` ? "admin-host"
    : audience === SHAREPOINT_APP_ID ? "sharepoint-app-id"
      : /^https:\/\/[a-z0-9-]+\.sharepoint\.com\/?$/i.test(audience) ? "other-sharepoint-host" : "other";
  Object.assign(d.claims, { tokenVersion: c.ver === "1.0" || c.ver === "2.0" ? c.ver : c.ver === undefined ? "absent" : "other",
    audienceForm,
    toleratedUnexpectedScopes: names(scopes.filter(scope => TOLERATED_GRAPH_SCOPES.has(scope))),
    unapprovedScopes: names(scopes.filter(scope => scope !== SHAREPOINT_READ_SCOPE && !TOLERATED_GRAPH_SCOPES.has(scope))),
    nonReadOnlyScopes: names(scopes.filter(scope => !READ_ONLY_SCOPE.test(scope))) });
  Object.assign(d.checks, {
    tenantMatches: same(c.tid, approvedTenant),
    operatorMatches: same(c.oid, approvedOperator),
    clientMatches: same(c.azp === undefined ? c.appid : c.azp, client) && (c.appid === undefined || same(c.appid, client)),
    unexpired: typeof c.exp === "number" && Number.isSafeInteger(c.exp) && c.exp > Date.now() / 1000,
    userToken: c.idtyp === undefined || c.idtyp === "user",
    issuerValid: validIssuer(c, approvedTenant),
    // v1.0 SharePoint tokens may carry the SharePoint Online application ID instead of the host URL (observed
    // 2026-12-14; Microsoft Entra documents either form for v1.0). That audience names no host, so the host stays bound
    // by the approved server setting and request binding above, the tenant by tid and issuer, and SharePoint itself
    // validates the token for the approved host's tenant. Any other host or resource is still rejected.
    audienceAccepted: audienceForm === "admin-host" || audienceForm === "sharepoint-app-id",
    readScopePresent: scopes.includes(SHAREPOINT_READ_SCOPE),
    // AllSites.Read is required (readScopePresent); the tolerated names are optional; anything else is rejected.
    scopesWithinApproved: scopes.length > 0
      && scopes.every(scope => scope === SHAREPOINT_READ_SCOPE || TOLERATED_GRAPH_SCOPES.has(scope)),
    allScopesReadOnly: scopes.length > 0 && scopes.every(scope => READ_ONLY_SCOPE.test(scope)),
    upnMatchesApproved: UPN.test(upn) && upn.toLowerCase() === approvedUpn.toLowerCase(),
  });
  d.stage = failed(d.checks) ? "token-claims" : "claims";
  return { diagnostics: d, identity: d.stage === "claims" ? { tenant: approvedTenant.toLowerCase(),
    operator: approvedOperator.toLowerCase(), upn: approvedUpn, adminUrl: `https://${approvedHost}` } : null };
}

// The PnP.PowerShell version installed and recorded for this diagnostic (2026-12-14); the worker imports exactly this one.
export const PNP_POWERSHELL_VERSION = "3.5.0";

// Property names mirror python-backend-dev/sharepoint_config.py and the 2026-12-04 SharePoint probes. Active Sites are
// represented by one known site (the tenant root site) so that the read is genuinely bounded.
const FIELDS = {
  tenant: ["SharingCapability", "OneDriveSharingCapability", "DefaultSharingLinkType", "DefaultLinkPermission",
    "ConditionalAccessPolicy", "IPAddressEnforcement", "IPAddressAllowList", "LegacyAuthProtocolsEnabled"],
  rootSite: ["Url", "Title", "Template", "Owner", "LockState", "StorageUsageCurrent", "StorageQuota", "SharingCapability",
    "ConditionalAccessPolicy", "SensitivityLabel", "InformationBarriersMode", "GroupId", "HubSiteId"],
  deletedSites: ["Url", "Title", "Template", "DeletionTime"],
  idleSignOut: ["Enabled", "WarnAfter", "SignOutAfter"],
} as const;

// Static script: the token enters only through stdin and never appears in output. Fixed read-only PnP commands, each
// independent and bounded: one tenant settings object, one known site by URL (PnP's -Identity path reads that site
// only; without it PnP pages through the whole site list), at most one server page of deleted sites cut at six (PnP's
// numeric -Limit), and the idle sign-out policy. Personal (OneDrive) sites are never requested.
export const SHAREPOINT_WORKER_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
$out = [ordered]@{ stage = 'runtime'; runtime = $null; moduleVersion = $null; commandAllowlist = 'not_checked'; connected = $false; serviceUser = 'not_attempted'; serviceUserFailure = $null; deletedLimitParameter = $null; reads = [ordered]@{}; disconnected = $false; failure = $null }
$fields = @{
    tenant = @(${JSON.stringify(FIELDS.tenant).slice(1, -1).replaceAll('"', "'")})
    rootSite = @(${JSON.stringify(FIELDS.rootSite).slice(1, -1).replaceAll('"', "'")})
    deletedSites = @(${JSON.stringify(FIELDS.deletedSites).slice(1, -1).replaceAll('"', "'")})
    idleSignOut = @(${JSON.stringify(FIELDS.idleSignOut).slice(1, -1).replaceAll('"', "'")})
}

function Get-TypeName($value) {
    $name = $value.GetType().FullName
    if ($name -match '^[A-Za-z0-9_.]{1,160}$') { $name } else { 'other' }
}

# Property presence and .NET type names only: never a value, URL, title, owner or identifier.
function Get-Shape($items, [string[]]$names) {
    $shape = [ordered]@{}
    foreach ($name in $names) {
        $present = 0; $nullCount = 0; $missing = 0
        $types = [System.Collections.Generic.SortedSet[string]]::new()
        foreach ($item in $items) {
            $property = $item.PSObject.Properties[$name]
            if ($null -eq $property) { $missing++; continue }
            if ($null -eq $property.Value) { $nullCount++; continue }
            $present++
            [void]$types.Add((Get-TypeName $property.Value))
        }
        $shape[$name] = [ordered]@{ present = $present; null = $nullCount; missing = $missing; types = @($types) }
    }
    $shape
}

# Failure class, HTTP status and exception type names only; the messages are used to classify and are never output.
function Get-Failure($err) {
    $types = @()
    $text = ''
    for ($e = $err.Exception; $null -ne $e -and $types.Count -lt 4; $e = $e.InnerException) {
        $types += Get-TypeName $e
        $text += ' ' + [string]$e.Message
    }
    $status = $null
    if ($text -match '\((\d{3})\)|status code(?: does not indicate success)?:? (\d{3})') { $status = [int]("$($Matches[1])$($Matches[2])") }
    $class = if (@($types -match 'ServerUnauthorizedAccessException').Count -gt 0 -or $status -eq 403 -or $text -match '(?i)access (is )?denied|forbidden') { 'access_denied' }
        elseif ($status -eq 401 -or $text -match '(?i)unauthori[sz]ed|invalid.?token|token.{0,40}(expired|invalid)') { 'unauthorized' }
        elseif (@($types -match 'CommandNotFoundException|ParameterBindingException').Count -gt 0) { 'command_unavailable' }
        else { 'failed' }
    [ordered]@{ class = $class; httpStatus = $status; types = @($types) }
}

function Invoke-Read([string]$name, [scriptblock]$read, [int]$limit) {
    try {
        $items = @(& $read)
        $sample = @($items | Select-Object -First $limit)
        $out.reads[$name] = [ordered]@{ status = $(if ($items.Count -eq 0) { 'empty' } else { 'succeeded' }); count = $sample.Count; moreThanSample = ($items.Count -gt $limit); properties = (Get-Shape $sample $fields[$name]); failure = $null }
    } catch {
        $out.reads[$name] = [ordered]@{ status = 'failed'; count = 0; moreThanSample = $false; properties = [ordered]@{}; failure = (Get-Failure $_) }
    }
}

try {
    $job = [Console]::In.ReadToEnd() | ConvertFrom-Json
    if (-not ($job.token -is [string]) -or $job.token.Length -eq 0 -or $job.token.Length -gt 16000 -or
        -not ($job.adminUrl -is [string]) -or $job.adminUrl -cnotmatch '^https://[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$' -or
        -not ($job.upn -is [string]) -or $job.upn.Length -eq 0) { throw 'Invalid diagnostic job.' }
    # Strict service identity (Stage B, 2026-12-15): the reads run only when SharePoint confirms the approved operator.
    # Absent, it is the unchanged AllSites.Read behaviour.
    $strict = $false
    if ($null -ne $job.PSObject.Properties['requireServiceUser']) {
        if (-not ($job.requireServiceUser -is [bool]) -or -not $job.requireServiceUser -or
            $job.upn -cnotmatch '^[^@\s]{1,128}@[^@\s]{1,253}$') { throw 'Invalid diagnostic job.' }
        $strict = $true
    }
    $out.stage = 'import'
    $out.runtime = "$($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)"
    if ($PSVersionTable.PSEdition -ne 'Core') { throw [System.PlatformNotSupportedException]::new('PowerShell 7 is required.') }
    # PnP.PowerShell installs for the current user under Documents\PowerShell\Modules.
    $documents = [Environment]::GetFolderPath('MyDocuments')
    $env:PSModulePath = (@((Join-Path $documents 'PowerShell\Modules'), $env:PSModulePath) -join [IO.Path]::PathSeparator)
    # Hardened 2026-12-15 for the privileged token. Load the built-in modules this script uses, then turn off module
    # auto-loading, so that no command outside those imported here can be loaded later in this process.
    Microsoft.PowerShell.Core\Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management -ErrorAction Stop
    $PSModuleAutoLoadingPreference = 'None'
    # Selective import is one layer, not the boundary: the script is fixed and takes no commands from its caller, and
    # it stops unless exactly these PnP commands are visible (no Set-, New-, Add- or Remove- command is ever loaded).
    $allowed = @('Connect-PnPOnline', 'Disconnect-PnPOnline', 'Get-PnPTenant', 'Get-PnPTenantSite', 'Get-PnPTenantDeletedSite', 'Get-PnPBrowserIdleSignout', 'Invoke-PnPSPRestMethod')
    Import-Module PnP.PowerShell -RequiredVersion '${PNP_POWERSHELL_VERSION}' -Cmdlet $allowed -ErrorAction Stop
    $visible = @(Get-Command -Module PnP.PowerShell -ErrorAction SilentlyContinue | ForEach-Object Name | Sort-Object -Unique)
    $out.commandAllowlist = if (($visible -join ',') -ceq ((@($allowed) | Sort-Object) -join ',')) { 'verified' } else { 'mismatch' }
    if ($out.commandAllowlist -ne 'verified') { throw [System.InvalidOperationException]::new('Unexpected PnP commands are available.') }
    $out.moduleVersion = [string](Get-Module PnP.PowerShell | Select-Object -First 1).Version
    $out.stage = 'connect'
    Connect-PnPOnline -Url $job.adminUrl -AccessToken $job.token -ErrorAction Stop
    $out.connected = $true
    $out.stage = 'identity'
    # SharePoint's own view of the signed-in user; the reads stop if it is a different account.
    try {
        $me = Invoke-PnPSPRestMethod -Method Get -Url '/_api/web/currentuser?$select=UserPrincipalName' -ErrorAction Stop
        if ($strict) {
            # Only one response object carrying one well-formed UPN string counts as SharePoint's answer. Anything
            # else is not a confirmation, however it arrived.
            $property = if ($null -ne $me -and -not ($me -is [array])) { $me.PSObject.Properties['UserPrincipalName'] } else { $null }
            $value = if ($null -ne $property) { $property.Value } else { $null }
            $out.serviceUser = if ($me -is [array]) { 'invalid' }
                elseif ($null -eq $value -or ($value -is [string] -and $value.Length -eq 0)) { 'unavailable' }
                elseif (-not ($value -is [string]) -or $value -cnotmatch '^[^@\s]{1,128}@[^@\s]{1,253}$') { 'invalid' }
                elseif ($value -ieq $job.upn) { 'matched' } else { 'mismatch' }
        } else {
            $upn = if ($null -ne $me -and $null -ne $me.PSObject.Properties['UserPrincipalName']) { [string]$me.UserPrincipalName } else { '' }
            $out.serviceUser = if ($upn.Length -eq 0) { 'unavailable' } elseif ($upn -ieq $job.upn) { 'matched' } else { 'mismatch' }
        }
    } catch {
        $out.serviceUser = 'failed'
        $out.serviceUserFailure = Get-Failure $_
    }
    if ($out.serviceUser -eq 'mismatch') {
        $out.stage = 'identity-mismatch'
    } elseif ($strict -and $out.serviceUser -ne 'matched') {
        # Unavailable, failed or unreadable identity information is never treated as verification: no read runs.
        $out.stage = 'identity-unverified'
    } else {
        $out.stage = 'read'
        Invoke-Read 'tenant' { Get-PnPTenant -ErrorAction Stop } 1
        # One known site: the tenant root site, derived from the validated admin URL. Get-PnPTenantSite without -Identity
        # has no limit and pages through every site, so it is never called that way.
        $rootSiteUrl = $job.adminUrl -creplace '-admin\.sharepoint\.com$', '.sharepoint.com'
        Invoke-Read 'rootSite' { Get-PnPTenantSite -Identity $rootSiteUrl -ErrorAction Stop } 1
        # Deleted sites only with a numeric -Limit (UInt32 in PnP 3.5.0); otherwise the read is not attempted.
        $deletedCommand = Get-Command Get-PnPTenantDeletedSite -ErrorAction SilentlyContinue
        $limitParameter = if ($null -ne $deletedCommand) { $deletedCommand.Parameters['Limit'] } else { $null }
        $out.deletedLimitParameter = if ($null -eq $limitParameter) { 'absent' }
            elseif ($limitParameter.ParameterType -in @([int], [uint32], [long], [uint64])) { 'number' } else { 'other' }
        if ($out.deletedLimitParameter -eq 'number') {
            Invoke-Read 'deletedSites' { Get-PnPTenantDeletedSite -Limit 6 -ErrorAction Stop } 5
        } else {
            $out.reads['deletedSites'] = [ordered]@{ status = 'not_attempted'; count = 0; moreThanSample = $false; properties = [ordered]@{}; failure = $null }
        }
        Invoke-Read 'idleSignOut' { Get-PnPBrowserIdleSignout -ErrorAction Stop } 1
        $out.stage = 'complete'
    }
} catch {
    $out.failure = Get-Failure $_
} finally {
    if ($out.connected) {
        try { Disconnect-PnPOnline -ErrorAction Stop; $out.disconnected = $true } catch { $out.disconnected = $false }
    }
}
$out | ConvertTo-Json -Depth 8 -Compress
`;

// requireServiceUser (Stage B only): the reads run only when SharePoint confirms the approved operator.
export type SharePointJob = { token: string; adminUrl: string; upn: string; requireServiceUser?: true };
export type SharePointWorker = (job: SharePointJob, signal?: AbortSignal) => Promise<unknown>;

// The same fixed PowerShell 7 locations and reduced environment as the Teams worker. PnP.PowerShell 3.4.2 and later send
// no telemetry (documented); the PnP update-check setting name could not be confirmed for 3.5.0 and is kept as a default.
export const runSharePointWorker: SharePointWorker = (job, signal) => new Promise(resolve => {
  const powershell = teamsPowerShellPath();
  if (!powershell) return resolve({ workerError: "runtime-unavailable" });
  const env: NodeJS.ProcessEnv = { NODE_ENV: "development", POWERSHELL_TELEMETRY_OPTOUT: "1", POWERSHELL_UPDATECHECK: "Off",
    PNPPOWERSHELL_UPDATECHECK: "Off", PNPPOWERSHELL_DISABLETELEMETRY: "true" };
  for (const key of ["SystemRoot", "SystemDrive", "windir", "PATH", "PSModulePath", "USERPROFILE", "LOCALAPPDATA",
    "APPDATA", "TEMP", "TMP", "ProgramData", "ProgramFiles", "ProgramFiles(x86)"]) env[key] = process.env[key];
  const child = execFile(powershell, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned",
    "-EncodedCommand", Buffer.from(SHAREPOINT_WORKER_SCRIPT, "utf16le").toString("base64")],
  { env, windowsHide: true, timeout: SHAREPOINT_DIAGNOSTIC_TIMEOUT_MS, maxBuffer: MAX_OUTPUT, signal }, (error, stdout) => {
    const failure = error as (Error & { code?: unknown; killed?: boolean }) | null;
    try {
      const parsed: unknown = JSON.parse(String(stdout).trim());
      if (!error) return resolve(parsed);
    } catch { /* reported below */ }
    // Worker-level failure: only the kind of failure and the exit code; never the output itself.
    resolve({ workerError: failure?.killed ? "timeout" : failure ? "exit" : "unparseable-output",
      exitCode: typeof failure?.code === "number" ? failure.code : null });
  });
  child.stdin?.on("error", () => {});
  child.stdin?.end(JSON.stringify(job), "utf8");
});

const TYPE_NAME = /^[A-Za-z0-9_.]{1,160}$/;
const STAGES = new Set(["runtime", "import", "connect", "identity", "identity-mismatch", "identity-unverified", "read",
  "complete"]);
const SERVICE_USER = new Set(["not_attempted", "matched", "mismatch", "unavailable", "invalid", "failed"]);
const CLASSES = new Set(["access_denied", "unauthorized", "command_unavailable", "failed"]);
const WORKER_ERRORS = new Set(["runtime-unavailable", "timeout", "exit", "unparseable-output"]);
const record = (value: unknown) => value && typeof value === "object" && !Array.isArray(value)
  ? value as Record<string, unknown> : null;
const count = (value: unknown) => Number.isSafeInteger(value) && (value as number) >= 0 && (value as number) <= 1_000_000
  ? value as number : null;

function sanitizeFailure(value: unknown) {
  const v = record(value);
  if (!v) return null;
  const status = Number.isSafeInteger(v.httpStatus) && (v.httpStatus as number) >= 100 && (v.httpStatus as number) <= 599
    ? v.httpStatus as number : null;
  const types = Array.isArray(v.types) ? v.types.slice(0, 4).map(type => typeof type === "string" && TYPE_NAME.test(type)
    ? type : "other") : [];
  return { class: typeof v.class === "string" && CLASSES.has(v.class) ? v.class : "failed", httpStatus: status, types };
}

function sanitizeRead(value: unknown, fields: readonly string[]) {
  const v = record(value);
  if (!v) return { status: "not_attempted", count: 0, moreThanSample: false, properties: {}, failure: null };
  const properties = record(v.properties) ?? {};
  return {
    status: typeof v.status === "string" && ["succeeded", "empty", "failed", "not_attempted"].includes(v.status)
      ? v.status : "other",
    count: count(v.count), moreThanSample: v.moreThanSample === true,
    properties: Object.fromEntries(fields.filter(field => record(properties[field])).map(field => {
      const p = record(properties[field]) as Record<string, unknown>;
      const types = Array.isArray(p.types) ? p.types.slice(0, 5).map(type => typeof type === "string" && TYPE_NAME.test(type)
        ? type : "other") : [];
      return [field, { present: count(p.present), null: count(p.null), missing: count(p.missing), types }];
    })),
    failure: sanitizeFailure(v.failure),
  };
}

// Rebuilds the worker output from allowlisted names and value shapes only.
export function sanitizeSharePointResult(output: unknown) {
  const v = record(output) ?? {};
  const reads = record(v.reads) ?? {};
  return {
    stage: typeof v.stage === "string" && STAGES.has(v.stage) ? v.stage : null,
    runtime: typeof v.runtime === "string" && /^(Core|Desktop) \d+\.\d+(\.\d+)?$/.test(v.runtime) ? v.runtime : null,
    moduleVersion: typeof v.moduleVersion === "string" && /^\d+(\.\d+){0,3}$/.test(v.moduleVersion) ? v.moduleVersion : null,
    commandAllowlist: typeof v.commandAllowlist === "string" && ["verified", "mismatch", "not_checked"].includes(v.commandAllowlist)
      ? v.commandAllowlist : null,
    connected: v.connected === true,
    serviceUser: typeof v.serviceUser === "string" && SERVICE_USER.has(v.serviceUser) ? v.serviceUser : null,
    serviceUserFailure: sanitizeFailure(v.serviceUserFailure),
    deletedLimitParameter: typeof v.deletedLimitParameter === "string"
      && ["number", "absent", "other"].includes(v.deletedLimitParameter) ? v.deletedLimitParameter : null,
    reads: Object.fromEntries((Object.keys(FIELDS) as (keyof typeof FIELDS)[])
      .map(name => [name, sanitizeRead(reads[name], FIELDS[name])])),
    disconnected: v.disconnected === true,
    failure: sanitizeFailure(v.failure),
    workerError: typeof v.workerError === "string" && WORKER_ERRORS.has(v.workerError) ? v.workerError : null,
    exitCode: Number.isSafeInteger(v.exitCode) ? v.exitCode as number : null,
  };
}

export async function runSharePointAccessDiagnostic(identity: SharePointIdentity, token: string,
  worker: SharePointWorker = runSharePointWorker, signal?: AbortSignal, log: Log = line => console.warn(line)) {
  const summary = sanitizeSharePointResult(await worker({ token, adminUrl: identity.adminUrl, upn: identity.upn }, signal));
  log(`[sharepoint-worker] ${JSON.stringify(summary)}`);
  return summary;
}
