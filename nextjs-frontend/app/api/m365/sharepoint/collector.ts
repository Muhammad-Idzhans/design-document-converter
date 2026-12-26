/** SharePoint & OneDrive collection for normal Generate (owner-approved 2026-12-16; local Windows, or hosted: runtime.ts). */
// The validated On-Behalf-Of path (obo-auth.ts) releases the operator's delegated AllSites.FullControl token once, to this
// fixed worker only, on its stdin. AllSites.FullControl is privileged and write-capable, not read-only: the worker runs
// only fixed read-only PnP commands, with the hardening of the validated diagnostics (diagnostic.ts, unchanged):
// PowerShell 7 only; built-in modules imported explicitly, then module auto-loading turned off; PnP.PowerShell 3.5.0
// imported with the same seven-command allowlist, which must match exactly; and SharePoint's own confirmation of the
// approved operator before any read. Each command runs once. Only allowlisted properties of the expected .NET types are
// projected; any other shape is left out and named, never guessed. Site content is never read and personal OneDrive
// sites are never requested. Field names and types mirror python-backend-dev/sharepoint_config.py.
import { execFile, type ExecFileOptions } from "node:child_process";
import { gzipSync } from "node:zlib";
import type { AdminIdentity } from "./admin-auth";
import { m365Runtime } from "../runtime";
import { decodeTokenClaims, PNP_POWERSHELL_VERSION } from "./diagnostic";
import { teamsPowerShellPath } from "../teams/collector";

export const SHAREPOINT_SOURCES = {
  "sharepoint:active-sites": ["Get-PnPTenantSite"],
  "sharepoint:deleted-sites": ["Get-PnPTenantDeletedSite"],
  "sharepoint:sharing": ["Get-PnPTenant", "Get-PnPTenantSite"],
  "sharepoint:access-control": ["Get-PnPTenant", "Get-PnPBrowserIdleSignout"],
} as const;
export const SHAREPOINT_CATEGORIES = Object.keys(SHAREPOINT_SOURCES) as (keyof typeof SHAREPOINT_SOURCES)[];
const COMMANDS = ["Get-PnPTenant", "Get-PnPTenantSite", "Get-PnPTenantDeletedSite", "Get-PnPBrowserIdleSignout"] as const;
const STATUSES = new Set(["captured", "empty", "permission_denied", "unsupported", "retrieval_failed"]);
// Site and deleted-site inventories: at most this many records each; more are cut off and reported as truncated.
export const MAX_SHAREPOINT_SITES = 2000;
const MAX_OUTPUT = 7 * 1024 * 1024;
export const SHAREPOINT_COLLECTION_TIMEOUT_MS = 180_000;
// Allowlisted properties and the only shape accepted for each: string (at most 2,048 characters), bool, int (Int32 or
// Int64), label (string or Guid, shown as returned), guid (a Guid, as text), count (a list of strings, such as security
// group IDs: only its number of entries leaves the worker, never an entry), timespan, datetime,
// enum:<TenantManagement type name> or sharing-enum:<Microsoft.SharePoint.Client.Sharing type name>.
// Names and types were checked against the installed PnP.PowerShell 3.5.0 models (SPOTenant, SPOSite, SPODeletedSite)
// on 2026-12-16; the site model's information barriers property is InformationBarrierMode.
const FIELD_TYPES = {
  "Get-PnPTenant": { SharingCapability: "enum:SharingCapabilities", CoreSharingCapability: "enum:SharingCapabilities",
    OneDriveSharingCapability: "enum:SharingCapabilities",
    DefaultSharingLinkType: "enum:SharingLinkType", DefaultLinkPermission: "enum:SharingPermissionType",
    CoreDefaultShareLinkScope: "sharing-enum:SharingScope", CoreDefaultShareLinkRole: "sharing-enum:Role",
    OneDriveDefaultShareLinkScope: "sharing-enum:SharingScope", OneDriveDefaultShareLinkRole: "sharing-enum:Role",
    SharingDomainRestrictionMode: "enum:SharingDomainRestrictionModes", SharingAllowedDomainList: "string",
    SharingBlockedDomainList: "string", WhoCanShareAnonymousAllowList: "count",
    WhoCanShareAuthenticatedGuestAllowList: "count", PreventExternalUsersFromResharing: "bool",
    ExternalUserExpirationRequired: "bool", ExternalUserExpireInDays: "int", EmailAttestationRequired: "bool",
    EmailAttestationReAuthDays: "int", DisplayNamesOfFileViewers: "bool", DisplayNamesOfFileViewersInSpo: "bool",
    ConditionalAccessPolicy: "enum:SPOConditionalAccessPolicyType", IPAddressEnforcement: "bool",
    IPAddressAllowList: "string", LegacyAuthProtocolsEnabled: "bool", AllowSelectSGsInODBListInTenant: "count" },
  "Get-PnPTenantSite": { Url: "string", Title: "string", Template: "string", Owner: "string", OwnerName: "string",
    OwnerEmail: "string", OwnerLoginName: "string", StorageUsageCurrent: "int", StorageQuota: "int", InformationBarrierMode: "string",
    IsTeamsConnected: "bool", IsTeamsChannelConnected: "bool", GroupId: "guid", RelatedGroupId: "guid",
    HubSiteId: "guid", SiteId: "guid", SharingCapability: "enum:SharingCapabilities", SensitivityLabel: "label",
    ConditionalAccessPolicy: "enum:SPOConditionalAccessPolicyType", LastContentModifiedDate: "datetime" },
  "Get-PnPTenantDeletedSite": { Url: "string", DeletionTime: "datetime" },
  "Get-PnPBrowserIdleSignout": { Enabled: "bool", WarnAfter: "timespan", SignOutAfter: "timespan" },
} as const;

// Static script: the token enters only through stdin and never appears in output. The job names which of the four fixed
// commands to run; nothing else from the caller reaches PowerShell.
export const SHAREPOINT_COLLECTOR_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$out = [ordered]@{ stage = 'runtime'; runtime = $null; moduleVersion = $null; commandAllowlist = 'not_checked'; connected = $false; serviceUser = 'not_attempted'; serviceUserFailure = $null; detailedListing = $null; deletedLimitParameter = $null; responses = [ordered]@{}; readFailures = [ordered]@{}; disconnected = $false; failure = $null }
$maxSites = ${MAX_SHAREPOINT_SITES}
$enumPrefix = 'Microsoft.Online.SharePoint.TenantManagement.'
$sharingEnumPrefix = 'Microsoft.SharePoint.Client.Sharing.'
$fields = '${JSON.stringify(FIELD_TYPES)}' | ConvertFrom-Json
$known = @(${COMMANDS.map(command => `'${command}'`).join(", ")})

function Get-TypeName($value) {
    $name = $value.GetType().FullName
    if ($name -match '^[A-Za-z0-9_.]{1,160}$') { $name } else { 'other' }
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
    $class = if ($status -eq 401 -or $text -match '(?i)invalid.?token|token.{0,40}(expired|invalid)|insufficient.claims|claims challenge|conditional access') { 'unauthorized' }
        elseif (@($types -match 'ServerUnauthorizedAccessException').Count -gt 0 -or $status -eq 403 -or $text -match '(?i)access (is )?denied|forbidden') { 'access_denied' }
        elseif ($text -match '(?i)unauthori[sz]ed') { 'unauthorized' }
        elseif (@($types -match 'CommandNotFoundException|ParameterBindingException').Count -gt 0) { 'command_unavailable' }
        else { 'failed' }
    [ordered]@{ class = $class; httpStatus = $status; types = @($types) }
}

# One allowlisted property set per record. Missing (or not loaded) is left out, null stays null, a value of the
# expected type is kept, and any other shape is left out and its property name added to $unexpected.
function Convert-Record($item, $spec, $unexpected) {
    $record = [ordered]@{}
    foreach ($entry in $spec.PSObject.Properties) {
        $name = $entry.Name
        $kind = [string]$entry.Value
        $property = $item.PSObject.Properties[$name]
        if ($null -eq $property) { continue }
        try { $value = $property.Value } catch { continue }
        if ($null -eq $value) { $record[$name] = $null; continue }
        $ok = $true
        if ($kind -ceq 'string') {
            if ($value -is [string] -and $value.Length -le 2048) { $record[$name] = $value } else { $ok = $false }
        } elseif ($kind -ceq 'bool') {
            if ($value -is [bool]) { $record[$name] = $value } else { $ok = $false }
        } elseif ($kind -ceq 'int') {
            if ($value -is [long] -or $value -is [int]) { $record[$name] = [long]$value } else { $ok = $false }
        } elseif ($kind -ceq 'label') {
            if ($value -is [string] -and $value.Length -le 2048) { $record[$name] = $value }
            elseif ($value -is [guid]) { $record[$name] = $value.ToString() } else { $ok = $false }
        } elseif ($kind -ceq 'guid') {
            if ($value -is [guid]) { $record[$name] = $value.ToString('D') } else { $ok = $false }
        } elseif ($kind -ceq 'count') {
            # A list of strings (for example security group IDs): only the number of entries is kept.
            if ($value -is [System.Collections.Generic.IList[string]] -and $value.Count -le 100000) { $record[$name] = [long]$value.Count } else { $ok = $false }
        } elseif ($kind -ceq 'timespan') {
            if ($value -is [timespan]) { $record[$name] = [ordered]@{ type = 'System.TimeSpan'; value = $value.ToString('c') } } else { $ok = $false }
        } elseif ($kind -ceq 'datetime') {
            if ($value -is [datetime]) {
                # A time zone is stated only when the value carries one; Unspecified stays unzoned, never assumed UTC.
                $text = if ($value.Kind -eq [DateTimeKind]::Unspecified) { $value.ToString('yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) }
                    else { $value.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ss'Z'", [Globalization.CultureInfo]::InvariantCulture) }
                $record[$name] = [ordered]@{ type = 'System.DateTime'; value = $text }
            } else { $ok = $false }
        } elseif ($kind.StartsWith('enum:') -or $kind.StartsWith('sharing-enum:')) {
            $expected = if ($kind.StartsWith('enum:')) { $enumPrefix + $kind.Substring(5) } else { $sharingEnumPrefix + $kind.Substring(13) }
            if ($value -is [Enum] -and $value.GetType().FullName -ceq $expected -and [Enum]::IsDefined($value.GetType(), $value)) {
                $record[$name] = [ordered]@{ type = $expected; value = $value.ToString() }
            } else { $ok = $false }
        } else { $ok = $false }
        if (-not $ok) { [void]$unexpected.Add($name) }
    }
    $record
}

function Get-ReadStatus($failure) {
    switch ($failure.class) { 'access_denied' { 'permission_denied' } 'unauthorized' { 'permission_denied' } 'command_unavailable' { 'unsupported' } default { 'retrieval_failed' } }
}

function Invoke-Read([string]$command, [scriptblock]$read, [int]$limit) {
    $unexpected = [System.Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
    try {
        $items = @(& $read)
        $records = @(foreach ($item in @($items | Select-Object -First $limit)) { Convert-Record $item $fields.$command $unexpected })
        $out.responses[$command] = [ordered]@{ status = $(if ($records.Count -eq 0) { 'empty' } else { 'captured' }); records = $records; truncated = ($items.Count -gt $limit); unexpected = @($unexpected) }
    } catch {
        $failure = Get-Failure $_
        $out.readFailures[$command] = $failure
        $out.responses[$command] = [ordered]@{ status = (Get-ReadStatus $failure); records = @(); truncated = $false; unexpected = @() }
    }
}

try {
    $job = [Console]::In.ReadToEnd() | ConvertFrom-Json
    if (-not ($job.token -is [string]) -or $job.token.Length -eq 0 -or $job.token.Length -gt 16000 -or
        -not ($job.adminUrl -is [string]) -or $job.adminUrl -cnotmatch '^https://[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$' -or
        -not ($job.upn -is [string]) -or $job.upn -cnotmatch '^[^@\s]{1,128}@[^@\s]{1,253}$') { throw 'Invalid collection job.' }
    $commands = @($job.commands)
    if ($commands.Count -eq 0 -or $commands.Count -gt $known.Count -or @($commands | Sort-Object -Unique).Count -ne $commands.Count -or
        @($commands | Where-Object { -not ($_ -is [string]) -or $known -cnotcontains $_ }).Count -gt 0) { throw 'Invalid collection job.' }
    $out.stage = 'import'
    $out.runtime = "$($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)"
    if ($PSVersionTable.PSEdition -ne 'Core') { throw [System.PlatformNotSupportedException]::new('PowerShell 7 is required.') }
    # PnP.PowerShell installs for the current user under Documents\PowerShell\Modules.
    $documents = [Environment]::GetFolderPath('MyDocuments')
    $env:PSModulePath = (@((Join-Path $documents 'PowerShell\Modules'), $env:PSModulePath) -join [IO.Path]::PathSeparator)
    # Load the built-in modules this script uses, then turn off module auto-loading, so that no command outside those
    # imported here can be loaded later in this process.
    Microsoft.PowerShell.Core\Import-Module Microsoft.PowerShell.Utility, Microsoft.PowerShell.Management -ErrorAction Stop
    $PSModuleAutoLoadingPreference = 'None'
    # The validated allowlist: no Set-, New-, Add- or Remove- command is ever loaded, and the reads stop unless exactly
    # these PnP commands are visible.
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
    # SharePoint's own view of the signed-in user. Only one response object carrying one well-formed UPN string equal
    # to the approved operator counts; anything else stops before any read.
    try {
        $me = Invoke-PnPSPRestMethod -Method Get -Url '/_api/web/currentuser?$select=UserPrincipalName' -ErrorAction Stop
        $property = if ($null -ne $me -and -not ($me -is [array])) { $me.PSObject.Properties['UserPrincipalName'] } else { $null }
        $value = if ($null -ne $property) { $property.Value } else { $null }
        $out.serviceUser = if ($me -is [array]) { 'invalid' }
            elseif ($null -eq $value -or ($value -is [string] -and $value.Length -eq 0)) { 'unavailable' }
            elseif (-not ($value -is [string]) -or $value -cnotmatch '^[^@\s]{1,128}@[^@\s]{1,253}$') { 'invalid' }
            elseif ($value -ieq $job.upn) { 'matched' } else { 'mismatch' }
    } catch {
        $out.serviceUser = 'failed'
        $out.serviceUserFailure = Get-Failure $_
    }
    if ($out.serviceUser -eq 'mismatch') {
        $out.stage = 'identity-mismatch'
    } elseif ($out.serviceUser -ne 'matched') {
        $out.stage = 'identity-unverified'
    } else {
        $out.stage = 'read'
        if ($commands -ccontains 'Get-PnPTenant') { Invoke-Read 'Get-PnPTenant' { Get-PnPTenant -ErrorAction Stop } 1 }
        if ($commands -ccontains 'Get-PnPTenantSite') {
            # The full site list (PnP pages through it; personal OneDrive sites are not requested). -Detailed populates
            # the per-site sharing, access and label values, which a listing without it can return as defaults.
            $siteCommand = Get-Command Get-PnPTenantSite -ErrorAction SilentlyContinue
            $detailedParameter = if ($null -ne $siteCommand) { $siteCommand.Parameters['Detailed'] } else { $null }
            $out.detailedListing = $null -ne $detailedParameter -and $detailedParameter.ParameterType -eq [System.Management.Automation.SwitchParameter]
            if ($out.detailedListing) { Invoke-Read 'Get-PnPTenantSite' { Get-PnPTenantSite -Detailed -ErrorAction Stop } $maxSites }
            else { Invoke-Read 'Get-PnPTenantSite' { Get-PnPTenantSite -ErrorAction Stop } $maxSites }
            $out.responses['Get-PnPTenantSite']['detailed'] = [bool]$out.detailedListing
        }
        if ($commands -ccontains 'Get-PnPTenantDeletedSite') {
            # Deleted sites only with a numeric -Limit (UInt32 in PnP 3.5.0): one more than the cap shows truncation.
            $deletedCommand = Get-Command Get-PnPTenantDeletedSite -ErrorAction SilentlyContinue
            $limitParameter = if ($null -ne $deletedCommand) { $deletedCommand.Parameters['Limit'] } else { $null }
            $out.deletedLimitParameter = if ($null -eq $limitParameter) { 'absent' }
                elseif ($limitParameter.ParameterType -in @([int], [uint32], [long], [uint64])) { 'number' } else { 'other' }
            if ($out.deletedLimitParameter -eq 'number') {
                Invoke-Read 'Get-PnPTenantDeletedSite' { Get-PnPTenantDeletedSite -Limit ($maxSites + 1) -ErrorAction Stop } $maxSites
            } else {
                $out.responses['Get-PnPTenantDeletedSite'] = [ordered]@{ status = 'unsupported'; records = @(); truncated = $false; unexpected = @() }
            }
        }
        if ($commands -ccontains 'Get-PnPBrowserIdleSignout') { Invoke-Read 'Get-PnPBrowserIdleSignout' { Get-PnPBrowserIdleSignout -ErrorAction Stop } 1 }
        $out.stage = 'complete'
    }
} catch {
    $out.failure = Get-Failure $_
} finally {
    if ($out.connected) {
        try { Disconnect-PnPOnline -ErrorAction Stop; $out.disconnected = $true } catch { $out.disconnected = $false }
    }
}
[Console]::Out.Write(($out | ConvertTo-Json -Depth 10 -Compress))
`;

// Encoded as -EncodedCommand (UTF-16, then base64), the script exceeds Windows' 32,767-character command line, and the
// process cannot start (ENAMETOOLONG; first live run, 2026-12-16). As for the larger workers in mail-flow.ts, the
// unchanged script travels gzip-compressed inside this short launcher; the token still enters only through stdin.
// .NET constructors instead of New-Object: no cmdlet runs before the script's own module hardening.
export const SHAREPOINT_COLLECTOR_LAUNCHER =
  `$bytes=[Convert]::FromBase64String('${gzipSync(Buffer.from(SHAREPOINT_COLLECTOR_SCRIPT, "utf8")).toString("base64")}');`
  + "$stream=[IO.MemoryStream]::new($bytes);"
  + "$gzip=[IO.Compression.GzipStream]::new($stream,[IO.Compression.CompressionMode]::Decompress);"
  + "$reader=[IO.StreamReader]::new($gzip,[Text.Encoding]::UTF8);"
  + "$source=$reader.ReadToEnd();$reader.Dispose();$gzip.Dispose();$stream.Dispose();"
  + "& ([ScriptBlock]::Create($source))";

// stopsAll: another tenant, operator or token owner was seen. A combined export then stops too; every other failure can
// leave out SharePoint & OneDrive only.
export class SharePointCollectionError extends Error {
  constructor(readonly status: number, message: string, readonly stopsAll = false) { super(message); }
}

export type SharePointCollectionJob = { token: string; adminUrl: string; upn: string; commands: string[] };
export type SharePointCollectionWorker = (job: SharePointCollectionJob, signal?: AbortSignal) => Promise<unknown>;
type ReleaseToken = <T>(task: (token: string, identity: AdminIdentity) => Promise<T>) => Promise<T>;
type Log = (line: string) => void;

// Local: the same fixed PowerShell 7 locations and reduced environment as the validated SharePoint diagnostics.
export const runSharePointCollectionWorker: SharePointCollectionWorker = async (job, signal) => {
  if (m365Runtime() === "hosted") return runHostedWorker(job, signal);
  const powershell = teamsPowerShellPath();
  if (!powershell) return { workerError: "runtime-unavailable" };
  const env: NodeJS.ProcessEnv = { NODE_ENV: "development", POWERSHELL_TELEMETRY_OPTOUT: "1", POWERSHELL_UPDATECHECK: "Off",
    PNPPOWERSHELL_UPDATECHECK: "Off", PNPPOWERSHELL_DISABLETELEMETRY: "true" };
  for (const key of ["SystemRoot", "SystemDrive", "windir", "PATH", "PSModulePath", "USERPROFILE", "LOCALAPPDATA",
    "APPDATA", "TEMP", "TMP", "ProgramData", "ProgramFiles", "ProgramFiles(x86)"]) env[key] = process.env[key];
  return startWorker(powershell, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned",
    "-EncodedCommand", Buffer.from(SHAREPOINT_COLLECTOR_LAUNCHER, "utf16le").toString("base64")],
  { env, windowsHide: true, signal }, job);
};

// Hosted: one worker at a time for the whole site, so the released token can wait here. It is not used when it could
// expire before the worker's own time limit.
async function runHostedWorker(job: SharePointCollectionJob, signal?: AbortSignal) {
  const { HostedWorkerError, withHostedPowerShell } = await import("../hosted-worker");
  try {
    return await withHostedPowerShell(shell => {
      const expires = decodeTokenClaims(job.token)?.exp;
      if (typeof expires !== "number" || expires * 1000 < Date.now() + SHAREPOINT_COLLECTION_TIMEOUT_MS) {
        throw new SharePointCollectionError(503, "The server was busy for too long and the SharePoint authorization is about "
          + "to expire. Nothing was read. Generate again.");
      }
      return startWorker(shell.executable, shell.args(Buffer.from(SHAREPOINT_COLLECTOR_LAUNCHER, "utf16le").toString("base64")),
        { ...shell.options, signal }, job);
    }, signal);
  } catch (cause) {
    if (cause instanceof HostedWorkerError) throw new SharePointCollectionError(503, cause.message);
    throw cause;
  }
}

const startWorker = (executable: string, args: string[], options: ExecFileOptions,
  job: SharePointCollectionJob) => new Promise<unknown>(settle => {
  let child: ReturnType<typeof execFile>;
  // Hosted (killSignal is set): Node.js reports an abort before the process has ended, and the private folder is removed
  // when this settles, so wait for the end.
  const resolve = (output: unknown) => options.killSignal && child?.exitCode === null && child.signalCode === null
    ? void child.once("close", () => settle(output)) : settle(output);
  try {
    child = execFile(executable, args, { ...options, timeout: SHAREPOINT_COLLECTION_TIMEOUT_MS, maxBuffer: MAX_OUTPUT + 64 * 1024 },
    (error, stdout) => {
      const failure = error as (Error & { code?: unknown; killed?: boolean }) | null;
      try {
        const parsed: unknown = JSON.parse(String(stdout).trim());
        if (!error) return resolve(parsed);
      } catch { /* reported below */ }
      // Worker-level failure: only the kind of failure, the exit code and a system error code; never the output itself.
      resolve({ workerError: failure?.killed ? "timeout" : failure ? "exit" : "unparseable-output",
        exitCode: typeof failure?.code === "number" ? failure.code : null, errorCode: systemErrorCode(failure) });
    });
  } catch (cause) {
    // Windows refused to start the process (for example ENAMETOOLONG): nothing ran and the job was never written.
    return settle({ workerError: "spawn", errorCode: systemErrorCode(cause) });
  }
  child.stdin?.on("error", () => {});
  child.stdin?.end(JSON.stringify(job), "utf8");
});

// The commands the selected categories need, each once, in a fixed order.
export function sharePointCommands(selected: readonly string[]) {
  return COMMANDS.filter(command => selected.some(category =>
    (SHAREPOINT_SOURCES[category as keyof typeof SHAREPOINT_SOURCES] as readonly string[] | undefined)?.includes(command)));
}

const record = (value: unknown) => value && typeof value === "object" && !Array.isArray(value)
  ? value as Record<string, unknown> : null;
// A Node.js system error code (for example ENAMETOOLONG or ENOENT) or the error's class name: fixed identifiers only,
// never an error message, which could carry a path or data.
function systemErrorCode(cause: unknown) {
  const code = record(cause)?.code;
  return typeof code === "string" && /^[A-Z][A-Z0-9_]{1,31}$/.test(code) ? code : null;
}
function errorClass(cause: unknown) {
  const name = cause && typeof cause === "object" ? (cause as { constructor?: { name?: unknown } }).constructor?.name : null;
  return typeof name === "string" && /^[A-Za-z]{1,40}$/.test(name) ? name : "other";
}
const TYPE_NAME = /^[A-Za-z0-9_.]{1,160}$/;
const CLASSES = new Set(["access_denied", "unauthorized", "command_unavailable", "failed"]);

function failureSummary(value: unknown) {
  const v = record(value);
  if (!v) return null;
  return { class: typeof v.class === "string" && CLASSES.has(v.class) ? v.class : "failed",
    httpStatus: Number.isSafeInteger(v.httpStatus) ? v.httpStatus : null,
    types: Array.isArray(v.types) ? v.types.slice(0, 4).map(type => typeof type === "string" && TYPE_NAME.test(type)
      ? type : "other") : [] };
}

// How many sites returned each form of owner: which form SharePoint uses for a site is not documented, and it decides
// whether the report can name the Primary admin. Counts only, never an owner.
function ownerForms(records: unknown[]) {
  const form = (site: Record<string, unknown>, key: string) => {
    if (!Object.hasOwn(site, key)) return "missing";
    const value = typeof site[key] === "string" ? site[key].trim().toLowerCase() : "";
    const group = typeof site.GroupId === "string" ? site.GroupId.toLowerCase() : "none";
    if (!value) return "blank";
    if (value.endsWith(`${group}_o`)) return "own-group-owners";
    if (value.endsWith(group)) return "own-group";
    return value.startsWith("i:0#.f|membership|") ? "user-claim" : value.includes("|") ? "other-claim" : "plain";
  };
  return Object.fromEntries(["OwnerName", "OwnerEmail", "Owner", "OwnerLoginName"].map(key => {
    const counts: Record<string, number> = {};
    for (const item of records) {
      const name = form(record(item) ?? {}, key);
      counts[name] = (counts[name] ?? 0) + 1;
    }
    return [key, counts];
  }));
}

// One sanitized [sharepoint-worker] line per collection: stage, flags, versions, per-command status and record counts,
// unexpected property names (allowlisted names only), owner forms and failure classes. Never a value, URL, title, owner or token.
function workerSummary(result: Record<string, unknown> | null, commands: readonly string[]) {
  const responses = record(result?.responses) ?? {};
  const failures = record(result?.readFailures) ?? {};
  const fixed = (value: unknown, allowed: string[]) => typeof value === "string" && allowed.includes(value) ? value : null;
  return JSON.stringify({ stage: fixed(result?.stage, ["runtime", "import", "connect", "identity", "identity-mismatch",
    "identity-unverified", "read", "complete"]),
  runtime: typeof result?.runtime === "string" && /^(Core|Desktop) \d+\.\d+(\.\d+)?$/.test(result.runtime) ? result.runtime : null,
  moduleVersion: typeof result?.moduleVersion === "string" && /^\d+(\.\d+){0,3}$/.test(result.moduleVersion)
    ? result.moduleVersion : null,
  commandAllowlist: fixed(result?.commandAllowlist, ["verified", "mismatch", "not_checked"]),
  connected: result?.connected === true,
  serviceUser: fixed(result?.serviceUser, ["not_attempted", "matched", "mismatch", "unavailable", "invalid", "failed"]),
  serviceUserFailure: failureSummary(result?.serviceUserFailure),
  detailedListing: typeof result?.detailedListing === "boolean" ? result.detailedListing : null,
  deletedLimitParameter: fixed(result?.deletedLimitParameter, ["number", "absent", "other"]),
  reads: Object.fromEntries(commands.map(command => {
    const response = record(responses[command]);
    const fields = Object.keys(FIELD_TYPES[command as keyof typeof FIELD_TYPES] ?? {});
    return [command, response ? { status: fixed(response.status, [...STATUSES]),
      count: Array.isArray(response.records) ? response.records.length : null, truncated: response.truncated === true,
      unexpected: Array.isArray(response.unexpected) ? response.unexpected.filter(name => fields.includes(name as string)) : [],
      ...(command === "Get-PnPTenantSite" && Array.isArray(response.records) && { ownerForms: ownerForms(response.records) }),
      failure: failureSummary(failures[command]) } : null];
  })),
  disconnected: result?.disconnected === true,
  failure: failureSummary(result?.failure),
  workerError: fixed(result?.workerError, ["runtime-unavailable", "spawn", "timeout", "exit", "unparseable-output"]),
  exitCode: Number.isSafeInteger(result?.exitCode) ? result?.exitCode : null,
  errorCode: systemErrorCode(result ? { code: result.errorCode } : null) });
}

// Fail closed on everything but a complete run: PowerShell 7, the verified allowlist, SharePoint's confirmation of the
// operator, confirmed disconnect, exactly the requested commands in the expected shape, and at least one read accepted.
export function acceptSharePointOutput(output: unknown, commands: readonly string[], capturedAt: string,
  log: Log = line => console.warn(line), reportDenial = false) {
  const result = record(output);
  log(`[sharepoint-worker] ${workerSummary(result, commands)}`);
  if (result?.workerError === "runtime-unavailable" || (result && typeof result.runtime === "string"
      && result.runtime !== "" && !/^Core 7\.\d+/.test(result.runtime))) {
    throw new SharePointCollectionError(503, "SharePoint & OneDrive collection requires PowerShell 7 (pwsh.exe) on this server.");
  }
  if (result?.workerError === "spawn") {
    throw new SharePointCollectionError(502, "The SharePoint & OneDrive collection could not start PowerShell. "
      + "Nothing was read.");
  }
  if (result?.workerError === "timeout") {
    throw new SharePointCollectionError(504, "The SharePoint & OneDrive collection did not finish within the time limit. "
      + "Nothing was generated.");
  }
  if (!result || result.workerError) {
    throw new SharePointCollectionError(502, "The SharePoint & OneDrive collection could not be completed.");
  }
  if (result.commandAllowlist !== "verified") {
    throw new SharePointCollectionError(502, "The SharePoint & OneDrive collection stopped: the read-only command allowlist "
      + "could not be verified.");
  }
  if (result.connected !== true) {
    throw new SharePointCollectionError(502, "SharePoint did not accept the delegated connection. Nothing was read.");
  }
  if (result.serviceUser === "mismatch") {
    throw new SharePointCollectionError(403, "SharePoint reported a different signed-in user than the approved operator. "
      + "Nothing was read.", true);
  }
  if (result.serviceUser !== "matched") {
    throw new SharePointCollectionError(502, "SharePoint did not confirm the signed-in operator. Nothing was read.");
  }
  if (result.stage !== "complete" || result.disconnected !== true) {
    throw new SharePointCollectionError(502, "The SharePoint & OneDrive collection did not complete.");
  }
  const responses = record(result.responses);
  if (!responses || Object.keys(responses).length !== commands.length || commands.some(command => {
    const value = record(responses[command]);
    const fields = Object.keys(FIELD_TYPES[command as keyof typeof FIELD_TYPES]);
    return !value || Object.keys(value).length !== (command === "Get-PnPTenantSite" ? 5 : 4)
      || !STATUSES.has(String(value.status)) || !Array.isArray(value.records)
      || value.records.length > MAX_SHAREPOINT_SITES || typeof value.truncated !== "boolean"
      || !Array.isArray(value.unexpected) || value.unexpected.some(name => !fields.includes(name as string))
      || (command === "Get-PnPTenantSite" && typeof value.detailed !== "boolean");
  })) {
    throw new SharePointCollectionError(502, "SharePoint returned an incomplete collection.");
  }
  const deniedCommands = [];
  if (reportDenial) {
    const failures = record(result.readFailures);
    for (const command of commands) {
      const failure = record(failures?.[command]);
      if (failure?.class === "unauthorized" || failure?.httpStatus === 401) {
        throw new SharePointCollectionError(403, "SharePoint rejected the delegated token. No document was generated.");
      }
      const response = responses[command] as { status: string; records: unknown[]; truncated: boolean };
      if (response.status === "permission_denied") {
        if (failure?.class !== "access_denied" || failure.httpStatus !== 403 || response.records.length || response.truncated) {
          throw new SharePointCollectionError(502, "SharePoint access could not be verified. No document was generated.");
        }
        deniedCommands.push(command);
      }
    }
  }
  if (!commands.some(command => ["captured", "empty"].includes(String((responses[command] as Record<string, unknown>).status)))
      && deniedCommands.length !== commands.length) {
    throw new SharePointCollectionError(502, "SharePoint did not accept any configuration read for the operator.");
  }
  return { capturedAt, responses: responses as Record<string, Record<string, unknown>>, ...(reportDenial && { deniedCommands }) };
}

function requireSelection(selected: readonly string[]) {
  if (!selected.length || new Set(selected).size !== selected.length
      || selected.some(category => !Object.hasOwn(SHAREPOINT_SOURCES, category))) {
    throw new SharePointCollectionError(400, "Select supported SharePoint & OneDrive categories.");
  }
}

// releaseToken (the On-Behalf-Of result's useToken) releases the verified token once; it goes only into the worker job
// on stdin.
export async function collectSharePoint(releaseToken: ReleaseToken, selected: readonly string[], capturedAt: string,
  worker: SharePointCollectionWorker = runSharePointCollectionWorker, signal?: AbortSignal,
  log: Log = line => console.warn(line), reportDenial = false) {
  requireSelection(selected);
  const commands = sharePointCommands(selected);
  let output: unknown;
  try {
    output = await releaseToken((token, identity) => worker({ token, adminUrl: identity.adminUrl, upn: identity.upn,
      commands: [...commands] }, signal));
  } catch (cause) {
    // The worker reports its own failures; a throw here comes before PowerShell could start (for example the single-use
    // token release, or a hosted server that cannot run it now, which keeps its own status and message). One sanitized
    // line, then a clear refusal instead of the route's generic error.
    log(`[sharepoint-worker] ${JSON.stringify({ stage: "start", workerError: "start-failed", errorClass: errorClass(cause),
      errorCode: systemErrorCode(cause) })}`);
    if (cause instanceof SharePointCollectionError) throw cause;
    throw new SharePointCollectionError(502, "The SharePoint & OneDrive collection could not be started. Nothing was read.");
  }
  return acceptSharePointOutput(output, commands, capturedAt, log, reportDenial);
}
