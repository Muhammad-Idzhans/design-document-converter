/** One-shot, read-only validation of the SharePoint admin center's hidden site list (owner-approved for preparation 2026-12-16). */
// Not a collector: it generates no document, forwards nothing to the backend, creates no History record and is never
// used by Generate. It answers one question before any decision to use the source: does the hidden list behind the
// admin center's Active sites page (DO_NOT_DELETE_SPLIST_TENANTADMIN_AGGREGATED_SITECOLLECTIONS, undocumented by
// Microsoft) hold the seven Active sites columns the generator reports as Not available, and do its values mean what
// the admin center's own export shows? It runs through the existing On-Behalf-Of diagnostic route (obo-diagnostic), behind
// its own default-off server switch, once per server start, with the operator's delegated token from the validated
// On-Behalf-Of path. That token (AllSites.FullControl) is privileged and write-capable: the worker imports only four PnP
// commands and sends GET requests only, to fixed URLs. Site content is never read. The list is asked only for entries on
// the tenant's root SharePoint host, so SharePoint itself leaves out personal OneDrive sites (on the -my host); any that
// arrive regardless are dropped unkept and counted. Values stay in this server process for the comparison and are then
// dropped: the log line and the response carry counts, classes and field types only. See FINAL_CONFIG_M365_PLAN.md.
import { execFile } from "node:child_process";
import { promises as fsPromises } from "node:fs";
import { basename, dirname, isAbsolute, relative as relativePath, resolve as resolvePath, sep } from "node:path";
import { gzipSync } from "node:zlib";
import type { AdminIdentity } from "./admin-auth";
import { MAX_SHAREPOINT_SITES } from "./collector";
import { PNP_POWERSHELL_VERSION } from "./diagnostic";
import { sharePointOboDiagnosticEnabled } from "./obo-auth";
import { teamsPowerShellPath } from "../teams/collector";

// Its own switch, on top of the On-Behalf-Of diagnostic's (local Windows development only, default off).
export function sharePointSiteListValidationEnabled() {
  return sharePointOboDiagnosticEnabled() && process.env.SHAREPOINT_SITE_LIST_VALIDATION === "1";
}

export const SITE_LIST_TITLE = "DO_NOT_DELETE_SPLIST_TENANTADMIN_AGGREGATED_SITECOLLECTIONS";
// The seven Active sites columns the generator cannot fill, and the hidden list's internal field each is expected to
// hold. The names are community-documented, not by Microsoft: expected, never assumed. The validation measures them.
export const SITE_LIST_COLUMNS = [
  { field: "LastActivityOn", column: "Last activity (UTC)", kind: "date" },
  { field: "TimeCreated", column: "Date created", kind: "date" },
  { field: "CreatedBy", column: "Created by", kind: "text" },
  { field: "FileViewedOrEdited", column: "Files viewed or edited", kind: "count" },
  { field: "PageViews", column: "Page views", kind: "count" },
  { field: "PagesVisited", column: "Page visits", kind: "count" },
  { field: "NumOfFiles", column: "Files", kind: "count" },
] as const;
// SiteUrl identifies personal OneDrive entries (dropped) and joins to the site list; SiteId is a second join check.
export const SITE_LIST_FIELDS: readonly string[] = ["SiteUrl", "SiteId", ...SITE_LIST_COLUMNS.map(entry => entry.field)];
// Field types that can be requested by name in $select (a person or lookup field cannot, and is reported instead).
const SELECTABLE_TYPES = ["Text", "Note", "DateTime", "Number", "Integer", "Counter", "Guid", "URL", "Boolean", "Choice"];
const TYPE_CLASSES = new Set([...SELECTABLE_TYPES, "User", "UserMulti", "Lookup", "LookupMulti", "Calculated", "Computed",
  "Currency", "MultiChoice"]);
const LIST_PATH = `/_api/web/lists/GetByTitle('${SITE_LIST_TITLE}')`;
// The two fixed GET requests: the list's definitions of exactly these fields (names and types, no tenant data), then
// the list's items with only the fields that exist and can be selected, only those whose SiteUrl starts with the
// tenant's root SharePoint host (so no personal OneDrive entry is sent), at most one page (no paging).
export const SITE_LIST_SCHEMA_URL = `${LIST_PATH}/fields?$select=InternalName,TypeAsString&$filter=`
  + SITE_LIST_FIELDS.map(name => `InternalName%20eq%20'${name}'`).join("%20or%20");
// The validated admin URL (https://<name>-admin.sharepoint.com) and the tenant's root host derived from it.
const ADMIN_URL = /^https:\/\/[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$/;
export const tenantRootUrl = (adminUrl: unknown) => typeof adminUrl === "string" && ADMIN_URL.test(adminUrl)
  ? adminUrl.replace(/-admin\.sharepoint\.com$/, ".sharepoint.com") : null;
export function siteListItemsUrl(selected: readonly string[], adminUrl: string) {
  const root = tenantRootUrl(adminUrl);
  if (!root) throw new Error("Invalid admin URL.");
  return `${LIST_PATH}/items?$select=${selected.join(",")}&$filter=startswith(SiteUrl,'${root}')&$top=${MAX_SHAREPOINT_SITES}`;
}
export const SITE_LIST_TIMEOUT_MS = 120_000;
const MAX_OUTPUT = 8 * 1024 * 1024;
const psText = (value: string) => `'${value.replaceAll("'", "''")}'`;

// Static script: the token enters only through stdin and never appears in output. The hardening of the validated
// SharePoint workers (diagnostic.ts, collector.ts), with a narrower allowlist: PowerShell 7 only; built-in modules
// imported explicitly, then module auto-loading turned off; PnP.PowerShell imported with exactly four commands, which
// must match; SharePoint's own confirmation of the approved operator before any read. Invoke-PnPSPRestMethod is called
// with -Method Get only, -Raw (one response, no automatic paging) and fixed URLs; ConvertFrom-Json -DateKind String keeps
// dates as returned. The items request carries a fixed filter on the tenant's root host (derived from the validated admin
// URL), and is not sent at all unless SiteUrl is a plain text field that SharePoint can filter. Should any personal
// OneDrive entry, other host or entry without a site URL arrive regardless, it is dropped before any field is projected;
// only their numbers are kept.
export const SITE_LIST_WORKER_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$out = [ordered]@{ stage = 'runtime'; runtime = $null; moduleVersion = $null; commandAllowlist = 'not_checked'; connected = $false; serviceUser = 'not_attempted'; serviceUserFailure = $null; schema = $null; items = $null; activeSites = $null; disconnected = $false; failure = $null }
$maxSites = ${MAX_SHAREPOINT_SITES}
$wanted = @(${SITE_LIST_FIELDS.map(psText).join(", ")})
$selectableTypes = @(${SELECTABLE_TYPES.map(psText).join(", ")})
$listPath = ${psText(LIST_PATH)}
$schemaUrl = ${psText(SITE_LIST_SCHEMA_URL)}
$accept = 'application/json;odata=nometadata'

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
    $class = if ($text -match '(?i)SPQueryThrottledException|list view threshold') { 'list_view_threshold' }
        elseif (@($types -match 'ServerUnauthorizedAccessException').Count -gt 0 -or $status -eq 403 -or $text -match '(?i)access (is )?denied|forbidden') { 'access_denied' }
        elseif ($status -eq 401 -or $text -match '(?i)unauthori[sz]ed|invalid.?token|token.{0,40}(expired|invalid)') { 'unauthorized' }
        elseif (@($types -match 'CommandNotFoundException|ParameterBindingException').Count -gt 0) { 'command_unavailable' }
        else { 'failed' }
    [ordered]@{ class = $class; httpStatus = $status; types = @($types) }
}

# One fixed GET, returned as one raw response (no automatic paging) and parsed here.
function Invoke-FixedGet([string]$url) {
    $raw = Invoke-PnPSPRestMethod -Method Get -Url $url -Accept $accept -Raw -ErrorAction Stop
    if (-not ($raw -is [string]) -or $raw.Length -gt 8388608) { throw [System.IO.InvalidDataException]::new('Unexpected response shape.') }
    $parsed = ConvertFrom-Json -InputObject $raw -DateKind String -Depth 8 -ErrorAction Stop
    if ($null -eq $parsed -or $parsed -is [array] -or $null -eq $parsed.PSObject.Properties['value']) { throw [System.IO.InvalidDataException]::new('Unexpected response shape.') }
    $parsed
}

# The entry's site URL (text, or a URL field's Url), or null when there is no usable one.
function Get-SiteUrl($item) {
    $property = $item.PSObject.Properties['SiteUrl']
    if ($null -eq $property) { return $null }
    $value = $property.Value
    if ($value -is [System.Management.Automation.PSCustomObject] -and $null -ne $value.PSObject.Properties['Url']) { $value = $value.Url }
    if ($value -is [string] -and $value.Length -le 2048 -and $value -match '^https://[^/\s]+') { return $value }
    $null
}

# Allowlisted fields only. Text (at most 2,048 characters), numbers, true or false and null are kept as returned; a URL
# field is reduced to its Url text; any other shape is left out and its field name noted.
function Convert-Item($item, [string[]]$names, $unexpected) {
    $record = [ordered]@{}
    foreach ($name in $names) {
        $property = $item.PSObject.Properties[$name]
        if ($null -eq $property) { continue }
        $value = $property.Value
        if ($null -eq $value) { $record[$name] = $null }
        elseif ($value -is [string]) { if ($value.Length -le 2048) { $record[$name] = $value } else { [void]$unexpected.Add($name) } }
        elseif ($value -is [bool]) { $record[$name] = $value }
        elseif ($value -is [long] -or $value -is [int]) { $record[$name] = [long]$value }
        elseif ($value -is [double] -or $value -is [decimal]) { $record[$name] = [double]$value }
        elseif ($value -is [System.Management.Automation.PSCustomObject] -and $null -ne $value.PSObject.Properties['Url'] -and $value.Url -is [string] -and $value.Url.Length -le 2048) { $record[$name] = $value.Url }
        else { [void]$unexpected.Add($name) }
    }
    $record
}

try {
    $job = [Console]::In.ReadToEnd() | ConvertFrom-Json
    if (-not ($job.token -is [string]) -or $job.token.Length -eq 0 -or $job.token.Length -gt 16000 -or
        -not ($job.adminUrl -is [string]) -or $job.adminUrl -cnotmatch '^https://[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$' -or
        -not ($job.upn -is [string]) -or $job.upn -cnotmatch '^[^@\s]{1,128}@[^@\s]{1,253}$') { throw 'Invalid validation job.' }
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
    # Four commands only: connect, disconnect, the site list and GET requests. No Set-, New-, Add- or Remove- command is
    # ever loaded, and nothing runs unless exactly these PnP commands are visible.
    $allowed = @('Connect-PnPOnline', 'Disconnect-PnPOnline', 'Get-PnPTenantSite', 'Invoke-PnPSPRestMethod')
    Import-Module PnP.PowerShell -RequiredVersion '${PNP_POWERSHELL_VERSION}' -Cmdlet $allowed -ErrorAction Stop
    $visible = @(Get-Command -Module PnP.PowerShell -ErrorAction SilentlyContinue | ForEach-Object Name | Sort-Object -Unique)
    $out.commandAllowlist = if (($visible -join ',') -ceq ((@($allowed) | Sort-Object) -join ',')) { 'verified' } else { 'mismatch' }
    if ($out.commandAllowlist -ne 'verified') { throw [System.InvalidOperationException]::new('Unexpected PnP commands are available.') }
    $out.moduleVersion = [string](Get-Module PnP.PowerShell | Select-Object -First 1).Version
    # The GET requests need -Raw (one response, no automatic paging) and -Accept: without them, nothing connects.
    $rest = Get-Command Invoke-PnPSPRestMethod -ErrorAction Stop
    if (-not $rest.Parameters.ContainsKey('Raw') -or -not $rest.Parameters.ContainsKey('Accept')) { throw [System.Management.Automation.PSNotSupportedException]::new('Invoke-PnPSPRestMethod lacks -Raw or -Accept.') }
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
        # The list's own definitions of the requested fields: which exist, and of what type.
        $out.stage = 'schema'
        $present = [ordered]@{}
        try {
            $schema = Invoke-FixedGet $schemaUrl
            foreach ($field in @($schema.value)) {
                if ($null -eq $field -or -not ($field -is [System.Management.Automation.PSCustomObject])) { continue }
                $nameProperty = $field.PSObject.Properties['InternalName']
                $typeProperty = $field.PSObject.Properties['TypeAsString']
                if ($null -eq $nameProperty -or $null -eq $typeProperty -or -not ($nameProperty.Value -is [string]) -or -not ($typeProperty.Value -is [string])) { continue }
                if ($wanted -ccontains $nameProperty.Value -and -not $present.Contains($nameProperty.Value)) { $present[$nameProperty.Value] = $typeProperty.Value }
            }
            $out.schema = [ordered]@{ status = 'succeeded'; fields = $present; failure = $null }
        } catch {
            $out.schema = [ordered]@{ status = 'failed'; fields = [ordered]@{}; failure = (Get-Failure $_) }
        }
        # The items: only fields that exist and can be selected, in the fixed order. SiteUrl is required, and must be a
        # plain text field, so that SharePoint itself returns only entries on the tenant's root host: personal OneDrive
        # sites (on the -my host) are then never sent. Otherwise the items are not requested at all.
        $out.stage = 'items'
        $rootUrl = $job.adminUrl -creplace '-admin\.sharepoint\.com$', '.sharepoint.com'
        $selected = @($wanted | Where-Object { $present.Contains($_) -and $selectableTypes -ccontains $present[$_] })
        $items = [ordered]@{ status = 'not_attempted'; reason = $null; selected = $selected; filterApplied = $false; returned = 0; nextLinkPresent = $false; personalSitesExcluded = 0; outsideFilter = 0; withoutSiteUrl = 0; unexpected = @(); records = @(); failure = $null }
        if ($out.schema.status -ne 'succeeded') { $items['reason'] = 'schema-unavailable' }
        elseif ($selected -cnotcontains 'SiteUrl') { $items['reason'] = 'site-url-unavailable' }
        elseif ($present['SiteUrl'] -cne 'Text') { $items['reason'] = 'site-url-not-filterable' }
        else {
            try {
                $items['filterApplied'] = $true
                $response = Invoke-FixedGet ($listPath + '/items?$select=' + ($selected -join ',') + '&$filter=startswith(SiteUrl,''' + $rootUrl + ''')&$top=' + $maxSites)
                $unexpected = [System.Collections.Generic.SortedSet[string]]::new([StringComparer]::Ordinal)
                $records = [System.Collections.Generic.List[object]]::new()
                $values = @($response.value)
                $items['returned'] = $values.Count
                $nextLink = $response.PSObject.Properties['odata.nextLink']
                $items['nextLinkPresent'] = $null -ne $nextLink -and $nextLink.Value -is [string] -and $nextLink.Value.Length -gt 0
                foreach ($item in $values) {
                    $url = if ($null -ne $item -and $item -is [System.Management.Automation.PSCustomObject]) { Get-SiteUrl $item } else { $null }
                    # A second check, should the filter not be honoured: nothing without a site URL, no personal OneDrive
                    # site and nothing outside the root host is kept; each is dropped here, before any field is projected.
                    if ($null -eq $url) { $items['withoutSiteUrl'] += 1; continue }
                    if ($url -match '^https://[^/]+-my\.sharepoint\.com/personal/') { $items['personalSitesExcluded'] += 1; continue }
                    if (-not ($url -eq $rootUrl -or $url.StartsWith($rootUrl + '/', [StringComparison]::OrdinalIgnoreCase))) { $items['outsideFilter'] += 1; continue }
                    if ($records.Count -lt $maxSites) { $records.Add((Convert-Item $item $selected $unexpected)) }
                }
                $items['records'] = @($records)
                $items['unexpected'] = @($unexpected)
                $items['status'] = if ($values.Count -eq 0) { 'empty' } else { 'succeeded' }
            } catch {
                $items['status'] = 'failed'
                $items['failure'] = Get-Failure $_
            }
        }
        $out.items = $items
        # The site list the generator uses (personal OneDrive sites are not requested): URL, site ID and site template
        # only (the template, already read by the collector, tells which sites Microsoft leaves off the Active sites
        # page), to measure how much of it the hidden list and the export cover.
        $out.stage = 'active-sites'
        $active = [ordered]@{ status = 'not_attempted'; truncated = $false; records = @(); failure = $null }
        try {
            $sites = @(Get-PnPTenantSite -ErrorAction Stop)
            $active['records'] = @(foreach ($site in @($sites | Select-Object -First $maxSites)) {
                $urlProperty = $site.PSObject.Properties['Url']
                $idProperty = $site.PSObject.Properties['SiteId']
                $templateProperty = $site.PSObject.Properties['Template']
                [ordered]@{ Url = $(if ($null -ne $urlProperty -and $urlProperty.Value -is [string] -and $urlProperty.Value.Length -le 2048) { $urlProperty.Value } else { $null })
                    SiteId = $(if ($null -ne $idProperty -and $idProperty.Value -is [guid]) { $idProperty.Value.ToString('D') } else { $null })
                    Template = $(if ($null -ne $templateProperty -and $templateProperty.Value -is [string] -and $templateProperty.Value -cmatch '^[A-Za-z0-9_]{1,60}#\d{1,4}$') { $templateProperty.Value } else { $null }) }
            })
            $active['truncated'] = $sites.Count -gt $maxSites
            $active['status'] = if ($sites.Count -eq 0) { 'empty' } else { 'succeeded' }
        } catch {
            $active['status'] = 'failed'
            $active['failure'] = Get-Failure $_
        }
        $out.activeSites = $active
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

// As for the collector: the script travels gzip-compressed inside a short launcher, so that the encoded command stays
// under Windows' command-line limit; the token still enters only through stdin.
export const SITE_LIST_WORKER_LAUNCHER =
  `$bytes=[Convert]::FromBase64String('${gzipSync(Buffer.from(SITE_LIST_WORKER_SCRIPT, "utf8")).toString("base64")}');`
  + "$stream=[IO.MemoryStream]::new($bytes);"
  + "$gzip=[IO.Compression.GzipStream]::new($stream,[IO.Compression.CompressionMode]::Decompress);"
  + "$reader=[IO.StreamReader]::new($gzip,[Text.Encoding]::UTF8);"
  + "$source=$reader.ReadToEnd();$reader.Dispose();$gzip.Dispose();$stream.Dispose();"
  + "& ([ScriptBlock]::Create($source))";

export type SiteListJob = { token: string; adminUrl: string; upn: string };
export type SiteListWorker = (job: SiteListJob, signal?: AbortSignal) => Promise<unknown>;
type ReleaseToken = <T>(task: (token: string, identity: AdminIdentity) => Promise<T>) => Promise<T>;
type Log = (line: string) => void;

const record = (value: unknown) => value && typeof value === "object" && !Array.isArray(value)
  ? value as Record<string, unknown> : null;
// A Node.js system error code (for example ENOENT) only, never an error message.
const systemErrorCode = (cause: unknown) => {
  const code = record(cause)?.code;
  return typeof code === "string" && /^[A-Z][A-Z0-9_]{1,31}$/.test(code) ? code : null;
};

// The same fixed PowerShell 7 locations and reduced environment as the validated SharePoint workers.
export const runSiteListWorker: SiteListWorker = (job, signal) => new Promise(resolve => {
  const powershell = teamsPowerShellPath();
  if (!powershell) return resolve({ workerError: "runtime-unavailable" });
  const env: NodeJS.ProcessEnv = { NODE_ENV: "development", POWERSHELL_TELEMETRY_OPTOUT: "1", POWERSHELL_UPDATECHECK: "Off",
    PNPPOWERSHELL_UPDATECHECK: "Off", PNPPOWERSHELL_DISABLETELEMETRY: "true" };
  for (const key of ["SystemRoot", "SystemDrive", "windir", "PATH", "PSModulePath", "USERPROFILE", "LOCALAPPDATA",
    "APPDATA", "TEMP", "TMP", "ProgramData", "ProgramFiles", "ProgramFiles(x86)"]) env[key] = process.env[key];
  let child: ReturnType<typeof execFile>;
  try {
    child = execFile(powershell, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned",
      "-EncodedCommand", Buffer.from(SITE_LIST_WORKER_LAUNCHER, "utf16le").toString("base64")],
    { env, windowsHide: true, timeout: SITE_LIST_TIMEOUT_MS, maxBuffer: MAX_OUTPUT, signal }, (error, stdout) => {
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
    return resolve({ workerError: "spawn", errorCode: systemErrorCode(cause) });
  }
  child.stdin?.on("error", () => {});
  child.stdin?.end(JSON.stringify(job), "utf8");
});

// ─── The administrator's Active sites export (optional; for the field meanings) ─────────────────────────────────────
// A fresh export from the admin center's Active sites page (Export, .csv), for the same tenant, saved outside the
// repository and named by a server-side setting. Read only after the hidden list was read; compared in memory; never
// copied, stored or logged. The file's last-modified time (when it was saved) measures how fresh it is.
const REFERENCE_MAX_BYTES = 5 * 1024 * 1024;
type ReferenceFile = { status: "not-configured" | "path-refused" | "unreadable" | "too-large" | "not-read" }
  | { status: "loaded"; text: string; modifiedMs: number | null };
type FileSystem = { stat: (file: string) => Promise<{ isFile(): boolean; size: number; mtimeMs?: number }>;
  readFile: (file: string, encoding: "utf8") => Promise<string> };

export async function readReferenceExport(setting: string | undefined = process.env.SHAREPOINT_SITE_LIST_REFERENCE_CSV,
  deps: { fs?: FileSystem; cwd?: string } = {}): Promise<ReferenceFile> {
  const value = setting?.trim() ?? "";
  if (!value) return { status: "not-configured" };
  // The development server runs from nextjs-frontend; the repository is its parent. A file inside it is refused, so
  // that client data cannot end up committed.
  const app = resolvePath(deps.cwd ?? process.cwd());
  const repository = basename(app).toLowerCase() === "nextjs-frontend" ? dirname(app) : app;
  const relative = relativePath(repository.toLowerCase(), resolvePath(value).toLowerCase());
  const inside = relative === "" || (relative.split(sep)[0] !== ".." && !isAbsolute(relative));
  if (!isAbsolute(value) || !/\.csv$/i.test(value) || inside) return { status: "path-refused" };
  const fs = deps.fs ?? fsPromises;
  try {
    const info = await fs.stat(value);
    if (!info.isFile()) return { status: "unreadable" };
    if (info.size > REFERENCE_MAX_BYTES) return { status: "too-large" };
    return { status: "loaded", text: await fs.readFile(value, "utf8"),
      modifiedMs: Number.isFinite(info.mtimeMs) ? info.mtimeMs as number : null };
  } catch {
    return { status: "unreadable" };
  }
}

// RFC 4180 CSV (quoted fields, doubled quotes, CRLF or LF, an optional byte order mark). Null when malformed or too big.
export function parseCsv(text: string, limits = { rows: 10_000, columns: 100 }): string[][] | null {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  let fieldQuoted = false;
  for (let i = text.charCodeAt(0) === 0xfeff ? 1 : 0; i < text.length; i += 1) {
    const c = text[i];
    if (quoted) {
      if (c !== '"') field += c;
      else if (text[i + 1] === '"') { field += '"'; i += 1; } else quoted = false;
    } else if (c === '"' && field === "" && !fieldQuoted) {
      quoted = true;
      fieldQuoted = true;
    } else if (c === ",") {
      row.push(field);
      field = "";
      fieldQuoted = false;
      if (row.length > limits.columns) return null;
    } else if (c === "\n" || c === "\r") {
      if (c === "\r" && text[i + 1] === "\n") i += 1;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      fieldQuoted = false;
      if (rows.length > limits.rows) return null;
    } else {
      field += c;
    }
  }
  if (quoted) return null;
  if (field !== "" || fieldQuoted || row.length) { row.push(field); rows.push(row); }
  return rows.filter(entry => !(entry.length === 1 && entry[0] === ""));
}

// ─── Value classes (no values leave this module) ────────────────────────────────────────────────────────────────────
const GUID = /^\{?[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\}?$/i;
const EMAIL_LIKE = /^[^@\s]+@[^@\s]+\.[^@\s]+$/;
const ISO = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d{1,7})?)?(Z|[+-]\d{2}:?\d{2})?)?$/;
const US_DATE = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:,?\s+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?)?$/;
const DAY_MS = 86_400_000;
const normalUrl = (value: string) => value.trim().toLowerCase().replace(/\/+$/, "");
const normalGuid = (value: string) => value.trim().toLowerCase().replace(/^\{|\}$/g, "");
const TEMPLATE = /^[A-Za-z0-9_]{1,60}#\d{1,4}$/;
// A normalized URL on the given normalized host (the host itself or a path under it).
const onHost = (url: string, host: string) => url === host || url.startsWith(`${host}/`);

// What Microsoft documents the Active sites page as not showing (Manage sites in the SharePoint admin center): these
// site URLs, and sites with these templates (a template ending in # covers each of its configurations). Used only to
// explain why a site in the site list has no row in the export or no entry in the list.
const PAGE_EXCLUDED_PATHS = ["/sites/contenttypehub", "/sites/compliancepolicycenter", "/portal/hub", "/search"];
const PAGE_EXCLUDED_TEMPLATES = ["centraladmin#", "tenantadmin#", "spspers#", "spsmsitehost#", "pointpublishinghub#",
  "pointpublishingpersonal#0", "pointpublishingtopic#0", "teamchannel#0", "teamchannel#1", "cspcontainer#",
  "redirectsite#", "policyctr#", "reviewctr#", "funsite#", "testsite#"];
export function excludedFromActiveSitesPage(url: string | null, template: string | null) {
  const path = url ? normalUrl(url).replace(/^https:\/\/[^/]+/, "") : "";
  if (PAGE_EXCLUDED_PATHS.includes(path) || path.startsWith("/personal/")) return true;
  const name = template?.trim().toLowerCase() ?? "";
  return PAGE_EXCLUDED_TEMPLATES.some(entry => entry.endsWith("#") ? name.startsWith(entry) : name === entry);
}

function stringFormat(value: string) {
  if (!value.trim()) return "empty";
  const iso = value.match(ISO);
  if (iso) return Number(iso[1]) < 1900 ? "min-date" : iso[7] === "Z" ? "iso-utc" : "iso-other";
  if (GUID.test(value)) return "guid";
  if (EMAIL_LIKE.test(value)) return "email-like";
  if (/^https?:\/\//i.test(value)) return "url";
  if (/^\d+$/.test(value)) return "integer-text";
  return "text";
}

function numberFormat(value: number) {
  if (!Number.isFinite(value)) return "other";
  if (value < 0) return "negative";
  if (!Number.isInteger(value)) return "non-integer";
  return value === 0 ? "zero" : "positive-integer";
}

const validDay = (year: number, month: number, day: number) => {
  const time = Date.UTC(year, month - 1, day);
  const date = new Date(time);
  return year >= 1900 && date.getUTCFullYear() === year && date.getUTCMonth() === month - 1 && date.getUTCDate() === day
    ? time / DAY_MS : null;
};

// The day (days since 1970-01-01) of an ISO 8601 value, in UTC when an offset or Z is stated, as written otherwise.
function isoDay(value: string) {
  const m = value.trim().match(ISO);
  if (!m) return null;
  const [, y, mo, d, h = "0", mi = "0", s = "0", zone] = m;
  let time = Date.UTC(Number(y), Number(mo) - 1, Number(d), Number(h), Number(mi), Number(s));
  if (zone && zone !== "Z") {
    const sign = zone.startsWith("-") ? -1 : 1;
    const digits = zone.slice(1).replace(":", "");
    time -= sign * (Number(digits.slice(0, 2)) * 60 + Number(digits.slice(2))) * 60_000;
  }
  return validDay(Number(y), Number(mo), Number(d)) === null ? null : Math.floor(time / DAY_MS);
}

// An exported date: ISO 8601, or month/day/year (with an optional time). form records the date order the text allows;
// dayFirst is the day/month reading, when it differs and is valid, to detect an export in another date order.
function exportDay(value: string): { day: number; dayFirst: number | null; form: string } | null {
  const iso = isoDay(value);
  if (iso !== null) return { day: iso, dayFirst: null, form: "iso" };
  const m = value.trim().match(US_DATE);
  if (!m) return null;
  const day = validDay(Number(m[3]), Number(m[1]), Number(m[2]));
  const swapped = m[1] !== m[2] ? validDay(Number(m[3]), Number(m[2]), Number(m[1])) : null;
  if (day === null && swapped === null) return null;
  if (day === null) return { day: swapped as number, dayFirst: null, form: "day-first-only" };
  return { day, dayFirst: swapped, form: m[1] === m[2] ? "day-equals-month" : swapped === null ? "month-first-only" : "ambiguous" };
}

type Value = string | number | boolean | null | undefined;
type Counts = Record<string, number>;
const bump = (counts: Counts, key: string) => { counts[key] = (counts[key] ?? 0) + 1; };

// Per field, over the kept entries: present, null and missing counts, JSON kinds, value formats and, for dates, how many
// whole days ago the newest value is (a freshness measure only).
function fieldProfile(records: Record<string, Value>[], field: string, now: number) {
  const profile = { present: 0, null: 0, missing: 0, kinds: {} as Counts, formats: {} as Counts,
    newestAgeDays: null as number | null };
  let newest: number | null = null;
  for (const entry of records) {
    if (!Object.hasOwn(entry, field)) { profile.missing += 1; continue; }
    const value = entry[field];
    if (value === null || value === undefined) { profile.null += 1; continue; }
    profile.present += 1;
    bump(profile.kinds, typeof value);
    const format = typeof value === "string" ? stringFormat(value) : typeof value === "number" ? numberFormat(value)
      : "boolean";
    bump(profile.formats, format);
    if (typeof value === "string" && (format === "iso-utc" || format === "iso-other")) {
      const day = isoDay(value);
      if (day !== null && (newest === null || day > newest)) newest = day;
    }
  }
  if (newest !== null && SITE_LIST_COLUMNS.some(entry => entry.field === field && entry.kind === "date")) {
    profile.newestAgeDays = Math.floor(now / DAY_MS) - newest;
  }
  return profile;
}

// One comparison class per matched site and column. Dates compare by day (the export's time zone is not stated);
// counts exactly; Created by ignoring case and repeated spaces. Blank and unreadable values are counted apart.
function compareDate(listValue: Value, exportValue: string, counts: Counts, forms: Counts) {
  const listFormat = typeof listValue === "string" ? stringFormat(listValue) : listValue === null || listValue === undefined
    ? "empty" : "other";
  const listBlank = listFormat === "empty" || listFormat === "min-date";
  const exportBlank = !exportValue.trim();
  if (listBlank && exportBlank) return bump(counts, "bothBlank");
  if (exportBlank) return bump(counts, "exportBlank");
  if (listBlank) return bump(counts, "listBlank");
  const listDay = typeof listValue === "string" ? isoDay(listValue) : null;
  const exported = exportDay(exportValue);
  bump(forms, exported?.form ?? "unreadable");
  if (listDay === null || exported === null) return bump(counts, "unparseable");
  const difference = Math.abs(listDay - exported.day);
  if (difference === 0) return bump(counts, "equal");
  if (difference === 1) return bump(counts, "withinOneDay");
  if (exported.dayFirst !== null && exported.dayFirst === listDay) return bump(counts, "equalIfDayFirst");
  bump(counts, "differs");
}

function compareCount(listValue: Value, exportValue: string, counts: Counts) {
  const listNumber = typeof listValue === "number" && Number.isFinite(listValue) ? listValue
    : typeof listValue === "string" && /^\d+$/.test(listValue.trim()) ? Number(listValue) : null;
  const listBlank = listValue === null || listValue === undefined || (typeof listValue === "string" && !listValue.trim());
  const text = exportValue.replace(/[,\s]/g, "");
  const exportBlank = text === "";
  if (listBlank && exportBlank) return bump(counts, "bothBlank");
  if (exportBlank) return bump(counts, listNumber === 0 ? "exportBlankListZero" : "exportBlankListValue");
  if (listBlank) return bump(counts, "listBlank");
  if (listNumber === null || !/^\d+(\.0+)?$/.test(text)) return bump(counts, "unparseable");
  bump(counts, listNumber === Number(text) ? "equal" : "differs");
}

function compareText(listValue: Value, exportValue: string, counts: Counts, forms: { list: Counts; export: Counts }) {
  const normal = (value: string) => value.replace(/\s+/g, " ").trim().toLowerCase();
  const listText = typeof listValue === "string" ? normal(listValue) : "";
  const exportText = normal(exportValue);
  if (typeof listValue !== "string" && listValue !== null && listValue !== undefined) return bump(counts, "unparseable");
  if (listText) bump(forms.list, EMAIL_LIKE.test(listText) ? "emailLike" : "other");
  if (exportText) bump(forms.export, EMAIL_LIKE.test(exportText) ? "emailLike" : "other");
  if (!listText && !exportText) return bump(counts, "bothBlank");
  if (!exportText) return bump(counts, "exportBlank");
  if (!listText) return bump(counts, "listBlank");
  bump(counts, listText === exportText ? "equal" : "differs");
}

type SiteListEntry = { url: string | null; siteId: string | null; template: string | null };
type ExportContext = { root?: string | null; siteList?: SiteListEntry[] | null };

// The export joined by site URL to the kept entries (does the list cover every row of the export?) and, when given, to
// the site list (is the export complete, and of this tenant?). Counts only.
export function compareWithExport(records: Record<string, Value>[], text: string, context: ExportContext = {}) {
  const rows = parseCsv(text);
  if (!rows || rows.length === 0) return { status: "unreadable" as const };
  const header = rows[0].map(name => name.trim().toLowerCase());
  const at = (name: string) => header.indexOf(name.toLowerCase());
  const urlColumn = at("URL");
  const columns = SITE_LIST_COLUMNS.filter(entry => at(entry.column) >= 0).map(entry => entry.column);
  if (urlColumn < 0) return { status: "unrecognised-columns" as const, columnsFound: columns };
  const root = context.root ? normalUrl(context.root) : null;
  const listByUrl = new Map<string, Record<string, Value>>();
  for (const entry of records) {
    if (typeof entry.SiteUrl === "string" && !listByUrl.has(normalUrl(entry.SiteUrl))) listByUrl.set(normalUrl(entry.SiteUrl), entry);
  }
  // The site list's sites by URL, with their templates.
  const templates = new Map<string, string | null>();
  for (const entry of context.siteList ?? []) if (entry.url && !templates.has(entry.url)) templates.set(entry.url, entry.template);
  const seen = new Set<string>();
  let otherHost = 0;
  const join = { exportRows: rows.length - 1, duplicateExportUrls: 0, withoutUrl: 0, otherHost: null as number | null,
    matched: 0, exportOnly: 0, listOnly: 0, listOnlyExcludedFromActiveSitesPage: 0 };
  // Per column: comparison classes, and the value forms seen (date order of the export; text form on each side).
  const results: Record<string, { counts: Counts; exportDateForms?: Counts; forms?: { list: Counts; export: Counts } }> = {};
  for (const entry of SITE_LIST_COLUMNS) {
    if (at(entry.column) >= 0) results[entry.column] = entry.kind === "text" ? { counts: {}, forms: { list: {}, export: {} } }
      : entry.kind === "date" ? { counts: {}, exportDateForms: {} } : { counts: {} };
  }
  for (const row of rows.slice(1)) {
    const url = normalUrl(row[urlColumn] ?? "");
    if (!/^https:\/\//.test(url)) { join.withoutUrl += 1; continue; }
    if (seen.has(url)) { join.duplicateExportUrls += 1; continue; }
    seen.add(url);
    if (root && !onHost(url, root)) otherHost += 1;
    const listed = listByUrl.get(url);
    if (!listed) { join.exportOnly += 1; continue; }
    join.matched += 1;
    for (const entry of SITE_LIST_COLUMNS) {
      const result = results[entry.column];
      if (!result) continue;
      const exported = row[at(entry.column)] ?? "";
      const value = Object.hasOwn(listed, entry.field) ? listed[entry.field] : undefined;
      if (entry.kind === "date") compareDate(value, exported, result.counts, result.exportDateForms as Counts);
      else if (entry.kind === "count") compareCount(value, exported, result.counts);
      else compareText(value, exported, result.counts, result.forms as { list: Counts; export: Counts });
    }
  }
  if (root) join.otherHost = otherHost;
  const listOnly = [...listByUrl.keys()].filter(url => !seen.has(url));
  join.listOnly = listOnly.length;
  join.listOnlyExcludedFromActiveSitesPage = listOnly
    .filter(url => excludedFromActiveSitesPage(url, templates.get(url) ?? null)).length;
  // Each site the Active sites page should show must have a row; each row must be a site of the site list.
  let siteList = null;
  if (context.siteList) {
    siteList = { sites: templates.size, excludedFromActiveSitesPage: 0, notOnRootHost: 0, notExpectedButInExport: 0,
      expectedInExport: 0, expectedFound: 0, expectedMissing: 0, exportNotInSiteList: 0 };
    for (const [url, template] of templates) {
      const excluded = excludedFromActiveSitesPage(url, template);
      if (excluded || (root && !onHost(url, root))) {
        siteList[excluded ? "excludedFromActiveSitesPage" : "notOnRootHost"] += 1;
        if (seen.has(url)) siteList.notExpectedButInExport += 1;
        continue;
      }
      siteList.expectedInExport += 1;
      siteList[seen.has(url) ? "expectedFound" : "expectedMissing"] += 1;
    }
    siteList.exportNotInSiteList = [...seen].filter(url => !templates.has(url)).length;
  }
  return { status: "compared" as const, columnsFound: columns, join, siteList, columns: results };
}

// ─── Sanitized summary ──────────────────────────────────────────────────────────────────────────────────────────────
const STAGES = ["runtime", "import", "connect", "identity", "identity-mismatch", "identity-unverified", "schema", "items",
  "active-sites", "complete"];
const SERVICE_USER = ["not_attempted", "matched", "mismatch", "unavailable", "invalid", "failed"];
const READ_STATUSES = ["succeeded", "empty", "failed", "not_attempted"];
const CLASSES = new Set(["list_view_threshold", "access_denied", "unauthorized", "command_unavailable", "failed"]);
const ITEM_REASONS = ["schema-unavailable", "site-url-unavailable", "site-url-not-filterable"];
const TYPE_NAME = /^[A-Za-z0-9_.]{1,160}$/;
const WORKER_ERRORS = ["runtime-unavailable", "spawn", "timeout", "exit", "unparseable-output", "start-failed"];
const fixed = (value: unknown, allowed: string[]) => typeof value === "string" && allowed.includes(value) ? value : null;
const count = (value: unknown) => Number.isSafeInteger(value) && (value as number) >= 0 && (value as number) <= 1_000_000
  ? value as number : null;

function failureSummary(value: unknown) {
  const v = record(value);
  if (!v) return null;
  return { class: typeof v.class === "string" && CLASSES.has(v.class) ? v.class : "failed",
    httpStatus: Number.isSafeInteger(v.httpStatus) && (v.httpStatus as number) >= 100 && (v.httpStatus as number) <= 599
      ? v.httpStatus as number : null,
    types: Array.isArray(v.types) ? v.types.slice(0, 4).map(type => typeof type === "string" && TYPE_NAME.test(type)
      ? type : "other") : [] };
}

// Only allowlisted field names and value kinds; anything else from the worker is ignored.
function keptRecords(value: unknown) {
  if (!Array.isArray(value)) return [];
  return value.slice(0, MAX_SHAREPOINT_SITES).map(entry => {
    const source = record(entry) ?? {};
    const kept: Record<string, Value> = {};
    for (const field of SITE_LIST_FIELDS) {
      if (!Object.hasOwn(source, field)) continue;
      const item = source[field];
      if (item === null || typeof item === "boolean" || (typeof item === "number" && Number.isFinite(item))
          || (typeof item === "string" && item.length <= 2048)) kept[field] = item as Value;
    }
    return kept;
  });
}

function activeRecords(value: unknown): SiteListEntry[] {
  if (!Array.isArray(value)) return [];
  return value.slice(0, MAX_SHAREPOINT_SITES).map(entry => {
    const source = record(entry) ?? {};
    return { url: typeof source.Url === "string" ? normalUrl(source.Url) : null,
      siteId: typeof source.SiteId === "string" && GUID.test(source.SiteId) ? normalGuid(source.SiteId) : null,
      template: typeof source.Template === "string" && TEMPLATE.test(source.Template) ? source.Template : null };
  });
}

// How much of the generator's site list the hidden list covers: by URL, and whether the site IDs agree. A site without
// an entry is explained when it is outside the requested root host or one Microsoft leaves off the Active sites page.
function joinCoverage(records: Record<string, Value>[], active: SiteListEntry[], root: string | null) {
  const byUrl = new Map<string, Record<string, Value>>();
  let duplicateListUrls = 0;
  for (const entry of records) {
    if (typeof entry.SiteUrl !== "string") continue;
    const url = normalUrl(entry.SiteUrl);
    if (byUrl.has(url)) duplicateListUrls += 1; else byUrl.set(url, entry);
  }
  const listIds = new Set(records.map(entry => typeof entry.SiteId === "string" && GUID.test(entry.SiteId)
    ? normalGuid(entry.SiteId) : null).filter(Boolean));
  const join = { activeSites: active.length, matchedByUrl: 0, matchedBySiteId: 0, siteIdAgrees: 0, siteIdDiffers: 0,
    siteIdUnavailable: 0, activeWithoutListEntry: 0, withoutEntryNotOnRootHost: 0, withoutEntryExcludedFromActiveSitesPage: 0,
    withoutEntryUnexplained: 0, listEntriesWithoutActiveSite: 0, duplicateListUrls };
  const matchedUrls = new Set<string>();
  for (const site of active) {
    if (site.siteId && listIds.has(site.siteId)) join.matchedBySiteId += 1;
    const listed = site.url ? byUrl.get(site.url) : undefined;
    if (!listed || !site.url) {
      join.activeWithoutListEntry += 1;
      if (site.url && root && !onHost(site.url, root)) join.withoutEntryNotOnRootHost += 1;
      else if (site.url && excludedFromActiveSitesPage(site.url, site.template)) join.withoutEntryExcludedFromActiveSitesPage += 1;
      else join.withoutEntryUnexplained += 1;
      continue;
    }
    join.matchedByUrl += 1;
    matchedUrls.add(site.url);
    const listId = typeof listed.SiteId === "string" && GUID.test(listed.SiteId) ? normalGuid(listed.SiteId) : null;
    if (!listId || !site.siteId) join.siteIdUnavailable += 1;
    else if (listId === site.siteId) join.siteIdAgrees += 1; else join.siteIdDiffers += 1;
  }
  join.listEntriesWithoutActiveSite = [...byUrl.keys()].filter(url => !matchedUrls.has(url)).length;
  return join;
}

function outcomeOf(result: Record<string, unknown>, items: Record<string, unknown>) {
  if (result.workerError) return "worker-error";
  if (result.stage === "identity-mismatch" || result.stage === "identity-unverified") return "stopped-at-identity";
  if (result.stage !== "complete" || result.serviceUser !== "matched") return "stopped-before-reads";
  if (record(result.schema)?.status !== "succeeded") return "list-definition-not-read";
  // No filterable SiteUrl: the items were deliberately not requested.
  if (items.status === "not_attempted" && (items.reason === "site-url-unavailable"
    || items.reason === "site-url-not-filterable")) return "list-items-not-requested";
  if (items.status === "succeeded") {
    // Anything SharePoint should have left out arrived (and was dropped): the filter cannot be relied on.
    if (items.filterApplied !== true || count(items.personalSitesExcluded) !== 0 || count(items.outsideFilter) !== 0
      || count(items.withoutSiteUrl) !== 0) return "list-filter-not-honoured";
    // More entries than one page holds: a next link, or the 2,000 limit reached.
    const returned = count(items.returned);
    if (items.nextLinkPresent === true || returned === null || returned >= MAX_SHAREPOINT_SITES) return "list-incomplete";
    return "list-read";
  }
  return items.status === "empty" ? "list-empty" : "list-items-not-read";
}

const EXPORT_MAX_AGE_HOURS = 24;

// The whole result as counts, classes, statuses, field names and types: never a URL, title, name, date or number value.
// adminUrl (the validated identity's) gives the tenant's root host for the coverage checks; it is never output.
export function summarizeSiteListValidation(output: unknown, reference: ReferenceFile, now: number, adminUrl?: unknown) {
  const root = tenantRootUrl(adminUrl);
  const result = record(output) ?? { workerError: "unparseable-output" };
  const schema = record(result.schema) ?? {};
  const schemaFields = record(schema.fields) ?? {};
  const items = record(result.items) ?? {};
  const active = record(result.activeSites) ?? {};
  const records = keptRecords(items.records);
  const activeSites = activeRecords(active.records);
  const listRead = items.status === "succeeded" || items.status === "empty";
  const activeRead = active.status === "succeeded" || active.status === "empty";
  const selected = Array.isArray(items.selected) ? items.selected.filter(name => SITE_LIST_FIELDS.includes(name as string))
    : [];
  const join = listRead && activeRead ? joinCoverage(records, activeSites, root) : null;
  const exportResult = reference.status === "loaded"
    ? compareWithExport(records, reference.text, { root, siteList: activeRead ? activeSites : null }) : null;
  const comparison = exportResult?.status === "compared" ? exportResult : null;
  const exportAgeHours = reference.status === "loaded" && reference.modifiedMs !== null && now >= reference.modifiedMs
    ? Math.floor((now - reference.modifiedMs) / 3_600_000) : null;
  const returned = count(items.returned);
  // Completeness and coverage, each true, false, or null when it could not be measured.
  const checks = {
    // SharePoint sent no personal OneDrive site, nothing outside the root host and nothing without a site URL.
    personalSitesExcludedByServer: listRead ? items.filterApplied === true && count(items.personalSitesExcluded) === 0
      && count(items.outsideFilter) === 0 && count(items.withoutSiteUrl) === 0 : null,
    // One page held every entry: no next link, and fewer entries than the 2,000 requested.
    listComplete: listRead ? items.nextLinkPresent !== true && returned !== null && returned < MAX_SHAREPOINT_SITES : null,
    siteListComplete: activeRead ? active.truncated !== true : null,
    // Every site of the site list has an entry, apart from those explained (other host, not on the Active sites page).
    listCoversSiteList: join ? join.withoutEntryUnexplained === 0 && join.matchedByUrl > 0 : null,
    siteIdsAgree: join && join.siteIdAgrees + join.siteIdDiffers > 0 ? join.siteIdDiffers === 0 : null,
    exportCompared: comparison !== null,
    exportFresh: exportAgeHours === null ? null : exportAgeHours <= EXPORT_MAX_AGE_HOURS,
    exportSameTenant: comparison && comparison.join.otherHost !== null
      ? comparison.join.otherHost === 0 && comparison.join.matched + comparison.join.exportOnly > 0 : null,
    // Each site the Active sites page should show has a row, and each row is a site of the site list.
    exportMatchesSiteList: comparison?.siteList ? comparison.siteList.expectedMissing === 0
      && comparison.siteList.exportNotInSiteList === 0 && comparison.siteList.expectedInExport > 0 : null,
    // Each row of the export has an entry in the list.
    listCoversExport: comparison ? comparison.join.exportOnly === 0 && comparison.join.matched > 0 : null,
  };
  const summary = {
    outcome: outcomeOf(result, items),
    stage: fixed(result.stage, STAGES),
    runtime: typeof result.runtime === "string" && /^(Core|Desktop) \d+\.\d+(\.\d+)?$/.test(result.runtime) ? result.runtime : null,
    moduleVersion: typeof result.moduleVersion === "string" && /^\d+(\.\d+){0,3}$/.test(result.moduleVersion)
      ? result.moduleVersion : null,
    commandAllowlist: fixed(result.commandAllowlist, ["verified", "mismatch", "not_checked"]),
    connected: result.connected === true,
    serviceUser: fixed(result.serviceUser, SERVICE_USER),
    serviceUserFailure: failureSummary(result.serviceUserFailure),
    schema: { status: fixed(schema.status, READ_STATUSES) ?? "not_attempted", failure: failureSummary(schema.failure),
      fields: Object.fromEntries(SITE_LIST_FIELDS.map(name => {
        const type = typeof schemaFields[name] === "string" ? schemaFields[name] as string : null;
        return [name, { present: type !== null, type: type === null ? null : TYPE_CLASSES.has(type) ? type : "other",
          selectable: type !== null && SELECTABLE_TYPES.includes(type) }];
      })) },
    items: { status: fixed(items.status, READ_STATUSES) ?? "not_attempted", reason: fixed(items.reason, ITEM_REASONS),
      selected, filterApplied: items.filterApplied === true, limit: MAX_SHAREPOINT_SITES, returned, kept: records.length,
      nextLinkPresent: items.nextLinkPresent === true, personalSitesExcluded: count(items.personalSitesExcluded),
      outsideFilter: count(items.outsideFilter), withoutSiteUrl: count(items.withoutSiteUrl),
      unexpected: Array.isArray(items.unexpected) ? items.unexpected.filter(name => SITE_LIST_FIELDS.includes(name as string))
        : [], failure: failureSummary(items.failure) },
    fields: listRead ? Object.fromEntries(SITE_LIST_FIELDS.filter(name => selected.includes(name))
      .map(name => [name, fieldProfile(records, name, now)])) : {},
    activeSites: { status: fixed(active.status, READ_STATUSES) ?? "not_attempted", count: activeRead ? activeSites.length : null,
      truncated: active.truncated === true, failure: failureSummary(active.failure) },
    join,
    reference: exportResult ? { ...exportResult, exportAgeHours } : { status: reference.status },
    checks,
    // Every check passed; the site ID check may be unmeasurable (no site ID field), but must not fail.
    allChecksPassed: Object.entries(checks).every(([name, value]) => value === true
      || (name === "siteIdsAgree" && value === null)),
    disconnected: result.disconnected === true,
    failure: failureSummary(result.failure),
    workerError: fixed(result.workerError, WORKER_ERRORS),
    exitCode: Number.isSafeInteger(result.exitCode) ? result.exitCode as number : null,
    errorCode: systemErrorCode({ code: result.errorCode }),
  };
  return summary;
}

// releaseToken (the On-Behalf-Of result's useToken) releases the verified token once; it goes only into the worker job
// on stdin. The export is read only when the hidden list was read. One sanitized log line; the result is the same
// summary. Nothing is retried, generated or stored.
export async function runSiteListValidation(releaseToken: ReleaseToken, signal?: AbortSignal,
  deps: { worker?: SiteListWorker; readReference?: () => Promise<ReferenceFile>; now?: () => number; log?: Log } = {}) {
  const worker = deps.worker ?? runSiteListWorker;
  let output: unknown;
  let adminUrl: string | null = null;
  try {
    output = await releaseToken((token, identity) => {
      adminUrl = identity.adminUrl;
      return worker({ token, adminUrl: identity.adminUrl, upn: identity.upn }, signal);
    });
  } catch {
    output = { workerError: "start-failed" };
  }
  const listRead = record(record(output)?.items)?.status === "succeeded";
  const reference: ReferenceFile = listRead ? await (deps.readReference ?? (() => readReferenceExport()))()
    : { status: "not-read" };
  const summary = summarizeSiteListValidation(output, reference, (deps.now ?? Date.now)(), adminUrl);
  (deps.log ?? (line => console.warn(line)))(`[sharepoint-site-list-validation] ${JSON.stringify(summary)}`);
  return summary;
}
