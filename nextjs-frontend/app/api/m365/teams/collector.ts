/** Fixed, bounded, read-only Microsoft Teams PowerShell collection for server-authenticated delegated tokens. */
import { execFile } from "node:child_process";
import { randomBytes } from "node:crypto";
import { existsSync, lstatSync } from "node:fs";
import { join } from "node:path";
import type { HostedShell } from "../hosted-worker";
import { m365Runtime } from "../runtime";
import type { TeamsIdentity } from "./delegation";

export const TEAMS_SOURCES = {
  "teams:guest-access": ["Get-CsTeamsGuestMessagingConfiguration", "Get-CsTeamsGuestMeetingConfiguration",
    "Get-CsTeamsGuestCallingConfiguration"],
  "teams:external-access": ["Get-CsTenantFederationConfiguration", "Get-CsExternalAccessPolicy"],
  "teams:messaging-policies": ["Get-CsTeamsMessagingPolicy"],
  "teams:messaging-settings": ["Get-CsTeamsMessagingConfiguration"],
  "teams:meeting-policies": ["Get-CsTeamsMeetingPolicy"],
} as const;
export const TEAMS_CATEGORIES = Object.keys(TEAMS_SOURCES) as (keyof typeof TEAMS_SOURCES)[];
const STATUSES = new Set(["captured", "empty", "permission_denied", "unsupported", "retrieval_failed"]);
const MAX_OUTPUT = 7 * 1024 * 1024;

// Static script: the tokens and verified identity enter only through stdin and never appear in output.
// Field allowlists mirror python-backend-dev/teams_config.py FIELDS.
// The script travels as -EncodedCommand (2.7 characters for each of its own) within Windows' 32,767-character command
// line, so its longer notes are here. Get-SafeError: exception types, error ID, AADSTS codes, HTTP status and a redacted,
// bounded message; tokens, GUIDs, UPNs/e-mail addresses, long encoded strings and URL paths/queries are removed before
// output. Convert-TeamsRecord: Booleans, strings and nulls pass through; CommunicationWithExternalOrgs is projected to its
// defined enum name (Windows PowerShell 5.1 would otherwise write an integer); any other type is omitted.
// Get-DomainNames: AllowedDomains is an AllowAllKnownDomains object, or an AllowList whose AllowedDomain holds the entries;
// BlockedDomains holds the entries itself; each entry has a Domain (module 8.1.0, Merged_custom_PsExt.ps1). Any other shape
// is omitted. Result: written only through $resultWriter, between the per-run marker from stdin. Text the module writes
// straight to the console (for example "Correlation id for this request") goes to a null writer, so it can neither corrupt
// nor imitate the result.
// Import: the existing MicrosoftTeams installation (Core and Desktop editions) lives in the user's Windows PowerShell module
// folder, which PowerShell 7 does not search by default.
// Interactive sign-in (owner-approved 2026-12-14, local Windows development only) is pinned to the approved tenant.
// DisableWAM is used only there: it stops the Windows account broker choosing an account, as observed on 2026-12-07. The
// module's in-memory token cache dies with the process; MSAL shows the account picker.
// Token sign-in has no -TenantId: MicrosoftTeams 8.1.0 rejects any tenant value with -AccessTokens ("Not supported tenant
// type.") and takes the tenant from the tokens. The module readback and Get-CsTenant still verify the tenant.
export const TEAMS_WORKER_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$resultWriter = [Console]::Out
[Console]::SetOut([IO.TextWriter]::Null)
$job = [Console]::In.ReadToEnd() | ConvertFrom-Json
$marker = if ($job.marker -is [string] -and $job.marker -cmatch '^[0-9a-f]{32}$') { $job.marker } else { '' }
$sources = @{
    'teams:guest-access' = @('Get-CsTeamsGuestMessagingConfiguration', 'Get-CsTeamsGuestMeetingConfiguration', 'Get-CsTeamsGuestCallingConfiguration')
    'teams:external-access' = @('Get-CsTenantFederationConfiguration', 'Get-CsExternalAccessPolicy')
    'teams:messaging-policies' = @('Get-CsTeamsMessagingPolicy')
    'teams:messaging-settings' = @('Get-CsTeamsMessagingConfiguration')
    'teams:meeting-policies' = @('Get-CsTeamsMeetingPolicy')
}
$fields = @{
    'Get-CsTeamsGuestMessagingConfiguration' = @('AllowUserChat', 'AllowGiphy', 'GiphyRatingType', 'AllowMemes', 'AllowStickers', 'AllowUserEditMessage', 'AllowUserDeleteMessage')
    'Get-CsTeamsGuestMeetingConfiguration' = @('AllowIPVideo', 'AllowMeetNow', 'ScreenSharingMode', 'AllowTranscription', 'LiveCaptionsEnabledType')
    'Get-CsTeamsGuestCallingConfiguration' = @('AllowPrivateCalling')
    'Get-CsTenantFederationConfiguration' = @('AllowFederatedUsers', 'AllowTeamsConsumer', 'AllowTeamsConsumerInbound', 'AllowedDomains', 'BlockedDomains')
    'Get-CsExternalAccessPolicy' = @('Identity', 'EnableFederationAccess', 'EnableTeamsConsumerAccess', 'EnableTeamsConsumerInbound', 'CommunicationWithExternalOrgs')
    'Get-CsTeamsMessagingPolicy' = @('Identity', 'AllowUserChat', 'AllowGiphy', 'GiphyRatingType', 'AllowMemes', 'AllowStickers', 'AllowUserEditMessage', 'AllowUserDeleteMessage', 'AllowUserDeleteChat')
    'Get-CsTeamsMessagingConfiguration' = @('CustomEmojis', 'EnableInOrganizationChatControl', 'EnableVideoMessageCaptions', 'FileTypeCheck', 'UrlReputationCheck')
    'Get-CsTeamsMeetingPolicy' = @('Identity', 'AllowMeetNow', 'AllowChannelMeetingScheduling', 'AllowPrivateMeetingScheduling', 'AllowAnonymousUsersToJoinMeeting', 'AutoAdmittedUsers', 'AllowIPVideo', 'ScreenSharingMode', 'AllowCloudRecording', 'AllowTranscription',
        'MeetingChatEnabledType', 'AllowExternalNonTrustedMeetingChat', 'QnAEngagementMode', 'AllowMeetingReactions', 'AllowWatermarkForCameraVideo', 'AllowWatermarkForScreenSharing')
}
$policyCommands = @('Get-CsExternalAccessPolicy', 'Get-CsTeamsMessagingPolicy', 'Get-CsTeamsMeetingPolicy')
$enumType = 'Microsoft.Teams.Policy.Administration.Cmdlets.Core.CommunicationWithExternalOrgs'
$out = [ordered]@{ connected = $false; tenantMatch = $false; accountMatch = $false; serviceTenant = 'not_attempted'; disconnected = $false; stage = 'runtime'; runtime = $null; moduleVersion = $null; responses = [ordered]@{} }

function Get-SafeText([string]$text, [int]$max) {
    $safe = $text -replace 'eyJ[A-Za-z0-9_\-]+\.[A-Za-z0-9_\-]+\.[A-Za-z0-9_\-]*', '<token>'
    $safe = $safe -replace '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}', '<guid>'
    $safe = $safe -replace '[^\s@<>"'',;:()\[\]]+@[^\s@<>"'',;:()\[\]]+', '<upn>'
    $safe = $safe -replace '[A-Za-z0-9+/=_\-]{32,}', '<redacted>'
    $safe = $safe -replace '(https?://[^/\s?#"'']+)[^\s"'']*', '$1'
    $safe = ($safe -replace '\s+', ' ').Trim()
    if ($safe.Length -gt $max) { $safe = $safe.Substring(0, $max) }
    return $safe
}
function Get-SafeError($err) {
    $exception = $err.Exception
    $inner = $exception
    while ($null -ne $inner.InnerException) { $inner = $inner.InnerException }
    $text = "$([string]$exception.Message) $([string]$inner.Message)"
    $status = [regex]::Match($text, '(?i)(?:status\s*code|statuscode|HTTP(?:/\d(?:\.\d)?)?|response status)\D{0,40}([1-5]\d\d)\b')
    return [ordered]@{
        type = $exception.GetType().FullName
        innerType = $inner.GetType().FullName
        fullyQualifiedErrorId = Get-SafeText ([string]$err.FullyQualifiedErrorId) 200
        category = [string]$err.CategoryInfo.Category
        aadstsCodes = @([regex]::Matches($text, 'AADSTS\d{5,7}') | ForEach-Object { $_.Value } | Select-Object -Unique -First 3)
        httpStatus = if ($status.Success) { [int]$status.Groups[1].Value } else { $null }
        message = Get-SafeText $text 300
    }
}

function Get-ReadStatus($err) {
    $type = $err.Exception.GetType().Name
    $text = [string]$err.Exception.Message
    if ($type -eq 'CommandNotFoundException' -or $text -match '(?i)not supported|unsupported|is not recognized|not available in') { return 'unsupported' }
    if ($text -match '(?i)access denied|unauthorized|forbidden|403|not authorized|does not have (the )?(required )?permission|insufficient') { return 'permission_denied' }
    return 'retrieval_failed'
}

function Get-DomainNames($name, $value) {
    if ($name -ceq 'AllowedDomains') {
        $type = $value.PSObject.TypeNames -join ' '
        if ($type -cmatch 'Edge\.AllowAllKnownDomains\b') { return 'AllowAllKnownDomains' }
        if ($type -cnotmatch 'Edge\.AllowList\b' -or $null -eq $value.AllowedDomain) { return }
        $value = $value.AllowedDomain
    }
    $found = @($value | ForEach-Object { $_.Domain })
    if ($found.Count -ne @($value).Count -or $found.Count -gt 4000 -or @($found | Where-Object { $_ -isnot [string] }).Count) { return }
    return ,[string[]]$found
}
function Convert-TeamsRecord($item, [string[]]$names) {
    $record = [ordered]@{}
    foreach ($name in $names) {
        $property = $item.PSObject.Properties[$name]
        if ($null -eq $property) { continue }
        $value = $property.Value
        if ($null -eq $value) { $record[$name] = $null }
        elseif ($name -clike '*edDomains') {
            $domains = Get-DomainNames $name $value
            if ($null -ne $domains) { $record[$name] = $domains }
        }
        elseif ($value -is [bool] -or $value -is [string]) { $record[$name] = $value }
        elseif ($name -eq 'CommunicationWithExternalOrgs' -and $value -is [Enum] -and $value.GetType().FullName -eq $enumType -and [Enum]::IsDefined($value.GetType(), $value)) {
            $record[$name] = $value.ToString()
        }
    }
    return $record
}

try {
    foreach ($category in @($job.categories)) { if (-not $sources.ContainsKey([string]$category)) { throw 'Unsupported Teams category.' } }
    $interactive = $job.mode -is [string] -and $job.mode -ceq 'interactive'
    if ($null -ne $job.mode -and -not $interactive) { throw 'Unsupported Teams connection mode.' }
    if ($interactive) {
        # Interactive sign-in accepts no token, only the approved tenant (a GUID) and the approved account to compare.
        if ($null -ne $job.graphToken -or $null -ne $job.teamsToken -or -not ($job.tenant -is [string]) -or
            $job.tenant -notmatch '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$' -or
            -not ($job.upn -is [string]) -or $job.upn.Length -eq 0) { throw 'Interactive sign-in requires the approved identity and no token.' }
    } elseif (-not ($job.graphToken -is [string]) -or -not ($job.teamsToken -is [string]) -or $job.graphToken.Length -eq 0 -or
        $job.teamsToken.Length -eq 0 -or $job.graphToken -ceq $job.teamsToken) {
        # Exactly the two supplied delegated tokens; this fresh -NonInteractive process has no other session or prompt.
        throw 'Two distinct delegated tokens are required.'
    }
    $out.stage = 'import'
    $documents = [Environment]::GetFolderPath('MyDocuments')
    $env:PSModulePath = (@((Join-Path $documents 'PowerShell\Modules'), (Join-Path $documents 'WindowsPowerShell\Modules'), $env:PSModulePath) -join [IO.Path]::PathSeparator)
    $out.runtime = "$($PSVersionTable.PSEdition) $($PSVersionTable.PSVersion)"
    Import-Module MicrosoftTeams -MinimumVersion 8.1.0 -ErrorAction Stop
    $out.moduleVersion = [string](Get-Module MicrosoftTeams | Select-Object -First 1).Version
    $out.stage = 'connect'
    if ($interactive) {
        $connection = @(Connect-MicrosoftTeams -TenantId ([string]$job.tenant) -DisableWAM -ErrorAction Stop)
    } else {
        $connection = @(Connect-MicrosoftTeams -AccessTokens @($job.graphToken, $job.teamsToken) -ErrorAction Stop)
    }
    $out.connected = $true
    $context = if ($connection.Count -eq 1) { $connection[0] } else { $null }
    $account = if ($null -ne $context -and $null -ne $context.Account) { [string]$context.Account.Id } else { '' }
    $out.tenantMatch = $null -ne $context -and ([string]$context.TenantId) -ieq [string]$job.tenant
    $out.accountMatch = $account -ne '' -and $account -ieq [string]$job.upn
    if ($out.tenantMatch -and $out.accountMatch) {
        # Teams service confirmation: the module readback above is derived locally, so the Teams service itself must
        # return the selected tenant for this connection before any configuration read.
        $out.stage = 'service'
        try {
            $csTenant = @(Get-CsTenant -ErrorAction Stop | Select-Object -First 1)
            $csTenantId = if ($csTenant.Count -eq 1 -and $null -ne $csTenant[0].TenantId) { [string]$csTenant[0].TenantId } else { '' }
            $out.serviceTenant = if ($csTenantId -eq '') { 'missing' } elseif ($csTenantId -ieq [string]$job.tenant) { 'matched' } else { 'mismatch' }
        } catch {
            $out.serviceError = Get-SafeError $_
            $out.serviceTenant = Get-ReadStatus $_
            # Only an authorization refusal is a denial: an authentication failure (HTTP 401) stays a failed check.
            if ($out.serviceTenant -eq 'permission_denied' -and $out.serviceError.httpStatus -ne 403 -and
                ($out.serviceError.httpStatus -eq 401 -or ([string]$_.Exception.Message) -match '(?i)\b401\b|unauthori[sz]ed')) {
                $out.serviceTenant = 'retrieval_failed'
            }
        }
    }
    if ($out.serviceTenant -eq 'matched' -and $job.connectOnly -is [bool] -and $job.connectOnly) {
        # Connection-only validation: account and tenant verified; no configuration command runs.
        $out.stage = 'verified'
    } elseif ($out.serviceTenant -eq 'matched') {
        $out.stage = 'read'
        foreach ($category in @($job.categories)) {
            foreach ($command in $sources[[string]$category]) {
                $key = "$($category):$command"
                $limit = if ($policyCommands -contains $command) { 200 } else { 1 }
                try {
                    $read = @(& $command -ErrorAction Stop | Select-Object -First ($limit + 1))
                    $records = @($read | Select-Object -First $limit | ForEach-Object { Convert-TeamsRecord $_ $fields[$command] })
                    $out.responses[$key] = [ordered]@{ status = $(if ($records.Count -eq 0) { 'empty' } else { 'captured' }); records = $records; truncated = ($read.Count -gt $limit) }
                } catch {
                    $out.responses[$key] = [ordered]@{ status = (Get-ReadStatus $_); records = @(); truncated = $false }
                }
            }
        }
        $out.stage = 'complete'
    }
} catch {
    $out.failure = $_.Exception.GetType().Name
    $out.error = Get-SafeError $_
} finally {
    if ($out.connected) {
        try { Disconnect-MicrosoftTeams -ErrorAction Stop | Out-Null; $out.disconnected = $true } catch { }
    }
    $resultWriter.Write($marker + ($out | ConvertTo-Json -Depth 8 -Compress) + $marker)
    $resultWriter.Flush()
}
`;

export class TeamsCollectionError extends Error {
  // denied: Stage C only. The Teams service refused its tenant check for the verified account and the session was
  // closed; nothing was read. Every other failure keeps denied = false and fails closed.
  constructor(readonly status: number, message: string, readonly denied = false) { super(message); }
}

type TokenJob = { graphToken: string; teamsToken: string; tenant: string; upn: string; categories: string[]; connectOnly?: boolean };
// Interactive sign-in job: no token, only the approved tenant and UPN to compare with the module's readback.
type InteractiveJob = { mode: "interactive"; tenant: string; upn: string; categories: string[]; connectOnly: boolean };
type Job = TokenJob | InteractiveJob;
export type TeamsWorker = (job: Job, signal?: AbortSignal) => Promise<unknown>;
// Interactive mode allows for the operator's time in the Microsoft sign-in window. At this limit the worker process, and
// with it the sign-in window and its in-memory token cache, is ended and the request fails closed.
export const TEAMS_INTERACTIVE_TIMEOUT_MS = 240_000;

// MicrosoftTeams 8.1.0 cannot run Connect-MicrosoftTeams -AccessTokens under Windows PowerShell 5.1: its net472
// connect assembly references Microsoft.IdentityModel.JsonWebTokens/Tokens 8.3.0.0, the net472 folder ships 8.9.0.0,
// and .NET Framework requires the exact strong-name version (FileNotFoundException, reproduced offline 2026-12-09).
// Under PowerShell 7 the same connect step parses the tokens (verified offline 2026-12-09). The worker therefore uses
// PowerShell 7 from exactly two fixed locations: the machine-wide MSI install, then the per-user Microsoft Store
// (MSIX) execution alias. It is never resolved from PATH and never falls back to Windows PowerShell; the collector
// also requires the worker to report a PowerShell 7 runtime.
export function teamsPowerShellPath() {
  const candidates = [join(process.env.ProgramFiles || "C:\\Program Files", "PowerShell", "7", "pwsh.exe")];
  if (process.env.LOCALAPPDATA) candidates.push(join(process.env.LOCALAPPDATA, "Microsoft", "WindowsApps", "pwsh.exe"));
  // The Store alias is an execution-alias reparse point: existsSync reports false for it, lstat does not.
  return candidates.find(candidate => existsSync(candidate) || Boolean(lstatSync(candidate, { throwIfNoEntry: false }))) ?? null;
}

const startTeamsWorker = (job: Job, signal?: AbortSignal, hosted?: HostedShell) => new Promise<unknown>(done => {
  // Hosted: Node reports a cancelled worker before it has ended. Its private folder is removed after this result, so wait.
  const resolve = (result: unknown) => {
    if (hosted && child.pid && child.exitCode === null && child.signalCode === null) child.once("close", () => done(result));
    else done(result);
  };
  const powershell = hosted?.executable ?? teamsPowerShellPath();
  if (!powershell) return resolve({ connected: false, workerError: "runtime-unavailable" });
  // Sent only on stdin; the worker writes its result between two copies of it.
  const marker = randomBytes(16).toString("hex");
  // No telemetry or update check from the worker process.
  const env: NodeJS.ProcessEnv = { NODE_ENV: "development", POWERSHELL_TELEMETRY_OPTOUT: "1", POWERSHELL_UPDATECHECK: "Off" };
  for (const key of ["SystemRoot", "SystemDrive", "windir", "PATH", "PSModulePath", "USERPROFILE", "LOCALAPPDATA",
    "APPDATA", "TEMP", "TMP", "ProgramData", "ProgramFiles", "ProgramFiles(x86)"]) env[key] = process.env[key];
  const script = Buffer.from(TEAMS_WORKER_SCRIPT, "utf16le").toString("base64");
  const child = execFile(powershell, hosted ? hosted.args(script) : ["-NoLogo", "-NoProfile", "-NonInteractive",
    "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand", script],
  { env, windowsHide: true, timeout: "mode" in job ? TEAMS_INTERACTIVE_TIMEOUT_MS : 120_000, maxBuffer: MAX_OUTPUT + 8192,
    signal, ...hosted?.options }, (error, stdout) => {
    const failure = error as (Error & { code?: unknown; killed?: boolean }) | null;
    const text = String(stdout ?? "");
    // Exactly one result between this run's markers. Other console text is counted, never returned or logged.
    const start = text.indexOf(marker);
    const end = start < 0 ? -1 : text.indexOf(marker, start + marker.length);
    if (!error && end > start && text.indexOf(marker, end + marker.length) < 0) {
      try {
        const parsed: unknown = JSON.parse(text.slice(start + marker.length, end));
        const stray = (text.slice(0, start) + text.slice(end + marker.length)).trim().length;
        if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
          return resolve(stray ? { ...parsed, strayOutputLength: stray } : parsed);
        }
      } catch { /* reported below */ }
    }
    // Worker-level failure: only the kind of failure, the exit code and the output length; never the output itself.
    resolve({ connected: false, workerError: failure?.killed ? "timeout" : failure ? "exit" : "unparseable-output",
      exitCode: typeof failure?.code === "number" ? failure.code : null, stdoutLength: text.length });
  });
  child.stdin?.on("error", () => {});
  child.stdin?.end(JSON.stringify({ ...job, marker }), "utf8");
});

// Local Windows development starts PowerShell as before. The hosted site uses the shared hosted runtime, for token jobs only.
export const runTeamsWorker: TeamsWorker = async (job, signal) => {
  if (m365Runtime() !== "hosted") return startTeamsWorker(job, signal);
  if ("mode" in job) return { connected: false, workerError: "interactive-local-only" };
  const { HostedWorkerError, withHostedPowerShell } = await import("../hosted-worker");
  try {
    return await withHostedPowerShell(shell => startTeamsWorker(job, signal, shell), signal);
  } catch (cause) {
    if (cause instanceof HostedWorkerError) return { connected: false, workerError: cause.reason };
    // Cancelled while waiting for its turn: the same result as a cancelled worker.
    if (signal?.aborted) return { connected: false, workerError: "exit" };
    throw cause;
  }
};

const SAFE_ERROR_KEYS = ["type", "innerType", "fullyQualifiedErrorId", "category", "aadstsCodes", "httpStatus", "message"];

// One sanitized [teams-worker] line per collection: stage, booleans, module version and the worker's already-redacted
// error fields. Responses, records, tokens and identity values are never included.
function workerDiagnostic(result: Record<string, unknown> | null, interactive: { connectOnly: boolean } | null) {
  return JSON.stringify({ ...(interactive ? { mode: "interactive", connectOnly: interactive.connectOnly } : {}),
    stage: result?.stage ?? null, connected: result?.connected === true,
    tenantMatch: result?.tenantMatch === true, accountMatch: result?.accountMatch === true,
    serviceTenant: typeof result?.serviceTenant === "string" ? result.serviceTenant : null,
    disconnected: result?.disconnected === true, moduleVersion: typeof result?.moduleVersion === "string" ? result.moduleVersion : null,
    runtime: typeof result?.runtime === "string" ? result.runtime : null,
    failure: typeof result?.failure === "string" ? result.failure : null,
    error: safeError(result?.error), serviceError: safeError(result?.serviceError),
    workerError: typeof result?.workerError === "string" ? result.workerError : null,
    exitCode: typeof result?.exitCode === "number" ? result.exitCode : null,
    stdoutLength: typeof result?.stdoutLength === "number" ? result.stdoutLength : null,
    strayOutputLength: typeof result?.strayOutputLength === "number" ? result.strayOutputLength : null });
}

function safeError(value: unknown) {
  const error = value && typeof value === "object" ? value as Record<string, unknown> : null;
  return error ? Object.fromEntries(SAFE_ERROR_KEYS.filter(key => key in error).map(key => [key, error[key]])) : null;
}

type Log = (line: string) => void;

function requireSelection(selected: readonly string[]) {
  if (!selected.length || new Set(selected).size !== selected.length
      || selected.some(category => !Object.hasOwn(TEAMS_SOURCES, category))) {
    throw new TeamsCollectionError(400, "Select supported Microsoft Teams categories.");
  }
}

// Connection acceptance, shared by both modes: PowerShell 7, a connection, the module's account and tenant readback,
// and the Teams service's Get-CsTenant confirmation. Every other outcome fails closed before any result is used.
function acceptConnection(output: unknown, log: Log, interactive: { connectOnly: boolean } | null, reportDenial = false) {
  const result = output && typeof output === "object" && !Array.isArray(output) ? output as Record<string, unknown> : null;
  log(`[teams-worker] ${workerDiagnostic(result, interactive)}`);
  if (result?.workerError === "runtime-unavailable") {
    throw new TeamsCollectionError(503, "Microsoft Teams collection requires PowerShell 7 (pwsh.exe) on this server.");
  }
  if (result?.workerError === "low-memory") {
    throw new TeamsCollectionError(503, "The server is low on memory. Nothing was collected. Try again later.");
  }
  if (result?.connected === true && !/^Core 7\.\d+/.test(String(result.runtime))) {
    throw new TeamsCollectionError(503, "Microsoft Teams collection requires PowerShell 7 (pwsh.exe) on this server.");
  }
  if (!result || result.connected !== true) {
    // Interactive: cancelled or failed sign-in, or the time limit (which also ends the sign-in window). A worker-level
    // failure (exit, time limit or output without a verified result) is not a statement about the connection.
    throw new TeamsCollectionError(502, interactive
      ? result?.workerError === "timeout" ? "The Microsoft Teams sign-in or collection did not complete within the time limit."
        : "The Microsoft Teams sign-in was cancelled or did not complete."
      : typeof result?.workerError === "string" ? "Microsoft Teams collection did not return a verified result."
        : "Microsoft Teams did not accept the delegated connection.");
  }
  if (result.tenantMatch !== true || result.accountMatch !== true) {
    throw new TeamsCollectionError(403, interactive
      ? "The Microsoft Teams sign-in did not match the approved account and tenant."
      : "The Microsoft Teams connection did not match the selected account and tenant.");
  }
  // Service-side validation of the Teams token: the Teams service must return the selected tenant.
  if (result.serviceTenant === "mismatch" || result.serviceTenant === "missing") {
    throw new TeamsCollectionError(403, "The Microsoft Teams service did not confirm the selected tenant.");
  }
  // Stage C: the Teams service refused its own tenant check for this verified account (an authorization refusal, never
  // HTTP 401) and the session was closed. No configuration command ran, so the service is excluded, never collected.
  if (reportDenial && result.serviceTenant === "permission_denied" && result.disconnected === true
      && result.stage === "service" && JSON.stringify(result.responses) === "{}") {
    throw new TeamsCollectionError(403, "You do not have access to Microsoft Teams.", true);
  }
  if (result.serviceTenant !== "matched") {
    throw new TeamsCollectionError(502, "The Microsoft Teams service did not confirm the delegated connection.");
  }
  return result;
}

function acceptReads(result: Record<string, unknown>, selected: readonly string[], capturedAt: string, interactive: boolean,
  reportDenial = false) {
  const expected = selected.flatMap(category => TEAMS_SOURCES[category as keyof typeof TEAMS_SOURCES]
    .map(command => `${category}:${command}`));
  const responses = result.responses && typeof result.responses === "object" && !Array.isArray(result.responses)
    ? result.responses as Record<string, unknown> : null;
  if (result.stage !== "complete" || !responses || Object.keys(responses).length !== expected.length
      || expected.some(key => {
        const value = responses[key] as Record<string, unknown> | undefined;
        return !value || typeof value !== "object" || !STATUSES.has(String(value.status))
          || !Array.isArray(value.records) || typeof value.truncated !== "boolean";
      })) {
    throw new TeamsCollectionError(502, "Microsoft Teams returned an incomplete collection.");
  }
  // At least one configuration read must be accepted by the Teams service; all denied or failed is rejected.
  if (!expected.some(key => ["captured", "empty"].includes(String((responses[key] as Record<string, unknown>).status)))
      && !(reportDenial && expected.every(key => (responses[key] as Record<string, unknown>).status === "permission_denied"))) {
    throw new TeamsCollectionError(502, interactive
      ? "Microsoft Teams did not accept any configuration read for the signed-in operator."
      : "Microsoft Teams did not accept any configuration read for the delegated tokens.");
  }
  return { capturedAt, responses: responses as Record<string, Record<string, unknown>> };
}

export async function collectTeams(graphToken: string, teamsToken: string, identity: TeamsIdentity,
  selected: readonly string[], capturedAt: string, worker: TeamsWorker = runTeamsWorker, signal?: AbortSignal,
  log: Log = line => console.warn(line), requireCleanup = false) {
  requireSelection(selected);
  if (typeof graphToken !== "string" || typeof teamsToken !== "string" || !graphToken || !teamsToken || graphToken === teamsToken) {
    throw new TeamsCollectionError(400, "Submit both delegated Microsoft Teams tokens.");
  }
  const output = await worker({ graphToken, teamsToken, tenant: identity.tenant, upn: identity.upn,
    categories: [...selected] }, signal);
  const connection = acceptConnection(output, log, null, requireCleanup);
  if (requireCleanup && connection.disconnected !== true) {
    throw new TeamsCollectionError(502, "Microsoft Teams did not confirm session cleanup.");
  }
  return acceptReads(connection, selected, capturedAt, false, requireCleanup);
}

// Native interactive sign-in (owner-approved 2026-12-14; local Windows development only). The identity is the approved
// server-side identity (approvedTeamsInteractiveIdentity); the worker receives no token. The same eight read-only
// commands, allowlists, limits, isolation, cleanup and acceptance checks apply.
export async function collectTeamsInteractive(identity: TeamsIdentity, selected: readonly string[], capturedAt: string,
  worker: TeamsWorker = runTeamsWorker, signal?: AbortSignal, log: Log = line => console.warn(line), requireCleanup = false) {
  requireSelection(selected);
  const output = await worker({ mode: "interactive", tenant: identity.tenant, upn: identity.upn,
    categories: [...selected], connectOnly: false }, signal);
  const connection = acceptConnection(output, log, { connectOnly: false }, requireCleanup);
  if (requireCleanup && connection.disconnected !== true) {
    throw new TeamsCollectionError(502, "Microsoft Teams did not confirm session cleanup.");
  }
  return acceptReads(connection, selected, capturedAt, true, requireCleanup);
}

// Stage C connection-time check (token mode): connect with the verified delegated tokens, compare the module's account
// and tenant readback, and ask the Teams service to confirm the tenant; then disconnect. No configuration command runs.
// "denied" only for the service's refusal with confirmed cleanup; every other failure throws and is not a denial.
export async function checkTeamsAccess(graphToken: string, teamsToken: string, identity: TeamsIdentity,
  worker: TeamsWorker = runTeamsWorker, signal?: AbortSignal, log: Log = line => console.warn(line)) {
  if (typeof graphToken !== "string" || typeof teamsToken !== "string" || !graphToken || !teamsToken || graphToken === teamsToken) {
    throw new TeamsCollectionError(400, "Submit both delegated Microsoft Teams tokens.");
  }
  const output = await worker({ graphToken, teamsToken, tenant: identity.tenant, upn: identity.upn,
    categories: [...TEAMS_CATEGORIES], connectOnly: true }, signal);
  let result;
  try {
    result = acceptConnection(output, log, null, true);
  } catch (cause) {
    if (cause instanceof TeamsCollectionError && cause.denied) return "denied" as const;
    throw cause;
  }
  if (result.stage !== "verified" || result.disconnected !== true || JSON.stringify(result.responses) !== "{}") {
    throw new TeamsCollectionError(502, "The Microsoft Teams access check did not stop before configuration reads.");
  }
  return "verified" as const;
}

// Manually initiated connection-only validation: interactive sign-in, module account and tenant readback, and
// Get-CsTenant confirmation; then disconnect. It succeeds only if the worker stopped before any configuration read.
export async function checkTeamsInteractiveConnection(identity: TeamsIdentity, selected: readonly string[],
  worker: TeamsWorker = runTeamsWorker, signal?: AbortSignal, log: Log = line => console.warn(line)) {
  requireSelection(selected);
  const output = await worker({ mode: "interactive", tenant: identity.tenant, upn: identity.upn,
    categories: [...selected], connectOnly: true }, signal);
  const result = acceptConnection(output, log, { connectOnly: true });
  const responses = result.responses && typeof result.responses === "object" && !Array.isArray(result.responses)
    ? result.responses as Record<string, unknown> : null;
  if (result.stage !== "verified" || !responses || Object.keys(responses).length !== 0) {
    throw new TeamsCollectionError(502, "The Microsoft Teams connection check did not stop before configuration reads.");
  }
  return { verified: true as const, disconnected: result.disconnected === true };
}
