import type { StageCOperator } from "../entra/stage-c";
import { execFile } from "node:child_process";
import { join } from "node:path";
import { randomBytes } from "node:crypto";
import { gzipSync } from "node:zlib";
import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";
import type { HostedShell } from "../hosted-worker";
import { m365RequestAllowed, m365Runtime, m365Tenant } from "../runtime";

const MAX_TOKEN_BYTES = 16_384;
const MAX_EXCHANGE_BYTES = 7 * 1024 * 1024;
export const MAILBOXES = "exchange:mailboxes";
export const MAIL_FLOW = "exchange:mail-flow";
const GROUPS = "exchange:groups";
export const ALERT_POLICIES = "exchange:alert-policies";
const GROUP_COMMANDS = ["Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup"] as const;
type ExchangeCategory = typeof MAILBOXES | typeof MAIL_FLOW | typeof GROUPS | typeof ALERT_POLICIES;

export function isExchangeCollectionCategory(key: unknown): key is ExchangeCategory {
  return key === MAILBOXES || key === MAIL_FLOW || key === GROUPS || key === ALERT_POLICIES;
}
const GUID = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;
const EXCHANGE_AUDIENCES = new Set([
  "00000002-0000-0ff1-ce00-000000000000",
  "https://outlook.office365.com", "https://outlook.office365.com/",
  "https://outlook.office.com", "https://outlook.office.com/",
]);
const READ_STATES = ["ok", "permission_denied", "unavailable", "empty", "failed", "skipped", "partial", "limit_exceeded"] as const;
type ReadState = typeof READ_STATES[number];

// Static script only. The token and independently approved pilot identity enter through stdin.
const mailFlowScript = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$pilot = [Console]::In.ReadToEnd() | ConvertFrom-Json
$mailFlow = $pilot.categories -contains 'exchange:mail-flow'
$mailboxes = $pilot.categories -contains 'exchange:mailboxes'
$groups = $pilot.categories -contains 'exchange:groups'
$groupCommands = @('Get-DistributionGroup', 'Get-UnifiedGroup', 'Get-DynamicDistributionGroup')
# Sanitized failure facts only: fixed .NET type names, the numeric HTTP status and AADSTS codes, never message text.
function Get-SafeFailure($err) {
    $failure = [ordered]@{ category = [string]$err.CategoryInfo.Category; exceptionType = [string]$err.Exception.GetType().Name;
        innerType = 'none'; webStatus = 'none'; httpStatus = 0; aadstsCodes = @(); origin = @(); pathScope = 'none'; messageClass = 'none' }
    $cause = $err.Exception
    for ($depth = 0; $depth -lt 4 -and $null -ne $cause; $depth++) {
        if ($depth -gt 0 -and $failure.innerType -eq 'none') { $failure.innerType = [string]$cause.GetType().Name }
        if ($cause -is [System.Net.WebException]) {
            $failure.webStatus = [string]$cause.Status
            if ($cause.Response -is [System.Net.HttpWebResponse]) { $failure.httpStatus = [int]$cause.Response.StatusCode }
        } elseif ($failure.httpStatus -eq 0 -and $null -ne $cause.StatusCode) {
            try { $failure.httpStatus = [int]$cause.StatusCode } catch {}
        }
        foreach ($match in [regex]::Matches([string]$cause.Message, 'AADSTS[0-9]{1,7}')) {
            if ($failure.aadstsCodes -cnotcontains $match.Value -and $failure.aadstsCodes.Count -lt 4) { $failure.aadstsCodes += $match.Value }
        }
        # Origin of the exception: the first .NET method names only (no arguments, paths or message text).
        if ($failure.origin.Count -eq 0) {
            foreach ($frame in [regex]::Matches([string]$cause.StackTrace, '(?m)^\s*at ([A-Za-z_][A-Za-z0-9_.<>+]{0,119})\(')) {
                if ($failure.origin.Count -lt 4) { $failure.origin += $frame.Groups[1].Value }
            }
        }
        # A local file-system refusal is told apart from a service refusal by the kind of location only, never the path.
        # The module's own script throws this exact text when the service returned no usable command definitions. Only the
        # fixed class is recorded, never message text.
        if ($failure.messageClass -eq 'none' -and [string]$cause.Message -ceq 'Module could not be correctly formed. Please run Connect-ExchangeOnline again.') { $failure.messageClass = 'module_not_formed' }
        if ($failure.pathScope -eq 'none' -and ($cause -is [System.UnauthorizedAccessException] -or $cause -is [System.IO.IOException])) {
            $failure.pathScope = 'unnamed'
            $named = [regex]::Match([string]$cause.Message, "path '([^']{1,260})'")
            if ($named.Success) {
                $failure.pathScope = 'other'
                foreach ($entry in @(@('temp', $env:TEMP), @('localappdata', $env:LOCALAPPDATA), @('appdata', $env:APPDATA), @('programdata', $env:ProgramData), @('windows', $env:SystemRoot), @('profile', $env:USERPROFILE))) {
                    if (-not $entry[1]) { continue }
                    # .NET names the full path, but a variable may hold a short (8.3) form such as RUNNER~1: compare both forms.
                    $full = [string]$entry[1]
                    try { $full = [IO.Path]::GetFullPath($full) } catch {}
                    if ($named.Groups[1].Value.StartsWith([string]$entry[1], [StringComparison]::OrdinalIgnoreCase) -or $named.Groups[1].Value.StartsWith($full, [StringComparison]::OrdinalIgnoreCase)) { $failure.pathScope = $entry[0]; break }
                }
            }
        }
        $cause = $cause.InnerException
    }
    return $failure
}
$commands = @()
if ($mailFlow) { $commands += @('Get-TransportConfig', 'Get-OrganizationConfig') }
if ($mailboxes) { $commands += 'Get-EXOMailbox' }
if ($groups) { $commands += $groupCommands }
$result = [ordered]@{
    accepted = $false
    tenantMatch = $false
    transport = 'skipped'
    organization = 'skipped'
    mailboxes = 'skipped'
    groups = [ordered]@{}
    disconnected = $false
    stage = 'runtime'
    reads = [ordered]@{}
}

$fields = @{
    'Get-TransportConfig' = @(
        'SmtpClientAuthenticationDisabled', 'AllowLegacyTLSClients', 'ReplyAllStormProtectionEnabled',
        'ReplyAllStormDetectionMinimumRecipients', 'ReplyAllStormDetectionMinimumReplies', 'ReplyAllStormBlockDurationHours'
    )
    'Get-OrganizationConfig' = @(
        'DisablePlusAddressInRecipients', 'SendFromAliasEnabled', 'MessageRecallEnabled', 'RecallReadMessagesEnabled',
        'MessageRecallAlertRecipientsEnabled', 'MessageRecallAlertRecipientsReadMessagesOnlyEnabled', 'MessageRecallMaxRecallableAge'
    )
}
# PowerShell 7 reads every JSON number as [long]. Windows PowerShell 5.1 reads the same number as [int] when it fits.
function Test-Int($value) {
    return $value -is [int] -or ($PSVersionTable.PSVersion.Major -gt 5 -and $value -is [long] -and
        $value -ge [int]::MinValue -and $value -le [int]::MaxValue)
}
function Read-MailFlow([string]$command) {
    $entry = [ordered]@{ capturedAt = [datetime]::UtcNow.ToString('o'); properties = $null }
    $result.reads[$command] = $entry
    $read = Get-Command -Name $command -ListImported -ErrorAction SilentlyContinue
    if (-not $read) { return 'unavailable' }
    try {
        $objects = @(& $read -ErrorAction Stop)
        if ($objects.Count -eq 0) { return 'empty' }
        if ($objects.Count -ne 1) { return 'failed' }
        $properties = [ordered]@{}
        foreach ($name in $fields[$command]) {
            $property = $objects[0].PSObject.Properties[$name]
            if ($null -eq $property) { continue }
            $value = $property.Value
            if ($value -is [timespan]) {
                $value = $value.ToString('c', [Globalization.CultureInfo]::InvariantCulture)
            }
            if ($null -eq $value -or $value -is [bool] -or (Test-Int $value) -or
                ($name -eq 'MessageRecallMaxRecallableAge' -and $value -is [string] -and
                 $value -cmatch '\A(?:[0-9]{1,8}\.)?[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\.[0-9]{1,7})?\z')) {
                $properties[$name] = $value
            } else {
                $properties[$name] = @{ invalidType = $true }
            }
        }
        $entry.properties = $properties
        return 'ok'
    } catch {
        $status = $_.Exception.Response.StatusCode
        if ($_.CategoryInfo.Category -eq 'PermissionDenied' -or [int]$status -eq 403) {
            return 'permission_denied'
        }
        return 'failed'
    }
}

function Read-Mailboxes {
    $entry = [ordered]@{ capturedAt = [datetime]::UtcNow.ToString('o'); records = @() }
    $result.reads['Get-EXOMailbox'] = $entry
    if (-not (Get-Command -Name Get-EXOMailbox -ListImported -ErrorAction SilentlyContinue)) { return 'unavailable' }
    $records = [Collections.Generic.List[object]]::new()
    $state = 'ok'
    try {
        # One extra result distinguishes a complete inventory from an export that exceeds the limit.
        Get-EXOMailbox -Properties ArchiveStatus,WhenChangedUTC -ResultSize 2001 -ErrorAction Stop | ForEach-Object {
            if ($records.Count -ge 2001) { throw 'Mailbox record limit exceeded.' }
            $record = [ordered]@{}
            foreach ($name in 'ExternalDirectoryObjectId', 'DisplayName', 'PrimarySmtpAddress', 'RecipientTypeDetails', 'ArchiveStatus', 'WhenChangedUTC') {
                $property = $_.PSObject.Properties[$name]
                if ($null -eq $property) { continue }
                $value = $property.Value
                if ($name -eq 'WhenChangedUTC' -and $null -ne $value) {
                    if ($value -is [datetime]) {
                        # Exchange defines WhenChangedUTC as UTC. EXO can materialize its offsetless wire value without a Kind.
                        if ($value.Kind -eq [DateTimeKind]::Unspecified) {
                            $value = [datetime]::SpecifyKind($value, [DateTimeKind]::Utc)
                        }
                        $record[$name] = $value.ToUniversalTime().ToString('o', [Globalization.CultureInfo]::InvariantCulture)
                    } else {
                        $record[$name] = @{ invalidType = $true }
                    }
                } elseif ($null -eq $value -or $value -is [string]) {
                    $record[$name] = $value
                } elseif ($value -is [guid] -or $value -is [enum] -or
                    ($name -eq 'PrimarySmtpAddress' -and $value.GetType().FullName -eq 'Microsoft.Exchange.Data.SmtpAddress')) {
                    $record[$name] = $value.ToString()
                } else {
                    $record[$name] = @{ invalidType = $true }
                }
            }
            $records.Add($record)
        }
    } catch {
        $status = $_.Exception.Response.StatusCode
        if ($records.Count -gt 0) { $state = 'partial' }
        elseif ($_.CategoryInfo.Category -eq 'PermissionDenied' -or [int]$status -eq 403) { $state = 'permission_denied' }
        else { $state = 'failed' }
    }
    if ($records.Count -gt 2000) { return 'limit_exceeded' }
    $entry.records = $records.ToArray()
    if ($state -eq 'ok' -and $records.Count -eq 0) { return 'empty' }
    return $state
}

function Read-Groups([string]$command) {
    $entry = [ordered]@{ capturedAt = [datetime]::UtcNow.ToString('o'); records = @() }
    $result.reads[$command] = $entry
    $read = Get-Command -Name $command -ListImported -ErrorAction SilentlyContinue
    if (-not $read) { return 'unavailable' }
    $properties = @('ExternalDirectoryObjectId', 'Guid', 'DisplayName', 'Alias', 'PrimarySmtpAddress',
        'Notes', 'EmailAddresses', 'IsDirSynced', 'WhenCreatedUTC')
    # IsMembershipDynamic is a Boolean on Get-UnifiedGroup (verified by the manual diagnostic); it is passed through
    # the bool branch below, so null stays null and any other type is reported as invalid.
    if ($command -eq 'Get-UnifiedGroup') { $properties += @('AccessType', 'ResourceProvisioningOptions', 'IsMembershipDynamic') }
    else { $properties += @('Description', 'RecipientTypeDetails') }
    $records = [Collections.Generic.List[object]]::new()
    $state = 'ok'
    try {
        & $read -ResultSize 2001 -ErrorAction Stop | ForEach-Object {
            if ($records.Count -ge 2001) { throw 'Group record limit exceeded.' }
            $record = [ordered]@{}
            foreach ($name in $properties) {
                $property = $_.PSObject.Properties[$name]
                if ($null -eq $property) { continue }
                $value = $property.Value
                if ($null -eq $value) {
                    $record[$name] = $value
                } elseif ($name -eq 'WhenCreatedUTC' -and $value -is [datetime]) {
                    # This Exchange property is defined in UTC even when its DateTime lacks a Kind.
                    if ($value.Kind -eq [DateTimeKind]::Unspecified) {
                        $value = [datetime]::SpecifyKind($value, [DateTimeKind]::Utc)
                    }
                    $record[$name] = $value.ToUniversalTime().ToString('o', [Globalization.CultureInfo]::InvariantCulture)
                } elseif ($name -eq 'EmailAddresses' -and ($value -is [string] -or $value -is [Collections.IEnumerable])) {
                    $record[$name] = @(foreach ($address in $value) {
                        if ($address -is [string] -or ($null -ne $address -and
                            $address.GetType().FullName -like 'Microsoft.Exchange.Data.*ProxyAddress')) {
                            if ([string]$address -match '^smtp:') { [string]$address }
                        } else { @{ invalidType = $true } }
                    })
                } elseif ($name -eq 'ResourceProvisioningOptions' -and
                    $value -is [Collections.IEnumerable] -and $value -isnot [string]) {
                    $record[$name] = @(foreach ($item in $value) {
                        if ($item -is [string] -and $item.Length -le 256) { $item }
                        else { @{ invalidType = $true } }
                    })
                } elseif ($name -eq 'Description' -and
                    $value -is [Collections.IEnumerable] -and $value -isnot [string]) {
                    # Get-DistributionGroup documents Description as a multi-valued string property. A collection with
                    # any non-string item stays invalid as a whole, so no placeholder text can reach the report.
                    $items = @($value)
                    if (@($items | Where-Object { $_ -isnot [string] }).Count -eq 0) { $record[$name] = [string[]]$items }
                    else { $record[$name] = @{ invalidType = $true } }
                } elseif ($value -is [string] -or $value -is [bool]) {
                    $record[$name] = $value
                } elseif ($value -is [guid] -or $value -is [enum] -or
                    ($name -eq 'PrimarySmtpAddress' -and $value.GetType().FullName -eq 'Microsoft.Exchange.Data.SmtpAddress')) {
                    $record[$name] = $value.ToString()
                } else {
                    $record[$name] = @{ invalidType = $true }
                }
            }
            $records.Add($record)
        }
    } catch {
        $status = $_.Exception.Response.StatusCode
        if ($records.Count -gt 0) { $state = 'partial' }
        elseif ($_.CategoryInfo.Category -eq 'PermissionDenied' -or [int]$status -eq 403) { $state = 'permission_denied' }
        else { $state = 'failed' }
    }
    if ($records.Count -gt 2000) { return 'limit_exceeded' }
    $entry.records = $records.ToArray()
    if ($state -eq 'ok' -and $records.Count -eq 0) { return 'empty' }
    return $state
}

$attempted = $false
try {
    Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1
    if (@(Get-ConnectionInformation).Count -ne 0) { throw 'Unexpected existing session.' }
    $result.stage = 'connect'
    $attempted = $true
    Connect-ExchangeOnline -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName $commands -ShowBanner:$false -EnableErrorReporting:$false | Out-Null
    $connections = @(Get-ConnectionInformation)
    if ($connections.Count -eq 1 -and $connections[0].State -eq 'Connected' -and
        $connections[0].TokenStatus -eq 'Active' -and $connections[0].IsEopSession -eq $false -and
        $connections[0].CertificateAuthentication -eq $false) {
        $result.accepted = $true
        $result.stage = 'identity'
        $result.tenantMatch = [string]$connections[0].TenantID -eq $pilot.tenant
        # UserPrincipalName can echo a routing hint. The caller already checked
        # the approved object ID against the claims of this same bearer.
        if ($result.tenantMatch) {
            $result.stage = 'reads'
            if ($mailFlow) {
                $result.transport = Read-MailFlow 'Get-TransportConfig'
                $result.organization = Read-MailFlow 'Get-OrganizationConfig'
            }
            if ($mailboxes) { $result.mailboxes = Read-Mailboxes }
            if ($groups) {
                foreach ($command in $groupCommands) { $result.groups[$command] = Read-Groups $command }
            }
        }
    }
} catch {
    # PowerShell errors can contain request details. Only the sanitized failure facts are returned.
    $result.failure = Get-SafeFailure $_
} finally {
    $pilot = $null
    if ($attempted) {
        try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch {}
        # The end state is verified: no connection remains. Disconnect can report an error when a refused connection left no session.
        try { $result.disconnected = @(Get-ConnectionInformation).Count -eq 0 } catch {}
    }
}
Write-Output ($result | ConvertTo-Json -Depth 6 -Compress)
`;

// Local Windows development only. Collection values stay server-side; the pilot route returns structural counts.
const defenderPilotScript = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$pilot = [Console]::In.ReadToEnd() | ConvertFrom-Json
$approved = @('Get-HostedContentFilterPolicy', 'Get-HostedContentFilterRule', 'Get-DkimSigningConfig')
$importApproved = @('Get-HostedConnectionFilterPolicy', 'Get-HostedOutboundSpamFilterPolicy', 'Get-HostedOutboundSpamFilterRule', 'Get-AntiPhishPolicy', 'Get-AntiPhishRule', 'Get-MalwareFilterPolicy', 'Get-MalwareFilterRule', 'Get-SafeAttachmentPolicy', 'Get-SafeAttachmentRule', 'Get-SafeLinksPolicy', 'Get-SafeLinksRule', 'Get-TenantAllowBlockListItems:Sender', 'Get-TenantAllowBlockListItems:Url', 'Get-TenantAllowBlockListItems:FileHash', 'Get-TenantAllowBlockListItems:IP')
$command = [string]$pilot.command
$baseCommand = $command.Split(':')[0]
$listType = if ($command.StartsWith('Get-TenantAllowBlockListItems:')) { $command.Split(':')[1] } else { $null }
$fields = @{
    'Get-SafeAttachmentPolicy' = @('Name','IsDefault','Enabled','Enable','Action','Redirect','RedirectAddress','QuarantineTag')
    'Get-SafeAttachmentRule' = @('Name','Enabled','State','Priority','SafeAttachmentPolicy','SentTo','SentToMemberOf','RecipientDomainIs','ExceptIfSentTo','ExceptIfSentToMemberOf','ExceptIfRecipientDomainIs','Comments')
    'Get-SafeLinksPolicy' = @('Name','IsDefault','Enabled','EnableSafeLinksForEmail','EnableSafeLinksForTeams','EnableSafeLinksForOffice','ScanUrls','DeliverMessageAfterScan','EnableForInternalSenders','TrackUserClicks','TrackClicks','AllowClickThrough','DisableUrlRewrite','DoNotRewriteUrls','EnableOrganizationBranding','QuarantineTag')
    'Get-SafeLinksRule' = @('Name','Enabled','State','Priority','SafeLinksPolicy','SentTo','SentToMemberOf','RecipientDomainIs','ExceptIfSentTo','ExceptIfSentToMemberOf','ExceptIfRecipientDomainIs','Comments')
    'Get-TenantAllowBlockListItems:Sender' = @('Value','Action','ExpirationDate','CreatedDateTime','LastModifiedDateTime')
    'Get-TenantAllowBlockListItems:Url' = @('Value','Action','ExpirationDate','CreatedDateTime','LastModifiedDateTime')
    'Get-TenantAllowBlockListItems:FileHash' = @('Value','Action','ExpirationDate','CreatedDateTime','LastModifiedDateTime')
    'Get-TenantAllowBlockListItems:IP' = @('Value','Action','ExpirationDate','CreatedDateTime','LastModifiedDateTime')
    'Get-HostedConnectionFilterPolicy' = @('Name','IsDefault','IPAllowList','IPBlockList','EnableSafeList')
    'Get-HostedOutboundSpamFilterPolicy' = @('Name','IsDefault','Enabled','AutoForwardingMode','RecipientLimitExternalPerHour','RecipientLimitInternalPerHour','RecipientLimitPerDay','ActionWhenThresholdReached','BccSuspiciousOutboundMail','BccSuspiciousOutboundAdditionalRecipients','NotifyOutboundSpam','NotifyOutboundSpamRecipients')
    'Get-HostedOutboundSpamFilterRule' = @('Name','Enabled','State','Priority','HostedOutboundSpamFilterPolicy','From','FromMemberOf','SenderDomainIs','ExceptIfFrom','ExceptIfFromMemberOf','ExceptIfSenderDomainIs','Comments')
    'Get-AntiPhishPolicy' = @('Name','IsDefault','Enabled','PhishThresholdLevel','EnableSpoofIntelligence','EnableTargetedUserProtection','TargetedUsersToProtect','EnableOrganizationDomainsProtection','EnableTargetedDomainsProtection','TargetedDomainsToProtect','ExcludedSenders','ExcludedDomains','EnableMailboxIntelligence','EnableMailboxIntelligenceProtection','AuthenticationFailAction','MailboxIntelligenceProtectionAction','TargetedUserProtectionAction','TargetedDomainProtectionAction','HonorDmarcPolicy','DmarcQuarantineAction','DmarcRejectAction','SpoofQuarantineTag','TargetedUserQuarantineTag','TargetedDomainQuarantineTag','MailboxIntelligenceQuarantineTag','EnableFirstContactSafetyTips','EnableSimilarUsersSafetyTips','EnableSimilarDomainsSafetyTips','EnableUnusualCharactersSafetyTips','EnableUnauthenticatedSender','EnableViaTag')
    'Get-AntiPhishRule' = @('Name','Enabled','State','Priority','AntiPhishPolicy','SentTo','SentToMemberOf','RecipientDomainIs','ExceptIfSentTo','ExceptIfSentToMemberOf','ExceptIfRecipientDomainIs','Comments')
    'Get-MalwareFilterPolicy' = @('Name','IsDefault','Enabled','EnableFileFilter','FileTypes','FileTypeAction','ZapEnabled','EnableInternalSenderAdminNotifications','EnableExternalSenderAdminNotifications','InternalSenderAdminAddress','ExternalSenderAdminAddress','CustomNotifications','QuarantineTag')
    'Get-MalwareFilterRule' = @('Name','Enabled','State','Priority','MalwareFilterPolicy','SentTo','SentToMemberOf','RecipientDomainIs','ExceptIfSentTo','ExceptIfSentToMemberOf','ExceptIfRecipientDomainIs','Comments')
    'Get-HostedContentFilterPolicy' = @('Name','Kind','IsDefault','Enabled','BulkThreshold','BulkSpamAction','SpamAction','HighConfidenceSpamAction','PhishSpamAction','HighConfidencePhishAction','EnableRegionBlockList','RegionBlockList','EnableLanguageBlockList','LanguageBlockList','MarkAsSpamEmptyMessages','MarkAsSpamJavaScriptInHtml','MarkAsSpamFramesInHtml','MarkAsSpamObjectTagsInHtml','MarkAsSpamFormTagsInHtml','MarkAsSpamWebBugsInHtml','MarkAsSpamSpfRecordHardFail','MarkAsSpamFromAddressAuthFail')
    'Get-HostedContentFilterRule' = @('Name','Kind','Enabled','Priority','HostedContentFilterPolicy','SentTo','SentToMemberOf','RecipientDomainIs','ExceptIfSentTo','ExceptIfSentToMemberOf','ExceptIfRecipientDomainIs','Comments')
    'Get-DkimSigningConfig' = @('Name','Enabled','Status','Selector1CNAME','Selector2CNAME')
}
# PowerShell 7 reads every JSON number as [long]. Windows PowerShell 5.1 reads the same number as [int] when it fits.
function Test-Int($value) {
    return $value -is [int] -or ($PSVersionTable.PSVersion.Major -gt 5 -and $value -is [long] -and
        $value -ge [int]::MinValue -and $value -le [int]::MaxValue)
}
function Convert-DefenderValue($value) {
    if ($value -is [datetime]) { return $value.ToString('o',[Globalization.CultureInfo]::InvariantCulture) }
    if ($value -is [uint32]) { return [long]$value }
    if ($null -eq $value -or $value -is [bool] -or $value -is [string] -or (Test-Int $value)) { return $value }
    if ($value -is [enum]) { return $value.ToString() }
    if ($value.GetType().FullName -eq 'Microsoft.Exchange.Data.SmtpAddress') { return $value.ToString() }
    if ($value -is [Collections.IEnumerable] -and $value -isnot [string]) {
        $items = @()
        foreach ($item in $value) {
            if ($item -is [uint32]) { $items += ,[long]$item; continue }
            if ($null -eq $item -or $item -is [bool] -or $item -is [string] -or (Test-Int $item)) { $items += ,$item }
            elseif ($item -is [enum] -or $item.GetType().FullName -eq 'Microsoft.Exchange.Data.SmtpAddress') { $items += $item.ToString() }
            else { return @{ invalidType = $true } }
        }
        return ,$items
    }
    return @{ invalidType = $true }
}
# Documented properties that tell preset, built-in and custom policies apart, and the rule state. Only the expected
# values are copied, as plain text; anything else leaves the row as it was read.
function Add-DefenderClass($item, $row) {
    $type = [string]$item.PSObject.Properties['RecommendedPolicyType'].Value
    $state = [string]$item.PSObject.Properties['State'].Value
    if ($command -clike 'Get-*Policy' -and ($row['IsDefault'] -eq $false -or
        ($command -ceq 'Get-SafeLinksPolicy' -and -not $row.Contains('IsDefault')))) {
        if ($item.PSObject.Properties['IsBuiltInProtection'].Value -is [bool] -and $item.IsBuiltInProtection) { $row['Kind'] = 'built_in' }
        elseif ('Standard', 'Strict' -ccontains $type) { $row['Kind'] = 'preset'; $row['RecommendedPolicyType'] = $type }
        elseif ($type -ceq 'Custom') { $row['Kind'] = 'custom' }
    } elseif ($command -ceq 'Get-HostedContentFilterRule' -and 'Enabled', 'Disabled' -ccontains $state) { $row['State'] = $state }
}
$result = [ordered]@{
    connection = 'not_attempted'
    sessionIdentity = 'unverified'
    imported = $false
    cleanup = 'not_required'
    stage = 'runtime'
    failure = $null
    execution = 'not_attempted'
    count = 0
    limitExceeded = $false
    fields = [ordered]@{}
    defaultCount = 0
    customCount = 0
    unknownDefaultCount = 0
    relationshipDigests = @()
    capturedAt = $null
}
$attempted = $false
try {
    if ($pilot.importOnly -eq $true -or $pilot.readOnly -eq $true) {
        if ($importApproved -cnotcontains $command) { throw 'Invalid import-only command.' }
    } elseif ($approved -cnotcontains $command) { throw 'Invalid pilot command.' }
    Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1
    if (@(Get-ConnectionInformation).Count -ne 0) { throw 'Unexpected existing session.' }
    $result.stage = 'connect'
    $attempted = $true
    $result.cleanup = 'unconfirmed'
    Connect-ExchangeOnline -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName @($baseCommand) -ShowBanner:$false -EnableErrorReporting:$false | Out-Null
    $result.connection = 'accepted'
    $result.stage = 'identity'
    $connections = @(Get-ConnectionInformation)
    if ($connections.Count -eq 1 -and $connections[0].State -eq 'Connected' -and
        $connections[0].TokenStatus -eq 'Active' -and $connections[0].IsEopSession -eq $false -and
        $connections[0].CertificateAuthentication -eq $false) {
        if ([string]$connections[0].TenantID -eq $pilot.tenant) {
            $result.sessionIdentity = 'verified'
            $result.stage = 'import'
            $result.imported = [bool](Get-Command -Name $baseCommand -ListImported -ErrorAction SilentlyContinue)
            if ($result.imported) {
                if ($pilot.importOnly -eq $true) {
                    $result.stage = 'complete'
                } else {
                $result.stage = 'read'
                $result.execution = 'failed'
                $result.capturedAt = [datetime]::UtcNow.ToString('o')
                $collected = [Collections.Generic.List[object]]::new()
                $readFailure = $null
                try {
                    if ($null -ne $listType) { $read = { & $baseCommand -ListType $listType -ErrorAction Stop } }
                    else { $read = { & $baseCommand -ErrorAction Stop } }
                    & $read | ForEach-Object {
                        if ($collected.Count -ge 2001) { throw 'Defender record limit exceeded.' }
                        $collected.Add($_)
                    }
                } catch { $readFailure = $_ }
                $records = $collected.ToArray()
                $result.count = [Math]::Min($records.Count, 2000)
                $result.limitExceeded = $records.Count -gt 2000
                $records = @($records | Select-Object -First 2000)
                if ($pilot.collect -eq $true) {
                    $projected = @()
                    foreach ($item in $records) {
                        $row = [ordered]@{}
                        foreach ($name in $fields[$command]) {
                            $property = $item.PSObject.Properties[$name]
                            if ($null -ne $property) { $row[$name] = Convert-DefenderValue $property.Value }
                        }
                        Add-DefenderClass $item $row
                        $nameProperty = $item.PSObject.Properties['Name']
                        if ($null -ne $nameProperty -and $nameProperty.Value -is [string]) { $row['id'] = $nameProperty.Value }
                        if ($null -ne $listType) {
                            $row['ListType'] = $listType
                            $idProperty = $item.PSObject.Properties['Id']
                            if ($null -ne $idProperty -and $null -ne $idProperty.Value) { $row['id'] = [string]$idProperty.Value }
                            elseif ($row['Value'] -is [string] -and $row['Action'] -is [string]) { $row['id'] = $row['Value'] + '|' + $row['Action'] }
                        }
                        $projected += ,$row
                    }
                    $result.records = $projected
                }
                foreach ($field in $fields[$command]) {
                    $present = 0; $nullCount = 0; $types = @{}
                    foreach ($record in $records) {
                        $property = $record.PSObject.Properties[$field]
                        if ($null -ne $property) {
                            $present++
                            if ($null -eq $property.Value) { $nullCount++ }
                            else { $type = $property.Value.GetType().FullName; $types[$type] = 1 + [int]$types[$type] }
                        }
                    }
                    $result.fields[$field] = [ordered]@{ present = $present; null = $nullCount; missing = $records.Count - $present; types = @($types.Keys | Sort-Object) }
                }
                if ($command -in @('Get-HostedContentFilterPolicy','Get-HostedConnectionFilterPolicy','Get-HostedOutboundSpamFilterPolicy','Get-AntiPhishPolicy','Get-MalwareFilterPolicy','Get-SafeAttachmentPolicy','Get-SafeLinksPolicy')) {
                    foreach ($record in $records) {
                        if ($record.PSObject.Properties['IsDefault'] -and $record.IsDefault -is [bool]) {
                            if ($record.IsDefault) { $result.defaultCount++ } else { $result.customCount++ }
                        } else { $result.unknownDefaultCount++ }
                    }
                }
                if ($command -in @('Get-HostedContentFilterPolicy','Get-HostedContentFilterRule','Get-HostedOutboundSpamFilterPolicy','Get-HostedOutboundSpamFilterRule','Get-AntiPhishPolicy','Get-AntiPhishRule','Get-MalwareFilterPolicy','Get-MalwareFilterRule','Get-SafeAttachmentPolicy','Get-SafeAttachmentRule','Get-SafeLinksPolicy','Get-SafeLinksRule')) {
                    $key = [Convert]::FromBase64String([string]$pilot.digestKey)
                    $hmac = [Security.Cryptography.HMACSHA256]::new($key)
                    try {
                        foreach ($record in $records) {
                            $field = if ($command -in @('Get-HostedContentFilterPolicy','Get-HostedOutboundSpamFilterPolicy','Get-AntiPhishPolicy','Get-MalwareFilterPolicy','Get-SafeAttachmentPolicy','Get-SafeLinksPolicy')) { 'Name' } elseif ($command -eq 'Get-HostedOutboundSpamFilterRule') { 'HostedOutboundSpamFilterPolicy' } elseif ($command -eq 'Get-AntiPhishRule') { 'AntiPhishPolicy' } elseif ($command -eq 'Get-MalwareFilterRule') { 'MalwareFilterPolicy' } elseif ($command -eq 'Get-SafeAttachmentRule') { 'SafeAttachmentPolicy' } elseif ($command -eq 'Get-SafeLinksRule') { 'SafeLinksPolicy' } else { 'HostedContentFilterPolicy' }
                            $value = $record.PSObject.Properties[$field].Value
                            if ($value -is [string] -and $value.Trim()) {
                                $bytes = [Text.Encoding]::UTF8.GetBytes($value.Trim().ToLowerInvariant())
                                $result.relationshipDigests += [Convert]::ToBase64String($hmac.ComputeHash($bytes))
                            }
                        }
                    } finally { $hmac.Dispose(); [Array]::Clear($key,0,$key.Length) }
                }
                if ($result.limitExceeded) { $result.execution = 'limit_exceeded' }
                elseif ($null -ne $readFailure) {
                    $status = $readFailure.Exception.Response.StatusCode
                    if ($records.Count -gt 0) { $result.execution = 'partial' }
                    elseif ($readFailure.CategoryInfo.Category -eq 'PermissionDenied' -or [int]$status -eq 403) { $result.execution = 'permission_denied' }
                    else { $result.execution = 'failed' }
                } else { $result.execution = 'succeeded' }
                if ($null -ne $readFailure) {
                    $result.failure = [ordered]@{
                        category = [string]$readFailure.CategoryInfo.Category
                        exceptionType = $readFailure.Exception.GetType().Name
                        webStatus = 'none'
                        httpStatus = if ($null -ne $readFailure.Exception.Response.StatusCode) { [int]$readFailure.Exception.Response.StatusCode } else { 0 }
                    }
                }
                }
            }
            $result.stage = 'complete'
        } else {
            $result.sessionIdentity = 'mismatch'
        }
    }
} catch {
    if ($result.stage -eq 'connect') { $result.connection = 'failed' }
    # Never return raw messages. Only fixed .NET types, enums and numeric status.
    $failure = [ordered]@{
        category = [string]$_.CategoryInfo.Category
        exceptionType = $_.Exception.GetType().Name
        webStatus = 'none'
        httpStatus = 0
    }
    $cause = $_.Exception
    for ($depth = 0; $depth -lt 4 -and $null -ne $cause; $depth++) {
        if ($cause -is [System.Net.WebException]) {
            $failure.webStatus = [string]$cause.Status
            if ($cause.Response -is [System.Net.HttpWebResponse]) {
                $failure.httpStatus = [int]$cause.Response.StatusCode
            }
        } elseif ($failure.httpStatus -eq 0 -and $null -ne $cause.StatusCode) {
            $failure.httpStatus = [int]$cause.StatusCode
        }
        $cause = $cause.InnerException
    }
    $result.failure = $failure
} finally {
    $pilot = $null
    if ($attempted) {
        try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch {}
        # The end state is verified: no connection remains. Disconnect can report an error when a refused connection left no session.
        try { if (@(Get-ConnectionInformation).Count -eq 0) { $result.cleanup = 'confirmed' } } catch {}
    }
}
Write-Output ($result | ConvertTo-Json -Depth 8 -Compress)
`;

// Fixed IPPS import/read pilot; the targeted mode reads only label Settings and DLP metadata.
const purviewImportScript = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
# The stdin launcher has already read the job line; a direct run (offline replay) still reads it from stdin.
$pilot = $(if ($null -ne $workerJob) { $workerJob } else { [Console]::In.ReadToEnd() }) | ConvertFrom-Json
$commands = @('Get-Label', 'Get-LabelPolicy', 'Get-DlpCompliancePolicy', 'Get-DlpComplianceRule')
# Sanitized failure facts only: fixed .NET type names, the numeric HTTP status and AADSTS codes, never message text.
function Get-SafeFailure($err) {
    $failure = [ordered]@{ category = [string]$err.CategoryInfo.Category; exceptionType = [string]$err.Exception.GetType().Name;
        innerType = 'none'; webStatus = 'none'; httpStatus = 0; aadstsCodes = @(); origin = @(); pathScope = 'none'; messageClass = 'none' }
    $cause = $err.Exception
    for ($depth = 0; $depth -lt 4 -and $null -ne $cause; $depth++) {
        if ($depth -gt 0 -and $failure.innerType -eq 'none') { $failure.innerType = [string]$cause.GetType().Name }
        if ($cause -is [System.Net.WebException]) {
            $failure.webStatus = [string]$cause.Status
            if ($cause.Response -is [System.Net.HttpWebResponse]) { $failure.httpStatus = [int]$cause.Response.StatusCode }
        } elseif ($failure.httpStatus -eq 0 -and $null -ne $cause.StatusCode) {
            try { $failure.httpStatus = [int]$cause.StatusCode } catch {}
        }
        foreach ($match in [regex]::Matches([string]$cause.Message, 'AADSTS[0-9]{1,7}')) {
            if ($failure.aadstsCodes -cnotcontains $match.Value -and $failure.aadstsCodes.Count -lt 4) { $failure.aadstsCodes += $match.Value }
        }
        # Origin of the exception: the first .NET method names only (no arguments, paths or message text).
        if ($failure.origin.Count -eq 0) {
            foreach ($frame in [regex]::Matches([string]$cause.StackTrace, '(?m)^\s*at ([A-Za-z_][A-Za-z0-9_.<>+]{0,119})\(')) {
                if ($failure.origin.Count -lt 4) { $failure.origin += $frame.Groups[1].Value }
            }
        }
        # A local file-system refusal is told apart from a service refusal by the kind of location only, never the path.
        # The module's own script throws this exact text when the service returned no usable command definitions. Only the
        # fixed class is recorded, never message text.
        if ($failure.messageClass -eq 'none' -and [string]$cause.Message -ceq 'Module could not be correctly formed. Please run Connect-ExchangeOnline again.') { $failure.messageClass = 'module_not_formed' }
        if ($failure.pathScope -eq 'none' -and ($cause -is [System.UnauthorizedAccessException] -or $cause -is [System.IO.IOException])) {
            $failure.pathScope = 'unnamed'
            $named = [regex]::Match([string]$cause.Message, "path '([^']{1,260})'")
            if ($named.Success) {
                $failure.pathScope = 'other'
                foreach ($entry in @(@('temp', $env:TEMP), @('localappdata', $env:LOCALAPPDATA), @('appdata', $env:APPDATA), @('programdata', $env:ProgramData), @('windows', $env:SystemRoot), @('profile', $env:USERPROFILE))) {
                    if (-not $entry[1]) { continue }
                    # .NET names the full path, but a variable may hold a short (8.3) form such as RUNNER~1: compare both forms.
                    $full = [string]$entry[1]
                    try { $full = [IO.Path]::GetFullPath($full) } catch {}
                    if ($named.Groups[1].Value.StartsWith([string]$entry[1], [StringComparison]::OrdinalIgnoreCase) -or $named.Groups[1].Value.StartsWith($full, [StringComparison]::OrdinalIgnoreCase)) { $failure.pathScope = $entry[0]; break }
                }
            }
        }
        $cause = $cause.InnerException
    }
    return $failure
}
$fields = @{
    'Get-Label' = @('Name', 'DisplayName', 'Priority', 'ContentType', 'Guid', 'Tooltip', 'Comment',
        'Settings', 'LabelActions', 'CreatedBy', 'WhenCreated', 'WhenChanged', 'LastModifiedBy', 'ParentId',
        'EncryptionEnabled', 'ApplyContentMarkingHeaderEnabled', 'ApplyContentMarkingFooterEnabled',
        'ApplyWaterMarkingEnabled', 'ImmutableId', 'IsParent', 'Conditions', 'EncryptionProtectionType',
        'EncryptionTemplateId', 'EncryptionContentExpiredOnDateInDaysOrNever', 'EncryptionOfflineAccessDays',
        'EncryptionDoNotForward', 'EncryptionEncryptOnly', 'EncryptionPromptUser', 'EncryptionRightsDefinitions',
        'ApplyContentMarkingHeaderText', 'ApplyContentMarkingHeaderFontSize', 'ApplyContentMarkingHeaderFontColor',
        'ApplyContentMarkingHeaderAlignment', 'ApplyContentMarkingHeaderMargin', 'ApplyContentMarkingFooterText',
        'ApplyContentMarkingFooterFontSize', 'ApplyContentMarkingFooterFontColor',
        'ApplyContentMarkingFooterAlignment', 'ApplyContentMarkingFooterMargin', 'ApplyWaterMarkingText',
        'ApplyWaterMarkingFontSize', 'ApplyWaterMarkingFontColor', 'ApplyWaterMarkingLayout',
        'TeamsProtectionEnabled', 'TeamsLobbyRestrictionEnforced', 'TeamsLobbyBypassScope',
        'TeamsPresentersRestrictionEnforced', 'TeamsAllowedPresenters', 'TeamsWhoCanRecord',
        'TeamsRecordAutomatically', 'TeamsAllowMeetingChat', 'TeamsCopyRestrictionEnforced',
        'TeamsEndToEndEncryptionEnabled', 'TeamsVideoWatermark')
    'Get-LabelPolicy' = @('Name', 'Labels', 'Priority', 'CreatedBy', 'WhenCreated', 'WhenChanged',
        'Comment', 'Settings', 'ExchangeLocation', 'ExchangeLocationException', 'PolicyRBACScopes')
    'Get-DlpCompliancePolicy' = @('Name', 'Mode', 'Priority', 'Guid', 'Comment', 'Enabled',
        'DistributionStatus', 'WhenChanged', 'CreatedBy', 'ExchangeLocation', 'SharePointLocation',
        'OneDriveLocation', 'TeamsLocation', 'EndpointDlpLocation', 'SharePointLocationException',
        'OneDriveLocationException', 'TeamsLocationException', 'EndpointDlpLocationException',
        'ExchangeLocationException', 'PowerBIDlpLocation', 'PowerBIDlpLocationException', 'PolicyRBACScopes', 'EnforcementPlanes',
        'IsSimulationPolicy', 'Locations', 'ExchangeSenderMemberOf', 'ExchangeSenderMemberOfException',
        'OneDriveSharedBy', 'OneDriveSharedByMemberOf', 'ExceptIfOneDriveSharedBy',
        'ExceptIfOneDriveSharedByMemberOf', 'ExchangeAdaptiveScopes', 'ExchangeAdaptiveScopesException',
        'SharePointAdaptiveScopes', 'SharePointAdaptiveScopesException', 'OneDriveAdaptiveScopes',
        'OneDriveAdaptiveScopesException', 'TeamsAdaptiveScopes', 'TeamsAdaptiveScopesException',
        'EndpointDlpAdaptiveScopes', 'EndpointDlpAdaptiveScopesException')
    'Get-DlpComplianceRule' = @('Name', 'Policy', 'Priority', 'WhenChanged', 'AdvancedRule',
        'BlockAccess', 'NotifyUser', 'NotifyPolicyTipCustomText', 'GenerateIncidentReport', 'GenerateAlert',
        'RestrictAccess', 'Disabled', 'Mode', 'BlockAccessScope', 'EndpointDlpRestrictions', 'RestrictWebGrounding',
        'EnforcePortalAccess', 'EncryptRMSTemplate', 'NotifyUserType', 'NotifyPolicyTipDisplayOption',
        'NotifyAllowOverride', 'NotifyOverrideRequirements', 'ReportSeverityLevel', 'AlertProperties')
}
# Normal-collection projections for the properties verified by the live Purview Property Diagnostic.
$invalidValue = [object]::new()
# PowerShell 7 reads every JSON number as [long]. Windows PowerShell 5.1 reads the same number as [int] when it fits.
function Test-Int($value) {
    return $value -is [int] -or ($PSVersionTable.PSVersion.Major -gt 5 -and $value -is [long] -and
        $value -ge [int]::MinValue -and $value -le [int]::MaxValue)
}
# Enumerations, numbers and settings text: text (multi-line allowed), Boolean or 32-bit integer; or a list of text.
$valueFields = @('EncryptionProtectionType', 'EncryptionTemplateId', 'EncryptionContentExpiredOnDateInDaysOrNever',
    'EncryptionOfflineAccessDays', 'EncryptionDoNotForward', 'EncryptionEncryptOnly', 'EncryptionPromptUser',
    'EncryptionRightsDefinitions', 'ApplyContentMarkingHeaderText', 'ApplyContentMarkingHeaderFontSize',
    'ApplyContentMarkingHeaderFontColor', 'ApplyContentMarkingHeaderAlignment', 'ApplyContentMarkingHeaderMargin',
    'ApplyContentMarkingFooterText', 'ApplyContentMarkingFooterFontSize', 'ApplyContentMarkingFooterFontColor',
    'ApplyContentMarkingFooterAlignment', 'ApplyContentMarkingFooterMargin', 'ApplyWaterMarkingText',
    'ApplyWaterMarkingFontSize', 'ApplyWaterMarkingFontColor', 'ApplyWaterMarkingLayout', 'TeamsProtectionEnabled',
    'TeamsLobbyRestrictionEnforced', 'TeamsLobbyBypassScope', 'TeamsPresentersRestrictionEnforced',
    'TeamsAllowedPresenters', 'TeamsWhoCanRecord', 'TeamsRecordAutomatically', 'TeamsAllowMeetingChat',
    'TeamsCopyRestrictionEnforced', 'TeamsEndToEndEncryptionEnabled', 'TeamsVideoWatermark', 'EnforcementPlanes',
    'Mode', 'BlockAccessScope', 'EncryptRMSTemplate', 'NotifyUserType', 'NotifyPolicyTipDisplayOption',
    'NotifyAllowOverride', 'NotifyOverrideRequirements', 'ReportSeverityLevel')
# Hashtable collections (verified as dictionaries): every key and value kept in source order.
$entryFields = @('RestrictAccess', 'EndpointDlpRestrictions', 'AlertProperties')
# Identifier or name lists: administrative unit object IDs and Power BI locations.
$nameListFields = @('PolicyRBACScopes', 'PowerBIDlpLocation', 'PowerBIDlpLocationException')
# DLP policy cmdlet reference: Exchange and OneDrive are limited by these group and account lists. They have a meaning only for
# a policy that includes the location, directly or by adaptive scopes, and a backend from before this change refuses them,
# so they are sent only then. Exclusions by adaptive scopes are sent, also when empty, for a policy that uses such scopes.
$scopedFields = @{ ExchangeSenderMemberOf = 'ExchangeLocation'; ExchangeSenderMemberOfException = 'ExchangeLocation'
    OneDriveSharedBy = 'OneDriveLocation'; OneDriveSharedByMemberOf = 'OneDriveLocation'
    ExceptIfOneDriveSharedBy = 'OneDriveLocation'; ExceptIfOneDriveSharedByMemberOf = 'OneDriveLocation' }
function ConvertTo-PurviewScalar($value) {
    if ($value -is [bool]) { return $value }
    if ($value -is [int] -or $value -is [long] -or $value -is [int16] -or $value -is [byte] -or $value -is [uint32]) {
        if ([long]$value -ge -2147483648 -and [long]$value -le 2147483647) { return [int]$value }
        return $invalidValue
    }
    if ($value -is [guid]) { return $value.ToString('D') }
    if ($value -is [enum] -or $value -is [string]) {
        $text = [string]$value
        if (Test-PurviewMultilineText $text 2048) { return $text }
    }
    return $invalidValue
}
function ConvertTo-PurviewValue($value) {
    if ($value -is [Collections.IEnumerable] -and $value -isnot [string] -and $value -isnot [Collections.IDictionary]) {
        $items = @()
        foreach ($item in $value) {
            $text = ConvertTo-PurviewScalar $item
            if ($items.Count -ge 64 -or $null -eq $item -or [object]::ReferenceEquals($text, $invalidValue)) { return $invalidValue }
            $items += [string]$text
        }
        return ,$items
    }
    return ConvertTo-PurviewScalar $value
}
# A nested group of settings, or a list of them (for example an endpoint restriction per network location), as text:
# one line per group, 'key: value; key: value', with the returned keys and values. Deeper nesting is not converted.
function ConvertTo-PurviewNested($value) {
    $groups = if ($value -is [Collections.IEnumerable] -and $value -isnot [string] -and $value -isnot [Collections.IDictionary]) { @($value) } else { @(,$value) }
    if ($groups.Count -eq 0 -or $groups.Count -gt 64) { return $invalidValue }
    $lines = @()
    foreach ($group in $groups) {
        if ($null -eq $group) { return $invalidValue }
        $settings = [ordered]@{}
        if ($group -is [Collections.IDictionary]) {
            $keys = if ($PSVersionTable.PSVersion.Major -ge 7 -and $group -is [hashtable]) { @($group.Keys | Sort-Object) } else { @($group.Keys) }
            foreach ($key in $keys) { $settings[[string]$key] = $group[$key] }
        } elseif ($group.GetType().FullName -ceq 'System.Management.Automation.PSCustomObject') {
            foreach ($member in $group.PSObject.Properties) { $settings[$member.Name] = $member.Value }
        }
        if ($settings.Count -eq 0 -or $settings.Count -gt 32) { return $invalidValue }
        $parts = @()
        foreach ($entry in $settings.GetEnumerator()) {
            if ($entry.Key -notmatch '^[A-Za-z][A-Za-z0-9_]{0,63}$') { return $invalidValue }
            $converted = if ($null -eq $entry.Value) { 'Not set' } else { ConvertTo-PurviewValue $entry.Value }
            if ([object]::ReferenceEquals($converted, $invalidValue)) { return $invalidValue }
            $parts += $entry.Key + ': ' + $(if (@($converted).Count -eq 0) { 'None' } else { @($converted) -join ', ' })
        }
        $lines += $parts -join '; '
    }
    $text = $lines -join [string][char]10
    if (Test-PurviewMultilineText $text 2048) { return $text }
    return $invalidValue
}
function ConvertTo-PurviewEntries($value) {
    $source = if ($value -is [Collections.IDictionary]) { @(,$value) }
        elseif ($value -is [Collections.IEnumerable] -and $value -isnot [string]) { $value }
        else { return $invalidValue }
    $entries = @()
    foreach ($item in $source) {
        if ($entries.Count -ge 128 -or $item -isnot [Collections.IDictionary] -or $item.Count -gt 32) { return $invalidValue }
        $pairs = @()
        # PowerShell 7 lists the keys of a hashtable in a new random order in every process.
        $keys = if ($PSVersionTable.PSVersion.Major -ge 7 -and $item -is [hashtable]) { @($item.Keys | Sort-Object) } else { $item.Keys }
        foreach ($key in $keys) {
            $keyName = [string]$key
            if ($keyName -notmatch '^[A-Za-z][A-Za-z0-9_]{0,63}$') { return $invalidValue }
            $raw = $item[$key]
            if ($null -eq $raw) { $pairs += [ordered]@{ Key = $keyName; Value = $null }; continue }
            $converted = ConvertTo-PurviewValue $raw
            if ([object]::ReferenceEquals($converted, $invalidValue)) { $converted = ConvertTo-PurviewNested $raw }
            # A value of another shape is marked unsupported, so it stays distinguishable from a missing key.
            if ([object]::ReferenceEquals($converted, $invalidValue)) { $pairs += [ordered]@{ Key = $keyName; Unsupported = $true } }
            else { $pairs += [ordered]@{ Key = $keyName; Value = $converted } }
        }
        $entries += [ordered]@{ Entries = $pairs }
    }
    return ,$entries
}
function ConvertTo-PurviewNames($value) {
    if ($value -isnot [Collections.IEnumerable] -or $value -is [string] -or $value -is [Collections.IDictionary]) { return $invalidValue }
    $items = @()
    foreach ($item in $value) {
        if ($items.Count -ge 2000 -or $null -eq $item) { return $invalidValue }
        $text = if ($item -is [string] -or $item -is [guid]) { [string]$item }
            elseif ($null -ne $item.PSObject.Properties['Name']) { $item.PSObject.Properties['Name'].Value } else { $null }
        if (-not (Test-PurviewText $text 2048 $true)) { return $invalidValue }
        $items += [string]$text
    }
    return ,$items
}
# Group and account lists: each entry is JSON text (or an object) with PrimarySmtpAddress and DisplayName, or a plain name.
function ConvertTo-PurviewMembers($value) {
    if ($value -isnot [Collections.IEnumerable] -or $value -is [Collections.IDictionary]) { return $invalidValue }
    $items = @()
    foreach ($item in @($value)) {
        if ($items.Count -ge 2000 -or $null -eq $item) { return $invalidValue }
        $text = if ($item -is [guid]) { [string]$item } else { $item }
        if ($item -is [string] -and $item.TrimStart() -match '^\{') {
            if ($item.Length -gt 65536) { return $invalidValue }
            try { $item = ConvertFrom-Json -InputObject $item -ErrorAction Stop } catch { return $invalidValue }
            if ($null -eq $item) { return $invalidValue }
        }
        if ($item -isnot [string] -and $item -isnot [guid]) {
            $text = $null
            foreach ($key in @('PrimarySmtpAddress', 'DisplayName', 'Name')) {
                $member = $item.PSObject.Properties[$key]
                if ($null -ne $member -and $null -ne $member.Value -and [string]$member.Value -ne '') { $text = [string]$member.Value; break }
            }
        }
        if (-not (Test-PurviewText $text 2048 $true)) { return $invalidValue }
        $items += [string]$text
    }
    return ,$items
}
$detailFields = @{
    'Get-Label' = @('Name', 'DisplayName', 'Priority', 'ContentType', 'Guid', 'Tooltip', 'Comment',
        'Settings', 'LabelActions', 'AdvancedSettings', 'CreatedBy', 'WhenCreated', 'WhenChanged',
        'LastModifiedBy', 'ParentId', 'ImmutableId', 'IsParent', 'Disabled', 'Mode', 'Workload', 'LocaleSettings',
        'Conditions', 'EncryptionEnabled', 'EncryptionProtectionType', 'EncryptionTemplateId',
        'EncryptionContentExpiredOnDateInDaysOrNever', 'EncryptionOfflineAccessDays', 'EncryptionDoNotForward',
        'EncryptionEncryptOnly', 'EncryptionPromptUser', 'EncryptionRightsDefinitions',
        'ApplyContentMarkingHeaderEnabled', 'ApplyContentMarkingHeaderText', 'ApplyContentMarkingHeaderFontSize',
        'ApplyContentMarkingHeaderFontColor', 'ApplyContentMarkingHeaderAlignment', 'ApplyContentMarkingHeaderMargin',
        'ApplyContentMarkingFooterEnabled', 'ApplyContentMarkingFooterText', 'ApplyContentMarkingFooterFontSize',
        'ApplyContentMarkingFooterFontColor', 'ApplyContentMarkingFooterAlignment', 'ApplyContentMarkingFooterMargin',
        'ApplyWaterMarkingEnabled', 'ApplyWaterMarkingText', 'ApplyWaterMarkingFontSize',
        'ApplyWaterMarkingFontColor', 'ApplyWaterMarkingLayout', 'SiteAndGroupProtectionEnabled',
        'SiteAndGroupProtectionPrivacy', 'TeamsProtectionEnabled', 'TeamsLobbyRestrictionEnforced',
        'TeamsLobbyBypassScope', 'TeamsPresentersRestrictionEnforced', 'TeamsAllowedPresenters', 'TeamsWhoCanRecord',
        'TeamsRecordAutomatically', 'TeamsAllowMeetingChat', 'TeamsCopyRestrictionEnforced',
        'TeamsEndToEndEncryptionEnabled', 'TeamsVideoWatermark')
    'Get-LabelPolicy' = @('Name', 'Labels', 'Priority', 'CreatedBy', 'WhenCreated', 'WhenChanged',
        'Comment', 'ExchangeLocation', 'ExchangeLocationException', 'ModernGroupLocation',
        'ModernGroupLocationException', 'PolicyRBACScopes', 'Settings', 'Setting', 'AdvancedSettings', 'Workload',
        'Mode', 'Enabled', 'DistributionStatus', 'Type')
    'Get-DlpCompliancePolicy' = @('Name', 'Mode', 'Priority', 'Guid', 'Comment', 'Enabled',
        'DistributionStatus', 'WhenChanged', 'CreatedBy', 'ExchangeLocation', 'SharePointLocation',
        'OneDriveLocation', 'TeamsLocation', 'EndpointDlpLocation', 'ExchangeLocationException',
        'SharePointLocationException', 'OneDriveLocationException', 'TeamsLocationException',
        'EndpointDlpLocationException', 'PowerBIDlpLocation', 'ThirdPartyAppDlpLocation',
        'OnPremisesScannerDlpLocation', 'Locations', 'EnforcementPlanes', 'PolicyRBACScopes', 'Workload',
        'IsSimulationPolicy', 'ExchangeSenderMemberOf')
    'Get-DlpComplianceRule' = @('Name', 'Policy', 'Priority', 'WhenChanged', 'Disabled', 'Mode',
        'AdvancedRule', 'IsAdvancedRule', 'ContentContainsSensitiveInformation', 'BlockAccess', 'BlockAccessScope',
        'RestrictAccess', 'EndpointDlpRestrictions', 'RestrictWebGrounding', 'EnforcePortalAccess',
        'EncryptRMSTemplate', 'NotifyUser', 'NotifyUserType', 'NotifyPolicyTipCustomText',
        'NotifyPolicyTipDisplayOption', 'NotifyEmailCustomText', 'NotifyAllowOverride', 'NotifyOverrideRequirements',
        'GenerateIncidentReport', 'IncidentReportContent', 'ReportSeverityLevel', 'GenerateAlert', 'AlertProperties',
        'AccessScope')
}
$nestedNames = @('Version', 'Condition', 'Operator', 'SubConditions', 'ConditionName', 'Value',
    'Actions', 'ActionName', 'Settings', 'Key', 'Name', 'Type', 'Enabled', 'Scope', 'LabelId',
    'MinCount', 'MaxCount', 'Confidence', 'Content', 'AttachmentAction', 'OutlookDefaultLabel',
    'TeamworkMandatory', 'teamworkdefaultlabelid', 'powerbidefaultlabelid')
function Test-PurviewText($value, [int]$maximum, [bool]$nonempty) {
    return ($value -is [string] -and $value.Length -le $maximum -and
        (-not $nonempty -or $value.Length -gt 0) -and
        $value -notmatch '[\x00-\x1f\x7f]' -and
        $value -notmatch '\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+')
}
# Descriptions, comments, policy tips and settings can be multi-line. Tab, CR and LF are kept; every other control
# character, the length bound and the token pattern are still rejected.
function Test-PurviewMultilineText($value, [int]$maximum) {
    return ($value -is [string] -and $value.Length -le $maximum -and
        $value -notmatch '[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]' -and
        $value -notmatch '\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+')
}
$collectMode = $pilot.collect -eq $true
$readMode = $pilot.readOnly -eq $true -or $collectMode
$detailShapeMode = $readMode -and -not $collectMode -and $pilot.detailShape -eq $true
$targetedMode = $readMode -and -not $collectMode -and $pilot.targeted -eq $true
if ($targetedMode -and $detailShapeMode) { throw 'Conflicting Purview pilot modes.' }
if ($readMode -and -not $collectMode) { $fields = $detailFields }
if ($readMode) {
    if ($commands -cnotcontains [string]$pilot.command) { throw 'Unapproved Purview command.' }
    if ($targetedMode -and [string]$pilot.command -notin @('Get-Label', 'Get-LabelPolicy', 'Get-DlpCompliancePolicy')) {
        throw 'Unapproved targeted Purview command.'
    }
    $commands = @([string]$pilot.command)
}
$result = [ordered]@{ connection = 'not_attempted'; sessionIdentity = 'unverified'; imports = [ordered]@{};
    cleanup = 'not_required'; stage = 'runtime'; failure = $null; execution = 'not_attempted';
    count = 0; limitExceeded = $false; fields = [ordered]@{}; records = @();
    invalidRecords = 0; capturedAt = [datetime]::UtcNow.ToString('o'); detailShapes = [ordered]@{};
    targeted = $null; markers = [ordered]@{} }
# Property diagnostic markers (detail-shape mode only): counts of fixed classes and Microsoft schema tokens. Names,
# descriptions, addresses, identifiers and setting values are never returned.
function Add-Marker([string]$bucket, $token) {
    $name = [string]$token
    if ($name -notmatch '^[A-Za-z0-9._-]{1,64}$') { $name = 'other' }
    if (-not $result.markers.Contains($bucket)) { $result.markers[$bucket] = [ordered]@{} }
    $entry = $result.markers[$bucket]
    if (-not $entry.Contains($name)) {
        if ($entry.Count -ge 64) { $name = 'overflow' }
        if (-not $entry.Contains($name)) { $entry[$name] = 0 }
    }
    $entry[$name]++
}
function Get-TextClass($value) {
    if ($null -eq $value) { return 'null' }
    if ($value -isnot [string]) { return 'non_string' }
    if ($value.Length -eq 0) { return 'empty' }
    if ($value.Length -gt 2048) { return 'over_2048' }
    if ($value -match '[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]') { return 'other_control' }
    if ($value -match '[\t\r\n]') { return 'line_break_or_tab' }
    return 'single_line'
}
function Get-RecipientClass($value) {
    $text = [string]$value
    if ($text -match '^(?i:true|false)$') { return $text.ToLowerInvariant() }
    if ($text -in @('LastModifier', 'Owner', 'SiteAdmin')) { return $text }
    if ($text -match '^[^@\s]+@[^@\s]+$') { return 'email' }
    return 'other'
}
function Add-ValueTokens([string]$bucket, $value) {
    if ($null -eq $value) { Add-Marker $bucket 'null'; return }
    if ($value -is [Collections.IEnumerable] -and $value -isnot [string] -and $value -isnot [Collections.IDictionary]) {
        $number = 0
        foreach ($item in $value) {
            if ($number -ge 32) { break }
            if ($item -is [string] -or $item -is [ValueType]) { Add-Marker $bucket ([string]$item) }
            else { Add-Marker $bucket 'object' }
            $number++
        }
        if ($number -eq 0) { Add-Marker $bucket 'empty' }
        return
    }
    if ($value -is [string] -or $value -is [ValueType]) { Add-Marker $bucket ([string]$value) }
    else { Add-Marker $bucket 'object' }
}
function Add-JsonMarkers([string]$prefix, $node, [int]$depth) {
    if ($depth -ge 32) { Add-Marker "$prefix.depth" 'over_32'; return }
    if ($node -is [string] -or $null -eq $node -or $node -is [ValueType]) { return }
    if ($node -is [Collections.IEnumerable] -and $node -isnot [Collections.IDictionary]) {
        $number = 0
        foreach ($element in $node) {
            if ($number -ge 32) { break }
            Add-JsonMarkers $prefix $element ($depth + 1)
            $number++
        }
        return
    }
    foreach ($property in @($node.PSObject.Properties | Select-Object -First 32)) {
        if ($property.Name -cmatch '^[A-Za-z]{1,40}$') { Add-Marker "$prefix.key" $property.Name }
        else { Add-Marker "$prefix.key" 'other' }
        if ($property.Name -eq 'ConditionName' -and $property.Value -is [string] -and
                $property.Value -cmatch '^[A-Za-z]{1,64}$') { Add-Marker "$prefix.conditionName" $property.Value }
        Add-JsonMarkers $prefix $property.Value ($depth + 1)
    }
}
function Add-SettingMarkers($entries, [string]$bucket) {
    if ($null -eq $entries) { Add-Marker "$bucket.entry" 'null'; return }
    foreach ($entry in @($entries | Select-Object -First 64)) {
        Add-Marker "$bucket.entry" (Get-TextClass $entry)
        if ($entry -is [string] -and $entry.Trim() -match '(?s)^\[\s*([A-Za-z][A-Za-z0-9._-]{0,63})\s*,\s*(.*?)\s*\]$') {
            $key = $Matches[1].ToLowerInvariant()
            $settingValue = $Matches[2].Trim()
            Add-Marker "$bucket.key" $key
            $shape = if ($settingValue.Length -eq 0) { 'empty' }
                elseif ($settingValue -match '^(?i:true|false)$') { 'boolean' }
                elseif ($settingValue -match '^(?i:none)$') { 'none' }
                elseif ($settingValue -match '^[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') { 'guid' }
                elseif ($settingValue -match '^-?\d+$') { 'integer' }
                elseif ($settingValue -match '[\r\n]') { 'multiline' }
                else { 'text' }
            Add-Marker "$bucket.keyShape" "$key.$shape"
        } elseif ($entry -is [string]) { Add-Marker "$bucket.key" 'unparsed' }
    }
}
function Add-LocationMarkers([string]$name, $value) {
    if ($null -eq $value) { Add-Marker "$name.name" 'null'; return }
    $number = 0
    foreach ($item in @($value)) {
        if ($number -ge 64) { break }
        $number++
        $itemName = if ($item -is [string]) { $item } else { [string]$item.PSObject.Properties['Name'].Value }
        Add-Marker "$name.name" $(if ($itemName -eq 'All') { 'All' } else { 'other' })
        $itemType = if ($item -is [string]) { $null } else { $item.PSObject.Properties['Type'] }
        if ($null -ne $itemType) { Add-Marker "$name.type" ([string]$itemType.Value) }
    }
    if ($number -eq 0) { Add-Marker "$name.name" 'empty' }
}
function Add-RecordMarkers([string]$command, $record) {
    $property = { param($name) $record.PSObject.Properties[$name] }
    foreach ($name in @('DisplayName', 'Tooltip', 'Comment', 'NotifyPolicyTipCustomText', 'NotifyEmailCustomText')) {
        $item = & $property $name
        if ($null -ne $item) { Add-Marker "$name.text" (Get-TextClass $item.Value) }
    }
    foreach ($name in @('Mode', 'DistributionStatus', 'Workload', 'Type', 'IsParent', 'Disabled', 'EnforcementPlanes',
            'IsSimulationPolicy', 'BlockAccessScope', 'NotifyUserType', 'NotifyAllowOverride',
            'NotifyPolicyTipDisplayOption', 'ReportSeverityLevel', 'IncidentReportContent', 'IsAdvancedRule',
            'EncryptionProtectionType', 'ApplyContentMarkingHeaderAlignment', 'ApplyContentMarkingFooterAlignment',
            'ApplyWaterMarkingLayout', 'TeamsLobbyBypassScope', 'TeamsAllowedPresenters', 'TeamsWhoCanRecord',
            'TeamsAllowMeetingChat', 'TeamsVideoWatermark', 'SiteAndGroupProtectionPrivacy')) {
        $item = & $property $name
        if ($null -ne $item) { Add-ValueTokens "$name.token" $item.Value }
    }
    if ($command -eq 'Get-Label') {
        $name = & $property 'Name'; $display = & $property 'DisplayName'; $guid = & $property 'Guid'
        if ($null -ne $name -and $name.Value -is [string]) {
            Add-Marker 'Name.relation' $(if ($null -ne $display -and $name.Value -ceq [string]$display.Value) {
                'equals_display_name' } else { 'differs_from_display_name' })
            Add-Marker 'Name.format' $(if ($name.Value -match '^[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
                'guid' } else { 'text' })
            if ($null -ne $guid -and $null -ne $guid.Value) {
                Add-Marker 'Name.equalsGuid' $(if ($name.Value -eq [string]$guid.Value) { 'yes' } else { 'no' })
            }
        }
        $parent = & $property 'ParentId'
        if ($null -ne $parent) {
            Add-Marker 'ParentId.kind' $(if ($null -eq $parent.Value) { 'null' } elseif ($parent.Value -is [guid] -or
                [string]$parent.Value -match '^[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') { 'guid' } else { 'text' })
        }
        $contentType = & $property 'ContentType'
        if ($null -ne $contentType -and $null -ne $contentType.Value) {
            foreach ($part in ([string]$contentType.Value -split ',')) { Add-Marker 'ContentType.token' $part.Trim() }
        }
        $settings = & $property 'Settings'
        if ($null -ne $settings) {
            Add-SettingMarkers $settings.Value 'Settings'
            $types = @(foreach ($entry in @($settings.Value)) {
                if ($entry -is [string] -and $entry.Trim() -match '(?s)^\[\s*contenttype\s*,\s*(.*?)\s*\]$') { $Matches[1].Trim() } })
            Add-Marker 'Settings.contentTypeComparison' $(if ($types.Count -eq 0) { 'absent' }
                elseif ($types.Count -gt 1) { 'multiple' }
                elseif ($null -ne $contentType -and $types[0] -eq [string]$contentType.Value) { 'equal' }
                elseif ($null -ne $contentType -and (@($types[0] -split ',' | ForEach-Object { $_.Trim() } | Sort-Object) -join ',') -eq
                    (@([string]$contentType.Value -split ',' | ForEach-Object { $_.Trim() } | Sort-Object) -join ',')) { 'same_tokens_different_order' }
                else { 'different' })
        }
        $actions = & $property 'LabelActions'
        if ($null -ne $actions -and $null -ne $actions.Value) {
            foreach ($entry in @($actions.Value | Select-Object -First 32)) {
                try { $parsed = ConvertFrom-Json -InputObject ([string]$entry) -ErrorAction Stop } catch { Add-Marker 'LabelActions.envelope' 'unparsed'; continue }
                foreach ($member in $parsed.PSObject.Properties) { Add-Marker 'LabelActions.envelope' $member.Name }
                $type = ([string]$parsed.Type).ToLowerInvariant()
                Add-Marker 'LabelActions.type' $type
                if ($null -ne $parsed.SubType) { Add-Marker 'LabelActions.subType' ([string]$parsed.SubType) }
                foreach ($setting in @($parsed.Settings | Select-Object -First 32)) {
                    if ($null -ne $setting.Key) { Add-Marker 'LabelActions.key' "$type.$(([string]$setting.Key).ToLowerInvariant())" }
                }
            }
        }
        $conditions = & $property 'Conditions'
        if ($null -ne $conditions -and $null -ne $conditions.Value) {
            foreach ($entry in @($conditions.Value | Select-Object -First 16)) {
                if ($entry -is [string]) {
                    try { Add-JsonMarkers 'Conditions' (ConvertFrom-Json -InputObject $entry -ErrorAction Stop) 0 }
                    catch { Add-Marker 'Conditions.key' 'unparsed' }
                } else { Add-Marker 'Conditions.key' 'object' }
            }
        }
    } elseif ($command -eq 'Get-LabelPolicy') {
        $labels = & $property 'Labels'
        if ($null -ne $labels -and $null -ne $labels.Value) {
            foreach ($entry in @($labels.Value | Select-Object -First 256)) {
                Add-Marker 'Labels.kind' $(if ($entry -is [guid] -or [string]$entry -match '^[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
                    'guid' } else { 'text' })
            }
        }
        $settings = & $property 'Settings'
        if ($null -ne $settings) { Add-SettingMarkers $settings.Value 'Settings' }
        foreach ($name in @('ExchangeLocation', 'ExchangeLocationException', 'ModernGroupLocation',
                'ModernGroupLocationException', 'PolicyRBACScopes')) {
            $item = & $property $name
            if ($null -ne $item) { Add-LocationMarkers $name $item.Value }
        }
    } elseif ($command -eq 'Get-DlpCompliancePolicy') {
        foreach ($name in @('ExchangeLocation', 'SharePointLocation', 'OneDriveLocation', 'TeamsLocation',
                'EndpointDlpLocation', 'ExchangeLocationException', 'SharePointLocationException',
                'OneDriveLocationException', 'TeamsLocationException', 'EndpointDlpLocationException',
                'PowerBIDlpLocation', 'ThirdPartyAppDlpLocation', 'OnPremisesScannerDlpLocation', 'PolicyRBACScopes',
                'ExchangeSenderMemberOf')) {
            $item = & $property $name
            if ($null -ne $item) { Add-LocationMarkers $name $item.Value }
        }
        $locations = & $property 'Locations'
        if ($null -ne $locations -and $locations.Value -is [string] -and $locations.Value.Length -le 65536) {
            try { Add-JsonMarkers 'Locations' (ConvertFrom-Json -InputObject $locations.Value -ErrorAction Stop) 0 }
            catch { Add-Marker 'Locations.key' 'unparsed' }
        }
    } elseif ($command -eq 'Get-DlpComplianceRule') {
        foreach ($name in @('NotifyUser', 'GenerateAlert', 'GenerateIncidentReport')) {
            $item = & $property $name
            if ($null -eq $item) { continue }
            if ($null -eq $item.Value) { Add-Marker "$name.kind" 'null'; continue }
            $number = 0
            foreach ($entry in @($item.Value | Select-Object -First 64)) { Add-Marker "$name.kind" (Get-RecipientClass $entry); $number++ }
            if ($number -eq 0) { Add-Marker "$name.kind" 'empty' }
        }
        foreach ($name in @('RestrictAccess', 'EndpointDlpRestrictions', 'AlertProperties')) {
            $item = & $property $name
            if ($null -eq $item -or $null -eq $item.Value) { continue }
            foreach ($entry in @($item.Value | Select-Object -First 64)) {
                if ($entry -is [Collections.IDictionary]) {
                    foreach ($key in @($entry.Keys | Select-Object -First 16)) {
                        Add-Marker "$name.key" ([string]$key)
                        if ([string]$key -in @('setting', 'Setting', 'value', 'Value')) { Add-Marker "$name.$(([string]$key).ToLowerInvariant())" ([string]$entry[$key]) }
                    }
                } else { Add-Marker "$name.key" 'non_dictionary' }
            }
        }
        $rule = & $property 'AdvancedRule'
        if ($null -ne $rule) {
            if ($null -eq $rule.Value) { Add-Marker 'AdvancedRule.parse' 'null' }
            elseif ($rule.Value -isnot [string]) { Add-Marker 'AdvancedRule.parse' 'non_string' }
            elseif ($rule.Value.Length -gt 65536) { Add-Marker 'AdvancedRule.parse' 'over_65536' }
            else {
                Add-Marker 'AdvancedRule.size' $(if ($rule.Value.Length -le 16384) { 'up_to_16k' } else { 'up_to_64k' })
                try { Add-JsonMarkers 'AdvancedRule' (ConvertFrom-Json -InputObject $rule.Value -ErrorAction Stop) 0; Add-Marker 'AdvancedRule.parse' 'json' }
                catch { Add-Marker 'AdvancedRule.parse' 'not_json' }
            }
        }
    }
}
$shapeFields = @('Settings', 'LabelActions', 'AdvancedRule', 'RestrictAccess',
    'ContentContainsSensitiveInformation', 'ExchangeLocation', 'EndpointDlpLocation')
$shapeKeys = @('Version', 'Condition', 'Operator', 'SubConditions', 'ConditionName', 'Value',
    'Type', 'Settings', 'Key', 'Name', 'Enabled', 'Scope', 'LabelId', 'groups', 'labels',
    'sensitivetypes', 'confidencelevel', 'mincount', 'maxcount', 'setting', 'value',
    'mandatory', 'requiredowngradejustification', 'defaultlabelid')
function Add-PurviewShapeKeys($node, $summary, [int]$depth) {
    if ($depth -ge 6) { $summary.truncated++; return }
    if ($node -is [string] -or $null -eq $node -or $node -is [ValueType]) { return }
    if ($node -is [Collections.IDictionary]) {
        $entries = @($node.Keys | ForEach-Object { [pscustomobject]@{ Name = [string]$_; Value = $node[$_] } })
    } elseif ($node -is [Collections.IEnumerable]) {
        $entries = @()
        $number = 0
        foreach ($element in $node) {
            if ($number -ge 16) { $summary.truncated++; break }
            Add-PurviewShapeKeys $element $summary ($depth + 1)
            $number++
        }
        return
    } else {
        $entries = @($node.PSObject.Properties | ForEach-Object {
            [pscustomobject]@{ Name = [string]$_.Name; Value = $_.Value }
        })
    }
    $number = 0
    foreach ($entry in $entries) {
        if ($number -ge 32) { $summary.truncated++; break }
        if ($shapeKeys -ccontains $entry.Name) {
            if (-not $summary.keys.Contains($entry.Name)) { $summary.keys[$entry.Name] = 0 }
            $summary.keys[$entry.Name]++
        } else { $summary.unknownKeys++ }
        Add-PurviewShapeKeys $entry.Value $summary ($depth + 1)
        $number++
    }
}
function Add-PurviewShape($value, $summary) {
    if ($null -eq $value) { return }
    if ($value -is [string]) {
        # Same 64 KiB bound as the collection projection; [key, value] settings text is a key-value pair, not JSON.
        if ($value.Length -gt 65536) { $format = 'over_limit' }
        elseif ($value.Length -eq 0) { $format = 'empty' }
        elseif ($value.Trim() -match '(?s)^\[\s*[A-Za-z][A-Za-z0-9._-]{0,79}\s*,.*\]$' -and $value.Trim() -notmatch '^\[\s*[\[{"]') { $format = 'key_value_pair' }
        elseif ($value.TrimStart().StartsWith('{') -or $value.TrimStart().StartsWith('[')) {
            try {
                $parsed = ConvertFrom-Json -InputObject $value -ErrorAction Stop
                $format = if ($parsed -is [array]) { 'json_array' } else { 'json_object' }
                Add-PurviewShapeKeys $parsed $summary 0
            } catch { $format = 'malformed_json' }
        } else { $format = 'plain_string' }
    } elseif ($value -is [Collections.IDictionary]) {
        $format = 'dictionary'
        Add-PurviewShapeKeys $value $summary 0
    } elseif ($value -is [ValueType]) { $format = 'scalar' }
    else {
        $format = 'object'
        Add-PurviewShapeKeys $value $summary 0
    }
    if (-not $summary.formats.Contains($format)) { $summary.formats[$format] = 0 }
    $summary.formats[$format]++
}
function Add-SettingsFormat($entry, $summary) {
    $summary.inspected++
    $format = 'unrecognized'
    if ($entry -isnot [string]) { $format = 'non_string' }
    elseif ($entry.Length -gt 2048) { $format = 'over_limit' }
    elseif ($entry.Length -eq 0) { $format = 'empty' }
    else {
        $trimmed = $entry.Trim()
        if ($trimmed.Length -eq 0) { $format = 'empty' }
        elseif ($trimmed -match '^\[\s*([A-Za-z][A-Za-z0-9._-]{0,79})\s*,\s*(.*?)\s*\]$') {
            $format = 'bracket_pair'
            $key = $Matches[1].ToLowerInvariant()
            $value = $Matches[2].Trim()
            $known = @('mandatory', 'requiredowngradejustification', 'defaultlabelid',
                'outlookdefaultlabel', 'teamworkmandatory', 'teamworkdefaultlabelid',
                'powerbidefaultlabelid', 'powerbimandatory')
            if ($known -ccontains $key) { $summary.knownKeys[$key]++ }
            else { $summary.unknownKeys++ }
            $kind = if ($value.Length -eq 0) { 'empty' }
                elseif ($value -match '^(?i:true|false)$') { 'boolean_text' }
                elseif ($value -match '^[0-9a-fA-F]{8}-(?:[0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') { 'guid_text' }
                elseif ($value -match '^-?\d+$') { 'integer_text' }
                else { 'other_text' }
            $summary.valueShapes[$kind]++
        } elseif ($trimmed.StartsWith('{') -or $trimmed.StartsWith('[')) {
            try {
                $parsed = ConvertFrom-Json -InputObject $entry -ErrorAction Stop
                $format = if ($parsed -is [array]) { 'json_array' } else { 'json_object' }
            } catch { $format = 'bracketed_or_braced_text' }
        } elseif ($trimmed.StartsWith('<')) { $format = 'xml_like' }
        elseif ($trimmed -match '^[A-Za-z][A-Za-z0-9._-]{0,79}\s*=') { $format = 'equals_pair' }
        else { $format = 'plain_text' }
    }
    $summary.formats[$format]++
}
foreach ($command in $commands) { $result.imports[$command] = $false }
$attempted = $false
try {
    Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1 -ErrorAction Stop
    if (@(Get-ConnectionInformation).Count -ne 0) { throw 'Unexpected existing session.' }
    $result.stage = 'connect'
    $attempted = $true
    $result.cleanup = 'unconfirmed'
    Connect-IPPSSession -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName $commands -ShowBanner:$false -EnableErrorReporting:$false -ErrorAction Stop | Out-Null
    $result.connection = 'accepted'
    $result.stage = 'identity'
    $connections = @(Get-ConnectionInformation)
    if ($connections.Count -ne 1 -or $connections[0].State -ne 'Connected' -or
        $connections[0].TokenStatus -ne 'Active' -or $connections[0].IsEopSession -ne $true -or
        $connections[0].CertificateAuthentication -ne $false -or
        [string]$connections[0].TenantID -ne $pilot.tenant) {
        throw 'Session identity mismatch.'
    }
    $result.sessionIdentity = 'verified'
    $result.stage = 'import'
    foreach ($command in $commands) {
        $result.imports[$command] = [bool](Get-Command -Name $command -ListImported -ErrorAction SilentlyContinue)
    }
    if ($targetedMode -and $commands[0] -eq 'Get-DlpCompliancePolicy' -and $result.imports[$commands[0]]) {
        $result.stage = 'metadata'
        $info = Get-Command -Name 'Get-DlpCompliancePolicy' -ListImported -ErrorAction Stop
        $parameter = $info.Parameters['IncludeExtendedProperties']
        $sets = @()
        if ($null -ne $parameter) {
            foreach ($setName in @($parameter.ParameterSets.Keys)) {
                if ($sets.Count -ge 16) { break }
                if ([string]$setName -match '^[A-Za-z0-9_.-]{1,80}$') { $sets += [string]$setName }
            }
        }
        $proxy = 'unverified'
        if ([string]$info.CommandType -eq 'Cmdlet') { $proxy = 'no' }
        elseif ([string]$info.CommandType -eq 'Function' -and [string]$info.ModuleName -match '^tmp_') {
            $proxy = 'yes'
        }
        $result.targeted = [ordered]@{ kind = 'parameter_metadata'; parameterAvailable = $null -ne $parameter;
            parameterType = if ($null -eq $parameter) { 'missing' } else { [string]$parameter.ParameterType.FullName };
            parameterSets = $sets; commandType = [string]$info.CommandType; proxyFunction = $proxy }
        $result.execution = 'metadata_captured'
    }
    if ($readMode -and -not $result.imports[$commands[0]]) { $result.execution = 'unavailable' }
    if ($readMode -and $result.imports[$commands[0]] -and
            -not ($targetedMode -and $commands[0] -eq 'Get-DlpCompliancePolicy')) {
        $result.stage = 'read'
        $readCommand = [string]$commands[0]
        $projected = [Collections.Generic.List[object]]::new()
        if ($targetedMode) {
            $result.targeted = [ordered]@{ kind = 'settings_format'; propertyPresent = 0; propertyNull = 0;
                propertyMissing = 0; inspected = 0; truncated = 0; formats = [ordered]@{
                    bracket_pair = 0; json_object = 0; json_array = 0; bracketed_or_braced_text = 0;
                    xml_like = 0; equals_pair = 0; plain_text = 0; empty = 0;
                    over_limit = 0; non_string = 0; unrecognized = 0 };
                knownKeys = [ordered]@{ mandatory = 0; requiredowngradejustification = 0;
                    defaultlabelid = 0; outlookdefaultlabel = 0; teamworkmandatory = 0;
                    teamworkdefaultlabelid = 0; powerbidefaultlabelid = 0; powerbimandatory = 0 };
                unknownKeys = 0; valueShapes = [ordered]@{ empty = 0; boolean_text = 0;
                    guid_text = 0; integer_text = 0; other_text = 0 } }
        }
        if ($detailShapeMode) {
            $info = Get-Command -Name $readCommand -ListImported -ErrorAction SilentlyContinue
            if ($null -ne $info) { foreach ($parameter in @($info.Parameters.Keys | Select-Object -First 63)) { Add-Marker 'Command.parameter' $parameter } }
        }
        foreach ($name in $fields[$commands[0]]) {
            $result.fields[$name] = [ordered]@{ present = 0; null = 0; missing = 0; types = @();
                minElements = $null; maxElements = $null; elementTypes = @(); members = [ordered]@{} }
            if ($detailShapeMode -and $shapeFields -ccontains $name) {
                $result.detailShapes[$name] = [ordered]@{ formats = [ordered]@{};
                    keys = [ordered]@{}; unknownKeys = 0; truncated = 0; inspected = 0 }
            }
        }
        try {
            $readArguments = @{ ErrorAction = 'Stop' }
            # Documented read-only switch that expands label actions into properties (verified by the approved
            # detail-shape read: EncryptionEnabled and the content-marking flags are returned only with it).
            if (($detailShapeMode -or $collectMode) -and $readCommand -eq 'Get-Label') {
                $readArguments['IncludeDetailedLabelActions'] = $true
            }
            & $readCommand @readArguments | ForEach-Object {
                if ($result.count -ge 2000) { $result.limitExceeded = $true; throw 'Purview record limit.' }
                $result.count++
                if ($detailShapeMode) { Add-RecordMarkers $readCommand $_ }
                if ($targetedMode) {
                    $settings = $_.PSObject.Properties['Settings']
                    if ($null -eq $settings) { $result.targeted.propertyMissing++ }
                    elseif ($null -eq $settings.Value) { $result.targeted.propertyNull++ }
                    else {
                        $result.targeted.propertyPresent++
                        if ($settings.Value -is [Collections.IEnumerable] -and $settings.Value -isnot [string]) {
                            $number = 0
                            foreach ($entry in $settings.Value) {
                                if ($number -ge 32) { $result.targeted.truncated++; break }
                                Add-SettingsFormat $entry $result.targeted
                                $number++
                            }
                        } else { Add-SettingsFormat $settings.Value $result.targeted }
                    }
                    return
                }
                foreach ($name in $fields[$commands[0]]) {
                    $property = $_.PSObject.Properties[$name]
                    if ($null -eq $property) { $result.fields[$name].missing++; continue }
                    if ($null -eq $property.Value) { $result.fields[$name].null++; continue }
                    $result.fields[$name].present++
                    $kind = [string]$property.Value.GetType().FullName
                    if ($result.fields[$name].types -cnotcontains $kind) {
                        $result.fields[$name].types += $kind
                    }
                    if ($detailShapeMode -and $result.detailShapes.Contains($name)) {
                        $summary = $result.detailShapes[$name]
                        if ($property.Value -is [Collections.IEnumerable] -and $property.Value -isnot [string]) {
                            $elementCount = 0
                            foreach ($entry in $property.Value) {
                                if ($elementCount -ge 32) { $summary.truncated++; break }
                                Add-PurviewShape $entry $summary
                                $summary.inspected++
                                $elementCount++
                            }
                        } else {
                            Add-PurviewShape $property.Value $summary
                            $summary.inspected++
                        }
                    }
                    # Element counts cover every returned record; element types and members are sampled from the
                    # first three records only.
                    if (-not $collectMode -and $property.Value -is [Collections.IEnumerable] -and $property.Value -isnot [string]) {
                        $elements = 0
                        foreach ($entry in $property.Value) { $elements++; if ($elements -ge 2000) { break } }
                        $minimum = $result.fields[$name].minElements
                        $maximum = $result.fields[$name].maxElements
                        if ($null -eq $minimum -or $elements -lt $minimum) { $result.fields[$name].minElements = $elements }
                        if ($null -eq $maximum -or $elements -gt $maximum) { $result.fields[$name].maxElements = $elements }
                    }
                    if (-not $collectMode -and $result.count -le 3) {
                        $samples = ,$property.Value
                        if ($property.Value -is [Collections.IEnumerable] -and $property.Value -isnot [string]) {
                            $elements = 0
                            foreach ($entry in $property.Value) {
                                $elements++
                                if ($elements -le 3 -and $null -ne $entry) {
                                    $entryType = [string]$entry.GetType().FullName
                                    if ($result.fields[$name].elementTypes -cnotcontains $entryType) {
                                        $result.fields[$name].elementTypes += $entryType
                                    }
                                }
                                if ($elements -ge 3) { break }
                            }
                            $samples = @($property.Value | Select-Object -First 3)
                        }
                        foreach ($sample in $samples) {
                            if ($null -eq $sample -or $sample -is [string] -or $sample -is [ValueType]) { continue }
                            foreach ($member in $sample.PSObject.Properties) {
                                if ($nestedNames -cnotcontains $member.Name) { continue }
                                $memberType = if ($null -eq $member.Value) { 'null' }
                                    else { [string]$member.Value.GetType().FullName }
                                if (-not $result.fields[$name].members.Contains($member.Name)) {
                                    $result.fields[$name].members[$member.Name] = @()
                                }
                                if ($result.fields[$name].members[$member.Name] -cnotcontains $memberType) {
                                    $result.fields[$name].members[$member.Name] += $memberType
                                }
                            }
                        }
                    }
                }
                if ($collectMode) {
                    $record = [ordered]@{}
                    $validName = $false
                    foreach ($name in $fields[$readCommand]) {
                        $property = $_.PSObject.Properties[$name]
                        if ($null -eq $property) { continue }
                        $value = $property.Value
                        # Exclusions exist only when a policy covers all Power BI workspaces. Otherwise nothing is sent, also
                        # because a backend from before 2026-12-26 refuses this property.
                        if ($name -ceq 'PowerBIDlpLocationException' -and @($record['PowerBIDlpLocation']) -notcontains 'All' -and
                            ($null -eq $value -or @($value).Count -eq 0)) { continue }
                        $scopeOf = $scopedFields[$name]
                        $isAdaptive = $name -cmatch '^[A-Za-z]+AdaptiveScopes(Exception)?$'
                        if ($null -ne $scopeOf -or $isAdaptive) {
                            $hasValue = $null -ne $value -and @($value).Count -gt 0
                            $adaptive = $_.PSObject.Properties[$(if ($isAdaptive) { $name -creplace 'Exception$', '' } else { $scopeOf -creplace 'Location$', 'AdaptiveScopes' })]
                            $usesAdaptive = $null -ne $adaptive -and $null -ne $adaptive.Value -and @($adaptive.Value).Count -gt 0
                            if (-not $hasValue -and -not $usesAdaptive -and
                                ($isAdaptive -or @($record[$scopeOf] | Where-Object { $null -ne $_ }).Count -eq 0)) { continue }
                            if ($null -eq $value) { $record[$name] = $null; continue }
                            $converted = ConvertTo-PurviewMembers $value
                            $record[$name] = if ([object]::ReferenceEquals($converted, $invalidValue)) { @{ invalidType = $true } } else { ,$converted }
                            continue
                        }
                        if ($null -eq $value) { $record[$name] = $null; continue }
                        if ($name -eq 'Name' -and (Test-PurviewText $value 256 $true)) {
                            $validName = $true; $record[$name] = $value; continue
                        }
                        if ($name -eq 'Priority' -and (Test-Int $value)) { $record[$name] = $value; continue }
                        if ($name -in @('Guid', 'Policy', 'ParentId', 'ImmutableId') -and $value -is [guid]) {
                            $record[$name] = $value.ToString('D'); continue
                        }
                        if ($name -in @('ExchangeLocation', 'ExchangeLocationException',
                                'SharePointLocation', 'OneDriveLocation', 'TeamsLocation',
                                'EndpointDlpLocation', 'SharePointLocationException',
                                'OneDriveLocationException', 'TeamsLocationException',
                                'EndpointDlpLocationException') -and
                                $value -is [Collections.IEnumerable] -and $value -isnot [string]) {
                            $items = @()
                            $validList = $true
                            foreach ($item in $value) {
                                if ($items.Count -ge 2000 -or $null -eq $item) { $validList = $false; break }
                                $itemName = $item.PSObject.Properties['Name']
                                $itemType = $item.PSObject.Properties['Type']
                                if ($null -eq $itemName -or $null -eq $itemType -or
                                        -not (Test-PurviewText $itemName.Value 2048 $false) -or
                                        -not (Test-Int $itemType.Value)) { $validList = $false; break }
                                $items += @{ Name = [string]$itemName.Value; Type = [int]$itemType.Value }
                            }
                            if ($validList) { $record[$name] = $items }
                            else { $record[$name] = @{ invalidType = $true } }
                            continue
                        }
                        if ($entryFields -ccontains $name) {
                            # Verified shape: hashtable entries. Entries without a setting key are kept as returned.
                            $converted = ConvertTo-PurviewEntries $value
                            $record[$name] = if ([object]::ReferenceEquals($converted, $invalidValue)) { @{ invalidType = $true } } else { ,$converted }
                            continue
                        }
                        if ($nameListFields -ccontains $name) {
                            $converted = ConvertTo-PurviewNames $value
                            $record[$name] = if ([object]::ReferenceEquals($converted, $invalidValue)) { @{ invalidType = $true } } else { ,$converted }
                            continue
                        }
                        if ($name -eq 'Conditions' -and $value -is [Collections.IEnumerable] -and $value -isnot [string]) {
                            # Get-Label auto-labeling conditions: bounded JSON text entries, kept unparsed for the backend.
                            $items = @()
                            $validList = $true
                            foreach ($item in $value) {
                                if ($items.Count -ge 16 -or $item -isnot [string] -or $item.Length -gt 65536 -or
                                        $item -match '[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]' -or
                                        $item -match '\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+') {
                                    $validList = $false; break
                                }
                                $items += $item
                            }
                            $record[$name] = if ($validList) { ,$items } else { @{ invalidType = $true } }
                            continue
                        }
                        if ($name -in @('Labels', 'Settings', 'LabelActions', 'NotifyUser',
                                'GenerateIncidentReport', 'GenerateAlert') -and
                                $value -is [Collections.IEnumerable] -and $value -isnot [string]) {
                            $items = @()
                            $validList = $true
                            foreach ($item in $value) {
                                $itemValid = if ($name -eq 'Settings') { Test-PurviewMultilineText ([string]$item) 2048 }
                                    else { Test-PurviewText ([string]$item) 2048 $false }
                                if ($items.Count -ge 2000 -or ($item -isnot [string] -and $item -isnot [guid]) -or -not $itemValid) {
                                    $validList = $false; break
                                }
                                $items += [string]$item
                            }
                            if ($validList) { $record[$name] = $items }
                            else { $record[$name] = @{ invalidType = $true } }
                            continue
                        }
                        if ($name -in @('DisplayName', 'ContentType', 'Mode') -and (Test-PurviewText $value 2048 $false)) {
                            $record[$name] = $value; continue
                        }
                        if ($name -in @('Tooltip', 'Comment', 'NotifyPolicyTipCustomText') -and
                                (Test-PurviewMultilineText $value 2048)) {
                            $record[$name] = $value; continue
                        }
                        if ($name -in @('CreatedBy', 'LastModifiedBy', 'ParentId', 'DistributionStatus') -and
                                (Test-PurviewText $value 2048 $false)) {
                            $record[$name] = $value; continue
                        }
                        if ($name -in @('AdvancedRule', 'Locations') -and $value -is [string]) {
                            if ($value.Length -gt 65536) { $record[$name] = @{ overLimit = $true }; continue }
                            if ($value -notmatch '[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]' -and
                                    $value -notmatch '\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+') {
                                $record[$name] = $value; continue
                            }
                        }
                        if ($name -in @('WhenCreated', 'WhenChanged') -and $value -is [datetime]) {
                            $record[$name] = $value.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
                            continue
                        }
                        if ($name -in @('Enabled', 'BlockAccess', 'EncryptionEnabled',
                                'ApplyContentMarkingHeaderEnabled', 'ApplyContentMarkingFooterEnabled',
                                'ApplyWaterMarkingEnabled', 'IsParent', 'IsSimulationPolicy', 'Disabled',
                                'RestrictWebGrounding', 'EnforcePortalAccess') -and $value -is [bool]) {
                            $record[$name] = $value; continue
                        }
                        if ($name -eq 'ImmutableId' -and (Test-PurviewText $value 256 $true)) { $record[$name] = $value; continue }
                        if ($valueFields -ccontains $name) {
                            $converted = ConvertTo-PurviewValue $value
                            if (-not [object]::ReferenceEquals($converted, $invalidValue)) {
                                $record[$name] = if ($converted -is [array]) { ,$converted } else { $converted }
                                continue
                            }
                        }
                        $record[$name] = @{ invalidType = $true }
                    }
                    if ($validName) { $projected.Add($record) } else { $result.invalidRecords++ }
                }
            }
            $result.execution = if ($result.count -eq 0) { 'empty' } else { 'captured' }
        } catch {
            $httpStatus = 0
            if ($null -ne $_.Exception.Response) { $httpStatus = [int]$_.Exception.Response.StatusCode }
            elseif ($null -ne $_.Exception.InnerException -and $null -ne $_.Exception.InnerException.Response) {
                $httpStatus = [int]$_.Exception.InnerException.Response.StatusCode
            }
            # On the hosted site (PowerShell 7) a rejected or expired token (401) is a failure, not a missing permission.
            $deniedStatus = if ($PSVersionTable.PSVersion.Major -ge 7) { @(403) } else { @(401, 403) }
            $result.execution = if ($result.limitExceeded -or $result.count -gt 0) { 'partial' }
                elseif ($_.CategoryInfo.Category -eq 'PermissionDenied' -or
                        $httpStatus -in $deniedStatus) { 'permission_denied' }
                else { 'retrieval_failed' }
            $result.failure = [ordered]@{ category = [string]$_.CategoryInfo.Category;
                exceptionType = [string]$_.Exception.GetType().Name; webStatus = 'none'; httpStatus = $httpStatus }
        }
        if ($collectMode) {
            $result.records = $projected.ToArray()
            if ($result.invalidRecords -gt 0 -and $result.execution -eq 'captured') { $result.execution = 'partial' }
        }
    }
    $result.stage = 'complete'
} catch {
    $category = [string]$_.CategoryInfo.Category
    $kind = [string]$_.Exception.GetType().Name
    $webStatus = 'none'
    if ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException -is [Net.WebException]) {
        $webStatus = [string]$_.Exception.InnerException.Status
    } elseif ($_.Exception -is [Net.WebException]) { $webStatus = [string]$_.Exception.Status }
    $result.failure = Get-SafeFailure $_
} finally {
    $pilot = $null
    if ($attempted) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch {}
        # The end state is verified: no connection remains. Disconnect can report an error when a refused connection left no session.
        try { if (@(Get-ConnectionInformation).Count -eq 0) { $result.cleanup = 'confirmed' } } catch {}
    }
}
Write-Output ($result | ConvertTo-Json -Depth 12 -Compress)
`;

// One explicitly initiated, read-only Alert Policies diagnostic. It uses the Purview connection pattern (the delegated
// Exchange Online token, Connect-IPPSSession -AccessToken, one verified EOP session, confirmed cleanup) but imports only
// Get-ProtectionAlert. It returns property names, .NET type names and counts, plus counts of short enum-like values for a
// fixed list of classification properties. Policy names, descriptions, recipients and other values never leave it.
// Normal Generate runs the same worker with collect set: it then returns only the allowlisted properties of active
// MailFlow policies (Category -ceq 'MailFlow', Disabled -eq $false) plus counts of the policies it excluded.
export const ALERT_POLICY_DIAGNOSTIC_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$pilot = [Console]::In.ReadToEnd() | ConvertFrom-Json
$command = 'Get-ProtectionAlert'
# Sanitized failure facts only: fixed .NET type names, the numeric HTTP status and AADSTS codes, never message text.
function Get-SafeFailure($err) {
    $failure = [ordered]@{ category = [string]$err.CategoryInfo.Category; exceptionType = [string]$err.Exception.GetType().Name;
        innerType = 'none'; webStatus = 'none'; httpStatus = 0; aadstsCodes = @(); origin = @(); pathScope = 'none'; messageClass = 'none' }
    $cause = $err.Exception
    for ($depth = 0; $depth -lt 4 -and $null -ne $cause; $depth++) {
        if ($depth -gt 0 -and $failure.innerType -eq 'none') { $failure.innerType = [string]$cause.GetType().Name }
        if ($cause -is [System.Net.WebException]) {
            $failure.webStatus = [string]$cause.Status
            if ($cause.Response -is [System.Net.HttpWebResponse]) { $failure.httpStatus = [int]$cause.Response.StatusCode }
        } elseif ($failure.httpStatus -eq 0 -and $null -ne $cause.StatusCode) {
            try { $failure.httpStatus = [int]$cause.StatusCode } catch {}
        }
        foreach ($match in [regex]::Matches([string]$cause.Message, 'AADSTS[0-9]{1,7}')) {
            if ($failure.aadstsCodes -cnotcontains $match.Value -and $failure.aadstsCodes.Count -lt 4) { $failure.aadstsCodes += $match.Value }
        }
        # Origin of the exception: the first .NET method names only (no arguments, paths or message text).
        if ($failure.origin.Count -eq 0) {
            foreach ($frame in [regex]::Matches([string]$cause.StackTrace, '(?m)^\s*at ([A-Za-z_][A-Za-z0-9_.<>+]{0,119})\(')) {
                if ($failure.origin.Count -lt 4) { $failure.origin += $frame.Groups[1].Value }
            }
        }
        # A local file-system refusal is told apart from a service refusal by the kind of location only, never the path.
        # The module's own script throws this exact text when the service returned no usable command definitions. Only the
        # fixed class is recorded, never message text.
        if ($failure.messageClass -eq 'none' -and [string]$cause.Message -ceq 'Module could not be correctly formed. Please run Connect-ExchangeOnline again.') { $failure.messageClass = 'module_not_formed' }
        if ($failure.pathScope -eq 'none' -and ($cause -is [System.UnauthorizedAccessException] -or $cause -is [System.IO.IOException])) {
            $failure.pathScope = 'unnamed'
            $named = [regex]::Match([string]$cause.Message, "path '([^']{1,260})'")
            if ($named.Success) {
                $failure.pathScope = 'other'
                foreach ($entry in @(@('temp', $env:TEMP), @('localappdata', $env:LOCALAPPDATA), @('appdata', $env:APPDATA), @('programdata', $env:ProgramData), @('windows', $env:SystemRoot), @('profile', $env:USERPROFILE))) {
                    if (-not $entry[1]) { continue }
                    # .NET names the full path, but a variable may hold a short (8.3) form such as RUNNER~1: compare both forms.
                    $full = [string]$entry[1]
                    try { $full = [IO.Path]::GetFullPath($full) } catch {}
                    if ($named.Groups[1].Value.StartsWith([string]$entry[1], [StringComparison]::OrdinalIgnoreCase) -or $named.Groups[1].Value.StartsWith($full, [StringComparison]::OrdinalIgnoreCase)) { $failure.pathScope = $entry[0]; break }
                }
            }
        }
        $cause = $cause.InnerException
    }
    return $failure
}
$collect = $pilot.collect -eq $true
$alertFields = @('Guid', 'Name', 'Category', 'Severity', 'Disabled', 'IsSystemRule', 'ThreatType', 'Comment', 'Filter',
    'Operation', 'AggregationType', 'Threshold', 'TimeWindow', 'NotificationEnabled', 'NotifyUser', 'WhenChangedUTC')
$records = [Collections.Generic.List[object]]::new()
$limit = 2000
$maxProperties = 120
$classification = @('Category', 'Severity', 'Disabled', 'IsSystemRule', 'ThreatType', 'AggregationType',
    'NotificationEnabled', 'Mode', 'Type', 'PolicyType')
$result = [ordered]@{ connection = 'not_attempted'; sessionIdentity = 'unverified'; imported = $false;
    cleanup = 'not_required'; stage = 'runtime'; execution = 'not_attempted'; count = 0; limitExceeded = $false;
    properties = [ordered]@{}; propertiesTruncated = $false; invalidPropertyNames = 0; values = [ordered]@{};
    categoryByDisabled = [ordered]@{}; failure = $null; capturedAt = [datetime]::UtcNow.ToString('o');
    records = @(); excluded = [ordered]@{ otherCategory = 0; disabled = 0; unclassified = 0 } }
# PowerShell 7 reads every JSON number as [long]. Windows PowerShell 5.1 reads the same number as [int] when it fits.
function Test-Int($value) {
    return $value -is [int] -or ($PSVersionTable.PSVersion.Major -gt 5 -and $value -is [long] -and
        $value -ge [int]::MinValue -and $value -le [int]::MaxValue)
}
function Convert-AlertPolicy($policy) {
    $record = [ordered]@{}
    foreach ($name in $alertFields) {
        $property = $policy.PSObject.Properties[$name]
        if ($null -eq $property) { continue }
        $value = $property.Value
        if ($null -eq $value -or $value -is [string] -or $value -is [bool] -or (Test-Int $value)) {
            $record[$name] = $value
        } elseif ($name -eq 'WhenChangedUTC' -and $value -is [datetime]) {
            # Exchange defines WhenChangedUTC as UTC even when its DateTime lacks a Kind.
            if ($value.Kind -eq [DateTimeKind]::Unspecified) { $value = [datetime]::SpecifyKind($value, [DateTimeKind]::Utc) }
            $record[$name] = $value.ToUniversalTime().ToString('o', [Globalization.CultureInfo]::InvariantCulture)
        } elseif ($value -is [guid] -or $value -is [enum]) {
            $record[$name] = $value.ToString()
        } elseif ($name -in @('Operation', 'NotifyUser') -and $value -is [Collections.IEnumerable]) {
            $record[$name] = @(foreach ($item in $value) {
                if ($item -is [string]) { $item }
                elseif ($null -ne $item -and ($item -is [enum] -or
                    $item.GetType().FullName -eq 'Microsoft.Exchange.Data.SmtpAddress')) { $item.ToString() }
                else { @{ invalidType = $true } }
            })
        } else {
            $record[$name] = @{ invalidType = $true }
        }
    }
    return $record
}
function Get-SafeToken($value) {
    if ($null -eq $value) { return 'null' }
    if ($value -is [bool]) { return $value.ToString().ToLowerInvariant() }
    if ($value -is [Collections.IEnumerable] -and $value -isnot [string]) { return 'collection' }
    $text = [string]$value
    if ($text -cmatch '^[A-Za-z][A-Za-z0-9]{0,39}$') { return $text }
    return 'other'
}
function Add-Count($map, [string]$key, [int]$maximum) {
    if ($map.Contains($key)) { $map[$key]++; return $true }
    if ($map.Count -lt $maximum) { $map[$key] = 1; return $true }
    return $false
}
$attempted = $false
try {
    if ([string]$pilot.command -cne $command) { throw 'Unapproved alert policy command.' }
    Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1 -ErrorAction Stop
    if (@(Get-ConnectionInformation).Count -ne 0) { throw 'Unexpected existing session.' }
    $result.stage = 'connect'
    $attempted = $true
    $result.cleanup = 'unconfirmed'
    Connect-IPPSSession -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName @($command) -ShowBanner:$false -EnableErrorReporting:$false -ErrorAction Stop | Out-Null
    $result.connection = 'accepted'
    $result.stage = 'identity'
    $connections = @(Get-ConnectionInformation)
    if ($connections.Count -ne 1 -or $connections[0].State -ne 'Connected' -or
        $connections[0].TokenStatus -ne 'Active' -or $connections[0].IsEopSession -ne $true -or
        $connections[0].CertificateAuthentication -ne $false -or
        [string]$connections[0].TenantID -ne $pilot.tenant) {
        throw 'Session identity mismatch.'
    }
    $result.sessionIdentity = 'verified'
    $result.stage = 'import'
    $result.imported = [bool](Get-Command -Name $command -ListImported -ErrorAction SilentlyContinue)
    if (-not $result.imported) { $result.execution = 'unavailable' }
    else {
        $result.stage = 'read'
        try {
            & $command -ErrorAction Stop | ForEach-Object {
                if ($result.count -ge $limit) { $result.limitExceeded = $true; throw 'Alert policy record limit.' }
                $result.count++
                if ($collect) {
                    $category = $_.PSObject.Properties['Category']
                    $disabled = $_.PSObject.Properties['Disabled']
                    if ($null -eq $category -or $category.Value -isnot [string]) { $result.excluded.unclassified++ }
                    elseif ($category.Value -cne 'MailFlow') { $result.excluded.otherCategory++ }
                    elseif ($null -eq $disabled -or $disabled.Value -isnot [bool]) { $result.excluded.unclassified++ }
                    elseif ($disabled.Value) { $result.excluded.disabled++ }
                    else { $records.Add((Convert-AlertPolicy $_)) }
                    return
                }
                foreach ($property in $_.PSObject.Properties) {
                    $name = [string]$property.Name
                    if ($name -cnotmatch '^[A-Za-z][A-Za-z0-9_]{0,63}$') { $result.invalidPropertyNames++; continue }
                    if (-not $result.properties.Contains($name)) {
                        if ($result.properties.Count -ge $maxProperties) { $result.propertiesTruncated = $true; continue }
                        $result.properties[$name] = [ordered]@{ present = 0; null = 0; missing = 0; types = @() }
                    }
                    $entry = $result.properties[$name]
                    if ($null -eq $property.Value) { $entry.null++ }
                    else {
                        $entry.present++
                        $kind = [string]$property.Value.GetType().FullName
                        if ($entry.types -cnotcontains $kind -and $entry.types.Count -lt 4) { $entry.types += $kind }
                    }
                }
                foreach ($name in $classification) {
                    $property = $_.PSObject.Properties[$name]
                    if ($null -eq $property) { continue }
                    if (-not $result.values.Contains($name)) { $result.values[$name] = [ordered]@{ counts = [ordered]@{}; overflow = 0 } }
                    if (-not (Add-Count $result.values[$name].counts (Get-SafeToken $property.Value) 20)) { $result.values[$name].overflow++ }
                }
                $category = $_.PSObject.Properties['Category']
                $disabled = $_.PSObject.Properties['Disabled']
                $categoryToken = if ($null -eq $category) { 'missing' } else { Get-SafeToken $category.Value }
                $disabledToken = if ($null -eq $disabled) { 'missing' } else { Get-SafeToken $disabled.Value }
                $null = Add-Count $result.categoryByDisabled "$categoryToken|$disabledToken" 40
            }
            $result.execution = if ($result.count -eq 0) { 'empty' } else { 'captured' }
            if ($collect) { $result.records = $records.ToArray() }
        } catch {
            if ($collect) { $result.records = $records.ToArray() }
            $httpStatus = $null
            if ($null -ne $_.Exception.InnerException -and $null -ne $_.Exception.InnerException.Response) {
                try { $httpStatus = [int]$_.Exception.InnerException.Response.StatusCode } catch {}
            } elseif ($PSVersionTable.PSVersion.Major -ge 7 -and $null -ne $_.Exception.Response) {
                # PowerShell 7 puts the response on the web error itself.
                try { $httpStatus = [int]$_.Exception.Response.StatusCode } catch {}
            }
            # On the hosted site (PowerShell 7) a rejected or expired token (401) is a failure, not a missing permission.
            $deniedStatus = if ($PSVersionTable.PSVersion.Major -ge 7) { @(403) } else { @(401, 403) }
            $result.execution = if ($result.limitExceeded -or $result.count -gt 0) { 'partial' }
                elseif ($_.CategoryInfo.Category -eq 'PermissionDenied' -or $httpStatus -in $deniedStatus) { 'permission_denied' }
                else { 'retrieval_failed' }
            $result.failure = [ordered]@{ category = [string]$_.CategoryInfo.Category;
                exceptionType = [string]$_.Exception.GetType().Name; webStatus = 'none'; httpStatus = [int]$httpStatus }
        }
        foreach ($name in @($result.properties.Keys)) {
            $entry = $result.properties[$name]
            $entry.missing = $result.count - $entry.present - $entry.null
        }
    }
    $result.stage = 'complete'
} catch {
    $webStatus = 'none'
    if ($null -ne $_.Exception.InnerException -and $_.Exception.InnerException -is [Net.WebException]) {
        $webStatus = [string]$_.Exception.InnerException.Status
    } elseif ($_.Exception -is [Net.WebException]) { $webStatus = [string]$_.Exception.Status }
    $result.failure = Get-SafeFailure $_
} finally {
    $pilot = $null
    if ($attempted) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch {}
        # The end state is verified: no connection remains. Disconnect can report an error when a refused connection left no session.
        try { if (@(Get-ConnectionInformation).Count -eq 0) { $result.cleanup = 'confirmed' } } catch {}
    }
}
Write-Output ($result | ConvertTo-Json -Depth 6 -Compress)
`;

function tokenObject(segment: string): Record<string, unknown> {
  const bytes = Buffer.from(segment, "base64url");
  if (bytes.toString("base64url") !== segment) throw new Error("Invalid token encoding.");
  const text = new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  const parsed: unknown = JSON.parse(text);
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) throw new Error("Invalid token object.");
  const names = new Set<string>();
  let depth = 0;
  // JSON.parse alone silently keeps the last occurrence of a duplicate claim.
  for (const { 0: part, index } of text.matchAll(/"(?:\\.|[^"\\])*"|[{}]/g)) {
    if (part === "{") depth++;
    else if (part === "}") depth--;
    else if (depth === 1 && /^\s*:/.test(text.slice(index + part.length))) {
      const name = (JSON.parse(part) as string).toLowerCase();
      if (names.has(name)) throw new Error("Ambiguous token claim.");
      names.add(name);
    }
  }
  return parsed as Record<string, unknown>;
}

function matchesGuid(value: unknown, expected: string) {
  return typeof value === "string" && GUID.test(value) && value.toLowerCase() === expected.toLowerCase();
}

function matchesExchangeClaims(token: string, tenant: string, operatorId: string, clientId: string) {
  // This is a reject-only check for the pilot's JWT format. Exchange must
  // accept the original bearer in the child process before anything is read.
  const parts = token.split(".");
  if (parts.length !== 3 || parts.some(part => !/^[A-Za-z0-9_-]+$/.test(part))) return false;
  try {
    const header = tokenObject(parts[0]);
    const claims = tokenObject(parts[1]);
    return typeof header.alg === "string" && header.alg.length > 0 && header.alg.toLowerCase() !== "none"
      && typeof claims.aud === "string" && EXCHANGE_AUDIENCES.has(claims.aud)
      && typeof claims.scp === "string" && claims.scp.split(/\s+/).includes("Exchange.Manage")
      && (claims.idtyp === undefined || claims.idtyp === "user")
      && typeof claims.exp === "number" && Number.isSafeInteger(claims.exp) && claims.exp > Date.now() / 1000
      && matchesGuid(claims.tid, tenant) && matchesGuid(claims.oid, operatorId)
      && matchesGuid(claims.azp === undefined ? claims.appid : claims.azp, clientId)
      && (claims.appid === undefined || matchesGuid(claims.appid, clientId));
  } catch {
    return false;
  }
}

// Sanitized worker failure classes: fixed stage names and Node error codes only, never stderr, stdout or exception text.
export type WorkerFailure = { stage: "worker_launch" | "worker_execution" | "worker_output"; reason: string };

// Windows limits a whole command line to 32,767 characters, and Node then fails the spawn with ENAMETOOLONG before
// PowerShell starts. A script whose plain encoding is large is therefore sent compressed through a short launcher.
const COMMAND_LINE_PLAIN_LIMIT = 20_000;
export function encodeLaunchScript(script: string, compress = false) {
  const plain = Buffer.from(script, "utf16le").toString("base64");
  if (!compress && plain.length <= COMMAND_LINE_PLAIN_LIMIT) return plain;
  const launcher = `$bytes=[Convert]::FromBase64String('${gzipSync(Buffer.from(script, "utf8")).toString("base64")}');` +
    "$stream=New-Object IO.MemoryStream(,$bytes);" +
    "$gzip=New-Object IO.Compression.GzipStream($stream,[IO.Compression.CompressionMode]::Decompress);" +
    "$reader=New-Object IO.StreamReader($gzip,[Text.Encoding]::UTF8);" +
    "$source=$reader.ReadToEnd();$reader.Dispose();$gzip.Dispose();$stream.Dispose();" +
    "& ([ScriptBlock]::Create($source))";
  return Buffer.from(launcher, "utf16le").toString("base64");
}

export function classifyWorkerFailure(error: unknown, launch = false): WorkerFailure {
  const failure = (error ?? {}) as { code?: unknown; killed?: unknown; signal?: unknown; name?: unknown };
  if (failure.name === "AbortError") return { stage: "worker_execution", reason: "aborted" };
  if (failure.code === "ERR_CHILD_PROCESS_STDIO_MAXBUFFER") return { stage: "worker_output", reason: "output_too_large" };
  if (failure.killed === true || typeof failure.signal === "string") {
    return { stage: "worker_execution", reason: "timeout_or_terminated" };
  }
  if (typeof failure.code === "number") return { stage: "worker_execution", reason: "exit_nonzero" };
  if (typeof failure.code === "string" && /^E[A-Z0-9_]{2,40}$/.test(failure.code)) {
    return { stage: launch ? "worker_launch" : "worker_execution", reason: failure.code };
  }
  return { stage: launch ? "worker_launch" : "worker_execution", reason: "unknown" };
}

// Even compressed, the Purview worker exceeds the 32,767-character Windows command line once encoded (Node then
// fails the spawn with ENAMETOOLONG before PowerShell starts). This short launcher reads the compressed source as
// the first line of private stdin and leaves the job JSON, which carries the delegated token, in $workerJob.
export const STDIN_SCRIPT_LAUNCHER = "[Console]::InputEncoding=[Text.Encoding]::UTF8;" +
  "$workerInput=[Console]::In.ReadToEnd();$split=$workerInput.IndexOf([char]10);" +
  "if($split -lt 1){throw 'Invalid worker input.'};" +
  "$bytes=[Convert]::FromBase64String($workerInput.Substring(0,$split).Trim());" +
  "$workerJob=$workerInput.Substring($split+1);$workerInput=$null;" +
  "$stream=New-Object IO.MemoryStream(,$bytes);" +
  "$gzip=New-Object IO.Compression.GzipStream($stream,[IO.Compression.CompressionMode]::Decompress);" +
  "$reader=New-Object IO.StreamReader($gzip,[Text.Encoding]::UTF8);" +
  "$source=$reader.ReadToEnd();$reader.Dispose();$gzip.Dispose();$stream.Dispose();" +
  "& ([ScriptBlock]::Create($source))";

// The worker's own JSON result is its last line. A module can write console text before it (the Teams module does), which
// must not turn an otherwise verified result into a failure. Only that last line is accepted, and only as a JSON object
// or null; the fixed validation of every worker field still applies to it.
function parseWorkerOutput(stdout: string): unknown {
  const text = stdout.trim();
  const candidates = [text];
  const lines = text.split(/\r?\n/).map(line => line.trim()).filter(Boolean);
  if (lines.length > 1) candidates.push(lines[lines.length - 1]);
  for (const candidate of candidates) {
    try {
      const value: unknown = JSON.parse(candidate);
      if (value === null || (typeof value === "object" && !Array.isArray(value))) return value;
    } catch { /* try the last line */ }
  }
  return undefined;
}

function runPowerShell(token: string, tenant: string, operator: string, categories: ExchangeCategory[], signal: AbortSignal,
  script = mailFlowScript, pilotCommand?: string, digestKey?: string, collect = false, importOnly = false,
  readOnly = false, detailShape = false, targeted = false, report?: (failure: WorkerFailure & { exited?: boolean }) => void,
  timeout = 75_000): Promise<unknown> {
  const start = (shell?: HostedShell) => new Promise<unknown>((resolve, reject) => {
    const powershell = join(process.env.SystemRoot || "C:\\Windows", "System32", "WindowsPowerShell", "v1.0", "powershell.exe");
    const viaStdin = script === purviewImportScript;
    // These fixed workers can exceed Windows' encoded command-line limit.
    // Their delegated token still enters only through private stdin.
    const encodedScript = encodeLaunchScript(viaStdin ? STDIN_SCRIPT_LAUNCHER : script, script === defenderPilotScript
      || script === ALERT_POLICY_DIAGNOSTIC_SCRIPT || script === GROUP_PROPERTY_DIAGNOSTIC_SCRIPT);
    const env: NodeJS.ProcessEnv = { NODE_ENV: "development" };
    // PowerShellGet resolves its machine-wide cache from ProgramData during import.
    for (const key of [
      "SystemRoot", "SystemDrive", "windir", "PATH", "PSModulePath", "USERPROFILE",
      "LOCALAPPDATA", "APPDATA", "TEMP", "TMP", "ProgramData", "ProgramFiles", "ProgramFiles(x86)",
    ]) env[key] = process.env[key];
    const hasInventory = categories.includes(MAILBOXES) || categories.includes(GROUPS);
    const limitLabel = categories.includes(GROUPS) ? "Exchange Online collection including Groups" : "All Mailboxes collection";
    let child: ReturnType<typeof execFile>;
    // A cancelled worker is reported before it has ended. The hosted worker's turn and private folder last until it has.
    const afterExit = (finish: () => void) => {
      if (shell && child?.pid && child.exitCode === null && child.signalCode === null) child.once("close", finish);
      else finish();
    };
    try {
    child = execFile(shell?.executable ?? powershell, shell?.args(encodedScript) ?? [
      "-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand", encodedScript,
    ], { env, windowsHide: true, ...shell?.options, timeout,
      maxBuffer: hasInventory || collect ? MAX_EXCHANGE_BYTES + 8192
        : script === defenderPilotScript || script === purviewImportScript
          || script === ALERT_POLICY_DIAGNOSTIC_SCRIPT || script === GROUP_PROPERTY_DIAGNOSTIC_SCRIPT
          ? 512 * 1024 : 8192, signal }, (error, stdout) => afterExit(() => {
      if (error?.code === "ERR_CHILD_PROCESS_STDIO_MAXBUFFER" && (hasInventory || collect)) {
        return reject(new ExchangeCollectionError(413, script === ALERT_POLICY_DIAGNOSTIC_SCRIPT
          ? "Alert Policies collection exceeds the 7 MiB Exchange export payload limit."
          : script === purviewImportScript ? "Purview collection exceeds the 7 MiB payload limit."
          : collect ? "Defender collection exceeds the 7 MiB payload limit." : `${limitLabel} exceeds the 7 MiB Exchange export payload limit.`));
      }
      if (error) {
        report?.({ ...classifyWorkerFailure(error),
          exited: typeof child?.exitCode === "number" || typeof child?.signalCode === "string" });
        return resolve(null);
      }
      const parsed = parseWorkerOutput(stdout);
      if (parsed === undefined) {
        report?.({ stage: "worker_output", reason: stdout.trim() ? "output_not_json" : "output_empty" });
        return resolve(null);
      }
      resolve(parsed);
    }));
    } catch (error) {
      // A synchronous spawn failure (for example ENAMETOOLONG) means PowerShell never started.
      if (!report) throw error;
      const launchFailure = classifyWorkerFailure(error, true);
      report(launchFailure);
      logWorkerFacts(workerLabel(script), null, launchFailure);
      return reject(new ExchangeCollectionError(502, "The PowerShell worker could not be started."));
    }
    child.stdin?.on("error", () => {});
    child.stdin?.end((viaStdin ? `${gzipSync(Buffer.from(script, "utf8")).toString("base64")}\n` : "")
      + JSON.stringify({ token, tenant, operator, categories,
        ...(pilotCommand && { command: pilotCommand, digestKey, collect, importOnly, readOnly, detailShape, targeted }) }), "utf8");
  });
  if (m365Runtime() !== "hosted") return start();
  // Every pilot and diagnostic stays local. Purview and Alert Policies run here only as a collection, with their own switches.
  if (![mailFlowScript, defenderPilotScript].includes(script) && !script.startsWith(DISCOVERY_MARK)
      && !(collect && (script === purviewImportScript ? purviewCollectionEnabled()
        : script === ALERT_POLICY_DIAGNOSTIC_SCRIPT && alertPolicyCollectionEnabled()))) {
    return Promise.reject(new ExchangeCollectionError(404, "This collection is available only in local Windows development."));
  }
  return startHosted(start, signal, script, report);
}

// The time limit of a worker starts with the worker, not while it waits for its turn. A worker that could not start is
// always an error (503), never an empty or denied read. Only Purview and Alert Policies turn it into "not collected".
async function startHosted(start: (shell: HostedShell) => Promise<unknown>, signal: AbortSignal, script: string,
  report?: (failure: WorkerFailure) => void) {
  const { withHostedPowerShell, HostedWorkerError } = await import("../hosted-worker");
  try {
    return await withHostedPowerShell(start, signal);
  } catch (cause) {
    if (cause instanceof ExchangeCollectionError) throw cause;
    if (signal.aborted) {
      report?.({ stage: "worker_execution", reason: "aborted" });
      return null;
    }
    const known = cause instanceof HostedWorkerError;
    const failure: WorkerFailure = { stage: "worker_launch", reason: known ? cause.reason : "unknown" };
    report?.(failure);
    logWorkerFacts(workerLabel(script), null, failure);
    throw new ExchangeCollectionError(503, known ? cause.message : "The PowerShell worker could not be started. Nothing was collected.");
  }
}

export class ExchangeCollectionError extends Error {
  // workerTimeout records that the worker ran past its fixed limit and returned nothing. Its final security outcome
  // cannot be verified, so normal generation fails closed even when other services were collected. The exception is a
  // Purview or Alert Policies worker on a verified connection (see isolateCompliance).
  constructor(readonly status: number, message: string, readonly workerTimeout = false) { super(message); }
}

const FACT_VALUES = {
  stage: ["runtime", "connect", "identity", "import", "metadata", "probe", "reads", "read", "complete"],
  connection: ["not_attempted", "accepted", "failed"],
  sessionIdentity: ["unverified", "verified", "mismatch"],
  cleanup: ["not_required", "unconfirmed", "confirmed"],
  execution: ["not_attempted", "captured", "empty", "partial", "permission_denied", "retrieval_failed", "unavailable",
    "succeeded", "failed", "limit_exceeded", "metadata_captured"],
} as const;
const PATH_SCOPES = ["none", "unnamed", "temp", "localappdata", "appdata", "programdata", "windows", "profile", "other"];
const FACT_TOKEN = /^[A-Za-z][A-Za-z0-9_.]{0,63}$/;

// Allowlisted facts of a worker result for the server log: fixed stage and status names, fixed .NET type names, the
// numeric HTTP status and AADSTS codes. Never a message, record, identity, token or response body.
export function workerFacts(raw: Record<string, unknown> | null, report?: WorkerFailure | null) {
  const pick = (name: keyof typeof FACT_VALUES) => (FACT_VALUES[name] as readonly string[]).includes(String(raw?.[name]))
    ? String(raw?.[name]) : null;
  const failure = raw?.failure && typeof raw.failure === "object" ? raw.failure as Record<string, unknown> : null;
  const token = (value: unknown) => typeof value === "string" && FACT_TOKEN.test(value) ? value : null;
  return {
    stage: pick("stage"), connection: pick("connection"),
    accepted: typeof raw?.accepted === "boolean" ? raw.accepted : null,
    sessionIdentity: pick("sessionIdentity"), cleanup: pick("cleanup"), execution: pick("execution"),
    disconnected: typeof raw?.disconnected === "boolean" ? raw.disconnected : null,
    worker: report ? { stage: report.stage, reason: report.reason } : null,
    failure: failure ? { category: token(failure.category), exceptionType: token(failure.exceptionType),
      innerType: token(failure.innerType), webStatus: token(failure.webStatus),
      httpStatus: Number.isInteger(failure.httpStatus) ? failure.httpStatus : null,
      aadstsCodes: Array.isArray(failure.aadstsCodes)
        ? failure.aadstsCodes.filter(code => typeof code === "string" && /^AADSTS[0-9]{1,7}$/.test(code)).slice(0, 4) : [],
      origin: Array.isArray(failure.origin)
        ? failure.origin.filter(name => typeof name === "string" && /^[A-Za-z_][A-Za-z0-9_.<>+]{0,119}$/.test(name)).slice(0, 4) : [],
      pathScope: PATH_SCOPES.includes(String(failure.pathScope)) ? String(failure.pathScope) : null,
      messageClass: failure.messageClass === "module_not_formed" ? "module_not_formed" : null } : null,
  };
}

// Names the worker for logs only; never derived from user input.
function workerLabel(script: string) {
  return script === mailFlowScript ? "exchange-online" : script === defenderPilotScript ? "defender"
    : script === purviewImportScript ? "purview" : script === ALERT_POLICY_DIAGNOSTIC_SCRIPT ? "alert-policies"
    : script.startsWith(DISCOVERY_MARK) ? "access-discovery" : "diagnostic";
}

export function logWorkerFacts(service: string, raw: Record<string, unknown> | null, report?: WorkerFailure | null, command?: string) {
  globalThis.console?.warn?.(`[exchange-worker] ${JSON.stringify({ service, ...(command && { command }), ...workerFacts(raw, report) })}`);
}

// A connection that the service refused before any session existed, with the end state confirmed (no connection
// remains). Nothing was read and nothing needs cleanup, so the refusal is isolated to what the worker was reading. It is a
// denial only when Microsoft's own authorization refusal (HTTP 403 or PermissionDenied) is recorded; any other cause is a
// retrieval failure, never a denial. Anything else (an accepted connection with an unconfirmed cleanup or a session
// identity that did not match) is not a refusal and stays fail-closed.
export function connectionRefusal(raw: Record<string, unknown> | null): "permission_denied" | "retrieval_failed" | null {
  if (!raw || raw.stage !== "connect") return null;
  const exchangeOnline = "accepted" in raw;
  const refused = exchangeOnline
    ? raw.accepted === false && raw.disconnected === true
    : raw.connection !== "accepted" && raw.sessionIdentity === "unverified" && raw.cleanup === "confirmed";
  if (!refused) return null;
  const failure = raw.failure && typeof raw.failure === "object" ? raw.failure as Record<string, unknown> : null;
  return failure?.httpStatus === 403 || failure?.category === "PermissionDenied" || moduleServiceRefusal(failure)
    ? "permission_denied" : "retrieval_failed";
}

// The ExchangeOnlineManagement module hides the service's HTTP status when it builds the session: New-EXOModule requests the
// command definitions from the service and, on HTTP 403, throws UnauthorizedAccessException from its own ProcessRecord
// (static analysis of ExchangeOnlineManagement 3.11.1: the exception is created only from the service's error message, never
// from a file-system call, which would name a path). The throwing frame therefore identifies Microsoft's refusal even though
// no status reaches the worker. The module's other UnauthorizedAccessException source (a 401 in
// CheckResponseHeadersAndGetNewTokenIfNeeded) has a different first frame and stays an ordinary failure.
const MODULE_REFUSAL_FRAME = "Microsoft.Exchange.Management.ExoPowershellSnapin.NewEXOModule.ProcessRecord";
function moduleServiceRefusal(failure: Record<string, unknown> | null) {
  return failure?.exceptionType === "UnauthorizedAccessException" && failure.httpStatus === 0
    && Array.isArray(failure.origin) && failure.origin[0] === MODULE_REFUSAL_FRAME;
}

// A connection that Microsoft refused earlier in this same request (end state confirmed, nothing read). The same refusal
// would repeat for every remaining category of that session type and take a full connection attempt each time, so the
// rest of the request reuses it. It is never kept beyond the request and never decided before the first attempt.
export type Refusal = "permission_denied" | "retrieval_failed";
export type Refusals = { exchange?: Refusal; compliance?: Refusal };

// Purview and Alert Policies on a verified connection: Microsoft does not support their sessions on Linux, so a worker that
// gives no usable result costs only what it was reading. True records that as "not collected", never as empty; false keeps
// the closed failure. It stays closed when the request was cancelled, and for every session whose tenant was not proven.
// Without a session (no output, or no accepted connection) the rest of this request would fail the same way and take a full
// time limit each time, so it starts no further compliance worker.
// An unconfirmed cleanup is isolated only on the hosted site: there the result is used only after the process has ended, and
// its private folder is removed. The module's sessions are REST calls with the token and exist only in that process.
function isolateCompliance(raw: Record<string, unknown> | null, signal: AbortSignal, refusals: Refusals) {
  const accepted = raw?.connection === "accepted";
  if (signal.aborted || raw?.sessionIdentity === "mismatch" || raw?.stage === "identity"
      || (accepted && raw?.sessionIdentity !== "verified")
      || (raw?.cleanup === "unconfirmed" && m365Runtime() !== "hosted")) return false;
  if (!accepted) refusals.compliance = "retrieval_failed";
  return true;
}
const workerNotStarted = (cause: unknown) => cause instanceof ExchangeCollectionError && [502, 503].includes(cause.status);

// Normal generation only: records whether the worker stopped at its fixed time limit, never a cancelled request.
function workerTimeoutProbe(signal: AbortSignal) {
  let failure: WorkerFailure | null = null;
  return { report: (value: WorkerFailure) => { failure = value; },
    timedOut: () => failure?.reason === "timeout_or_terminated" && !signal.aborted };
}

// Stage B (owner-approved 2026-12-16): the combined export binds the Exchange Online, Defender and Purview identity
// before any Microsoft 365 service is read. The same checks run again inside each collection function, unchanged.
export function requireExchangeFamilyIdentity(request: Request, token: string, reportTenant: string,
  services: { exchange: boolean; defender: boolean; purview: boolean }, verified?: StageCOperator) {
  if (services.exchange) approvedExchangeIdentity(request, token, reportTenant, verified);
  if (services.defender) approvedDefenderIdentity(request, token, reportTenant, true, verified);
  if (services.purview) approvedPurviewIdentity(request, token, reportTenant, true, verified);
}

// Server-only collection authorization (not NEXT_PUBLIC_, so never inlined into browser bundles). The
// NEXT_PUBLIC_EXCHANGE_TOKEN_PROBE, NEXT_PUBLIC_DEFENDER_COLLECTION and NEXT_PUBLIC_PURVIEW_COLLECTION values
// only control which selectors the browser shows; they never authorize a tenant read.
export function exchangeCollectionEnabled() { return process.env.EXCHANGE_COLLECTION_ENABLED === "1"; }
export function defenderCollectionEnabled() { return process.env.DEFENDER_COLLECTION_ENABLED === "1"; }
// Purview and Alert Policies need Security & Compliance PowerShell, which Microsoft does not support on Linux. On the hosted
// site each therefore needs a second switch of its own, so that a value already set there never turns it on.
export function purviewCollectionEnabled() {
  return process.env.PURVIEW_COLLECTION_ENABLED === "1"
    && (m365Runtime() !== "hosted" || process.env.PURVIEW_HOSTED_COLLECTION === "1");
}
// Default-off server gate for Alert Policies in normal Generate; it never applies without EXCHANGE_COLLECTION_ENABLED.
export function alertPolicyCollectionEnabled() {
  return process.env.ALERT_POLICY_COLLECTION_ENABLED === "1"
    && (m365Runtime() !== "hosted" || process.env.ALERT_POLICY_HOSTED_COLLECTION === "1");
}

function localExchangeRuntime() {
  const configuredOrigin = process.env.NEXTAUTH_URL;
  const localOrigin = configuredOrigin && URL.canParse(configuredOrigin) ? new URL(configuredOrigin) : null;
  if (process.env.NODE_ENV !== "development" || process.platform !== "win32"
      || !(exchangeCollectionEnabled() || defenderCollectionEnabled() || purviewCollectionEnabled())
      || !localOrigin || !["http:", "https:"].includes(localOrigin.protocol)
      || !["localhost", "127.0.0.1"].includes(localOrigin.hostname)) {
    throw new ExchangeCollectionError(404, "Exchange Online collection is available only in the opted-in local Windows development environment.");
  }
  return localOrigin;
}

// The local Windows development server, or the hosted site (see runtime.ts).
export function requireLocalExchange(request: Request) {
  if (m365Runtime() === "hosted") {
    if (!exchangeCollectionEnabled() && !defenderCollectionEnabled() && !purviewCollectionEnabled()) {
      throw new ExchangeCollectionError(404, "Exchange Online collection is not enabled on this server.");
    }
    if (!m365RequestAllowed(request) || !request.headers.has("origin")) {
      throw new ExchangeCollectionError(403, "Use the signed-in Document Generator to access Exchange.");
    }
    return;
  }
  const localOrigin = localExchangeRuntime();
  if (request.headers.get("host") !== localOrigin.host || request.headers.get("origin") !== localOrigin.origin
      || request.headers.get("sec-fetch-site") !== "same-origin" || request.headers.has("authorization")) {
    throw new ExchangeCollectionError(403, "Use the local Document Generator to access Exchange.");
  }
}

// The tenant and account a worker may use: those of the verified connection. Only local development without a connection
// (and so every pilot and diagnostic) uses its settings.
function approvedAccount(verified?: StageCOperator) {
  if (!verified && m365Runtime() === "hosted") {
    throw new ExchangeCollectionError(403, "Connect the client tenant before collecting Exchange Online or Defender.");
  }
  const tenant = verified ? m365Tenant(verified) : process.env.EXCHANGE_PROBE_TENANT_ID?.trim();
  if (verified && !tenant) {
    throw new ExchangeCollectionError(403, "Collection from the connected client tenant is not allowed on this server.");
  }
  return { tenant, operator: verified?.upn ?? process.env.EXCHANGE_PROBE_OPERATOR_UPN?.trim(),
    operatorId: verified?.operator ?? process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim() };
}

function approvedDefenderIdentity(request: Request, token: string, reportTenant: string, collection = false, verified?: StageCOperator) {
  requireLocalExchange(request);
  // The legacy pilot mode switch is additionally required for pilot reads, never sufficient on its own.
  if (!defenderCollectionEnabled() || (!collection && (process.env.NEXT_PUBLIC_DEFENDER_PILOT !== "1" || m365Runtime() === "hosted"))) {
    throw new ExchangeCollectionError(404, collection ? "Microsoft Defender collection is unavailable in this runtime."
      : "The local Defender authorization pilot is disabled.");
  }
  const { tenant, operator, operatorId } = approvedAccount(verified);
  const clientId = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (!tenant || !GUID.test(tenant) || !operator || !/^[^\s@]+@[^\s@]+$/.test(operator)
      || !operatorId || !GUID.test(operatorId) || !clientId || !GUID.test(clientId)) {
    throw new ExchangeCollectionError(503, "Exchange collection is not configured on this server: the tenant, the operator or the application ID is missing.");
  }
  if (!matchesGuid(request.headers.get("x-exchange-selected-tenant"), tenant)
      || !matchesGuid(request.headers.get("x-exchange-selected-operator"), operatorId)
      || !matchesGuid(reportTenant, tenant)) {
    throw new ExchangeCollectionError(403, "The selected account or tenant does not match the approved account and client tenant.");
  }
  if (!token || token.length > MAX_TOKEN_BYTES || !matchesExchangeClaims(token, tenant, operatorId, clientId)) {
    throw new ExchangeCollectionError(403, "The Exchange token could not be bound to the approved delegated account.");
  }
  return { tenant, operator, operatorId };
}

function approvedPurviewIdentity(request: Request, token: string, selectedTenant: string, collection = false, verified?: StageCOperator) {
  requireLocalExchange(request);
  const enabled = purviewCollectionEnabled() && (collection || m365Runtime() !== "hosted"
    && (process.env.NEXT_PUBLIC_PURVIEW_READ_PILOT === "1" || process.env.NEXT_PUBLIC_PURVIEW_PILOT === "1"));
  if (!enabled) {
    throw new ExchangeCollectionError(404, collection ? "Microsoft Purview collection is unavailable in this runtime."
      : "The local Purview pilot is disabled.");
  }
  const { tenant, operator, operatorId } = approvedAccount(verified);
  const clientId = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (!tenant || !GUID.test(tenant) || !operator || !/^[^\s@]+@[^\s@]+$/.test(operator)
      || !operatorId || !GUID.test(operatorId) || !clientId || !GUID.test(clientId)) {
    throw new ExchangeCollectionError(503, "Exchange collection is not configured on this server: the tenant, the operator or the application ID is missing.");
  }
  if (!matchesGuid(request.headers.get("x-exchange-selected-tenant"), tenant)
      || !matchesGuid(request.headers.get("x-exchange-selected-operator"), operatorId)
      || !matchesGuid(selectedTenant, tenant)) {
    throw new ExchangeCollectionError(403, "The selected account or tenant does not match the approved account and client tenant.");
  }
  if (!token || token.length > MAX_TOKEN_BYTES || !matchesExchangeClaims(token, tenant, operatorId, clientId)) {
    throw new ExchangeCollectionError(403, "The token is not bound to the approved delegated Exchange account.");
  }
  return { tenant, operator, operatorId };
}

// Explicitly initiated Alert Policies diagnostic. Server-only switch; the Exchange collection switch, local Windows
// origin checks, the approved tenant/operator/client identity and the Exchange token binding all apply unchanged.
function approvedAlertPolicyIdentity(request: Request, token: string, selectedTenant: string) {
  return approvedDiagnosticIdentity(request, token, selectedTenant, "ALERT_POLICY_DIAGNOSTIC",
    "The local Alert Policies diagnostic is disabled.");
}

function approvedDiagnosticIdentity(request: Request, token: string, selectedTenant: string,
  flag: "ALERT_POLICY_DIAGNOSTIC" | "GROUP_PROPERTY_DIAGNOSTIC", disabled: string) {
  requireLocalExchange(request);
  if (!exchangeCollectionEnabled() || process.env[flag] !== "1" || m365Runtime() === "hosted") {
    throw new ExchangeCollectionError(404, disabled);
  }
  const { tenant, operator, operatorId } = approvedAccount();
  const clientId = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (!tenant || !GUID.test(tenant) || !operator || !/^[^\s@]+@[^\s@]+$/.test(operator)
      || !operatorId || !GUID.test(operatorId) || !clientId || !GUID.test(clientId)) {
    throw new ExchangeCollectionError(503, "Configure the approved local Exchange tenant and operator identity.");
  }
  if (!matchesGuid(request.headers.get("x-exchange-selected-tenant"), tenant)
      || !matchesGuid(request.headers.get("x-exchange-selected-operator"), operatorId)
      || !matchesGuid(selectedTenant, tenant)) {
    throw new ExchangeCollectionError(403, "The selected account or tenant does not match the approved pilot identity.");
  }
  if (!token || token.length > MAX_TOKEN_BYTES || !matchesExchangeClaims(token, tenant, operatorId, clientId)) {
    throw new ExchangeCollectionError(403, "The token is not bound to the approved delegated Exchange account.");
  }
  return { tenant, operator };
}

const ALERT_PROPERTY = /^[A-Za-z][A-Za-z0-9_]{0,63}$/;
const ALERT_TYPE = /^[A-Za-z0-9_.+`\[\],]{1,160}$/;
const ALERT_TOKEN = /^(?:[A-Za-z][A-Za-z0-9]{0,39}|true|false|null|other|collection|missing)$/;
const ALERT_CLASSIFICATION = new Set(["Category", "Severity", "Disabled", "IsSystemRule", "ThreatType",
  "AggregationType", "NotificationEnabled", "Mode", "Type", "PolicyType"]);
const count = (value: unknown, maximum = 2000) => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= maximum
  ? Number(value) : null;
const record = (value: unknown) => value && typeof value === "object" && !Array.isArray(value)
  ? value as Record<string, unknown> : {};
// Sanitized coverage of the Exchange Online reads: the fixed read state and how many records Microsoft returned for each
// command. Counts and state names only; never a name, address or identifier. It shows whether a small inventory is what
// Microsoft returned or something lost afterwards.
export function exchangeReadCounts(collection: Record<string, unknown>) {
  const sources = record(collection.sources);
  const counts: Record<string, { state: string | null; count: number | null }> = {};
  const add = (label: string, state: unknown, source: unknown) => {
    const rows = record(source).records;
    counts[label] = { state: READ_STATES.includes(state as ReadState) ? String(state) : null,
      count: Array.isArray(rows) ? rows.length : null };
  };
  if ("mailboxes" in collection) add("Get-EXOMailbox", collection.mailboxes, sources["Get-EXOMailbox"]);
  const groups = record(collection.groups);
  for (const command of GROUP_COMMANDS) if (command in groups) add(command, groups[command], sources[command]);
  return counts;
}

// The categories whose collection Microsoft itself refused in this request, for the selector only. A category is denied
// when every read behind it was refused (HTTP 403 or PermissionDenied, or a refused service connection with confirmed
// cleanup). Every other outcome, including a failure whose cause is unknown, is not a denial. Microsoft still authorizes
// every collection request; this never grants or withholds access.
export function deniedExchangeFamilyCategories(service: "exchange" | "defender" | "purview", reads: unknown,
  selected: readonly string[]) {
  const data = record(reads);
  if (service === "exchange") {
    const groups = record(data.groups);
    const refused = (category: string) => category === MAIL_FLOW
      ? data.transport === "permission_denied" && data.organization === "permission_denied"
      : category === MAILBOXES ? data.mailboxes === "permission_denied"
      : category === GROUPS ? GROUP_COMMANDS.every(command => groups[command] === "permission_denied")
      : category === ALERT_POLICIES && data.alertPolicies === "permission_denied";
    return { checked: [...selected], denied: selected.filter(refused) };
  }
  const results = record(data.payload).results;
  const byCategory = new Map<string, string[]>();
  for (const item of Array.isArray(results) ? results : []) {
    const { categoryId, status } = record(item);
    if (typeof categoryId === "string" && typeof status === "string") {
      byCategory.set(categoryId, [...byCategory.get(categoryId) ?? [], status]);
    }
  }
  return { checked: [...byCategory.keys()],
    denied: [...byCategory].filter(([, states]) => states.every(state => state === "permission_denied")).map(([category]) => category) };
}

const oneOf = (value: unknown, allowed: string[]) => allowed.includes(String(value)) ? String(value) : "unknown";

// Rebuilds the worker output from allowlisted, bounded fields only; anything else is dropped.
export function normalizeAlertPolicyDiagnostic(raw: unknown) {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const r = raw as Record<string, unknown>;
  const total = count(r.count);
  const properties: Record<string, { present: number; null: number; missing: number; types: string[] }> = {};
  let dropped = 0;
  for (const [name, value] of Object.entries(record(r.properties)).slice(0, 120)) {
    const entry = record(value);
    const present = count(entry.present); const nulls = count(entry.null); const missing = count(entry.missing);
    if (!ALERT_PROPERTY.test(name) || present === null || nulls === null || missing === null) { dropped++; continue; }
    properties[name] = { present, null: nulls, missing,
      types: (Array.isArray(entry.types) ? entry.types : []).slice(0, 4).map(type => ALERT_TYPE.test(String(type)) ? String(type) : "unknown") };
  }
  const values: Record<string, { counts: Record<string, number>; overflow: number }> = {};
  for (const [name, value] of Object.entries(record(r.values))) {
    if (!ALERT_CLASSIFICATION.has(name)) { dropped++; continue; }
    const counts: Record<string, number> = {};
    for (const [token, n] of Object.entries(record(record(value).counts)).slice(0, 20)) {
      const valid = count(n);
      if (ALERT_TOKEN.test(token) && valid !== null) counts[token] = valid; else dropped++;
    }
    values[name] = { counts, overflow: count(record(value).overflow) ?? 0 };
  }
  const categoryByDisabled: Record<string, number> = {};
  for (const [pair, n] of Object.entries(record(r.categoryByDisabled)).slice(0, 40)) {
    const [category, disabled, extra] = pair.split("|");
    const valid = count(n);
    if (extra === undefined && ALERT_TOKEN.test(category ?? "") && ALERT_TOKEN.test(disabled ?? "") && valid !== null) {
      categoryByDisabled[pair] = valid;
    } else dropped++;
  }
  const failure = record(r.failure);
  return {
    command: "Get-ProtectionAlert",
    connection: oneOf(r.connection, ["not_attempted", "accepted"]),
    sessionIdentity: oneOf(r.sessionIdentity, ["unverified", "verified"]),
    imported: r.imported === true,
    stage: oneOf(r.stage, ["runtime", "connect", "identity", "import", "read", "complete"]),
    execution: oneOf(r.execution, ["not_attempted", "unavailable", "empty", "captured", "partial",
      "permission_denied", "retrieval_failed"]),
    cleanup: oneOf(r.cleanup, ["not_required", "confirmed", "unconfirmed"]),
    count: total, limitExceeded: r.limitExceeded === true, recordLimit: 2000,
    properties, propertiesTruncated: r.propertiesTruncated === true,
    invalidPropertyNames: count(r.invalidPropertyNames, 100000) ?? 0,
    values, categoryByDisabled, droppedEntries: dropped,
    failure: r.failure ? { category: /^[A-Za-z]{1,50}$/.test(String(failure.category)) ? String(failure.category) : "unknown",
      exceptionType: /^[A-Za-z]{1,80}$/.test(String(failure.exceptionType)) ? String(failure.exceptionType) : "unknown",
      webStatus: /^[A-Za-z]{1,50}$/.test(String(failure.webStatus)) ? String(failure.webStatus) : "unknown" } : null,
    capturedAt: typeof r.capturedAt === "string" && !Number.isNaN(Date.parse(r.capturedAt)) ? r.capturedAt : null,
  };
}

export async function readAlertPolicyDiagnostic(request: Request, token: string, selectedTenant: string) {
  const { tenant, operator } = approvedAlertPolicyIdentity(request, token, selectedTenant);
  const raw = await runPowerShell(token, tenant, operator, [], request.signal, ALERT_POLICY_DIAGNOSTIC_SCRIPT,
    "Get-ProtectionAlert", undefined, false, false, true);
  const result = normalizeAlertPolicyDiagnostic(raw);
  if (!result) throw new ExchangeCollectionError(502, "The Alert Policies diagnostic did not return a verifiable result.");
  return result;
}

// One explicitly initiated, read-only Groups property diagnostic (local panel, Run Diagnostic only). It uses the normal
// Exchange connection (Connect-ExchangeOnline -AccessToken, one verified non-EOP session, confirmed cleanup) with the
// three approved group commands only, reads at most 200 groups per command, and returns counts and .NET type names.
// Group names, addresses, descriptions and identifiers never leave the worker.
export const GROUP_PROPERTY_DIAGNOSTIC_SCRIPT = String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$pilot = [Console]::In.ReadToEnd() | ConvertFrom-Json
$commands = @('Get-DistributionGroup', 'Get-UnifiedGroup', 'Get-DynamicDistributionGroup')
$limit = 200
$result = [ordered]@{ connection = 'not_attempted'; sessionIdentity = 'unverified'; cleanup = 'not_required';
    stage = 'runtime'; commands = [ordered]@{}; capturedAt = [datetime]::UtcNow.ToString('o') }
function Add-Count($map, [string]$key) { if ($map.Contains($key)) { $map[$key]++ } elseif ($map.Count -lt 20) { $map[$key] = 1 } }
function Get-TypeName($value) {
    if ($null -eq $value) { return 'null' }
    $name = $value.GetType().FullName
    if ($name -cmatch '^[A-Za-z0-9_.+\[\],]{1,160}$') { return $name }
    return 'other'
}
function Get-Shape($value) {
    if ($null -eq $value) { return 'null' }
    if ($value -is [string]) { if ($value.Length -eq 0) { return 'emptyString' } return 'string' }
    if ($value -is [Collections.IEnumerable]) { if (@($value).Count -eq 0) { return 'emptyCollection' } return 'collection' }
    return 'scalar'
}
function Read-GroupShape([string]$command) {
    $entry = [ordered]@{ execution = 'not_attempted'; count = 0; limitReached = $false; properties = [ordered]@{};
        emailAddresses = [ordered]@{ primarySmtp = 0; secondarySmtp = 0; secondarySmtpMatchingPrimary = 0; x500 = 0;
            spo = 0; otherPrefix = 0; nonString = 0; recordsWithSecondarySmtp = 0; recordsPrimaryOnly = 0 };
        values = [ordered]@{} }
    $result.commands[$command] = $entry
    $read = Get-Command -Name $command -ListImported -ErrorAction SilentlyContinue
    if (-not $read) { $entry.execution = 'unavailable'; return }
    $names = @('EmailAddresses', 'Description', 'Notes', 'RecipientTypeDetails', 'GroupType', 'ResourceProvisioningOptions',
        'IsMembershipDynamic', 'AccessType', 'ExternalDirectoryObjectId')
    try {
        & $command -ResultSize $limit -ErrorAction Stop | ForEach-Object {
            $entry.count++
            foreach ($name in $names) {
                if (-not $entry.properties.Contains($name)) {
                    $entry.properties[$name] = [ordered]@{ missing = 0; shapes = [ordered]@{}; types = [ordered]@{}; itemTypes = [ordered]@{} }
                }
                $stats = $entry.properties[$name]
                $property = $_.PSObject.Properties[$name]
                if ($null -eq $property) { $stats.missing++; continue }
                $value = $property.Value
                Add-Count $stats.shapes (Get-Shape $value)
                Add-Count $stats.types (Get-TypeName $value)
                if ($null -ne $value -and $value -isnot [string] -and $value -is [Collections.IEnumerable]) {
                    foreach ($item in @($value)) { Add-Count $stats.itemTypes (Get-TypeName $item) }
                }
                if ($name -in @('RecipientTypeDetails', 'GroupType', 'IsMembershipDynamic', 'AccessType') -and $null -ne $value) {
                    if (-not $entry.values.Contains($name)) { $entry.values[$name] = [ordered]@{} }
                    $token = ([string]$value) -replace '\s', ''
                    Add-Count $entry.values[$name] $(if ($token -cmatch '^[A-Za-z][A-Za-z0-9,]{0,79}$') { $token } else { 'other' })
                }
                if ($name -eq 'ResourceProvisioningOptions' -and $null -ne $value) {
                    if (-not $entry.values.Contains($name)) { $entry.values[$name] = [ordered]@{} }
                    foreach ($item in @($value)) {
                        $token = [string]$item
                        Add-Count $entry.values[$name] $(if ($token -cmatch '^[A-Za-z][A-Za-z0-9]{0,39}$') { $token } else { 'other' })
                    }
                }
            }
            $primary = [string]$_.PrimarySmtpAddress
            $addresses = $_.PSObject.Properties['EmailAddresses']
            $secondary = 0
            if ($null -ne $addresses -and $null -ne $addresses.Value) {
                foreach ($address in @($addresses.Value)) {
                    if ($null -eq $address -or -not ($address -is [string] -or
                        $address.GetType().FullName -like 'Microsoft.Exchange.Data.*ProxyAddress')) { $entry.emailAddresses.nonString++; continue }
                    $text = [string]$address
                    if ($text.StartsWith('SMTP:', [StringComparison]::Ordinal)) { $entry.emailAddresses.primarySmtp++ }
                    elseif ($text.StartsWith('smtp:', [StringComparison]::Ordinal)) {
                        if ($text.Substring(5) -eq $primary) { $entry.emailAddresses.secondarySmtpMatchingPrimary++ }
                        else { $entry.emailAddresses.secondarySmtp++; $secondary++ }
                    }
                    elseif ($text -match '^x500:') { $entry.emailAddresses.x500++ }
                    elseif ($text -match '^spo:') { $entry.emailAddresses.spo++ }
                    else { $entry.emailAddresses.otherPrefix++ }
                }
                if ($secondary -gt 0) { $entry.emailAddresses.recordsWithSecondarySmtp++ } else { $entry.emailAddresses.recordsPrimaryOnly++ }
            }
        }
        $entry.limitReached = $entry.count -ge $limit
        $entry.execution = if ($entry.count -eq 0) { 'empty' } else { 'captured' }
    } catch {
        $status = $_.Exception.Response.StatusCode
        if ($entry.count -gt 0) { $entry.execution = 'partial' }
        elseif ($_.CategoryInfo.Category -eq 'PermissionDenied' -or [int]$status -eq 403) { $entry.execution = 'permission_denied' }
        else { $entry.execution = 'retrieval_failed' }
    }
}
$attempted = $false
try {
    Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1 -ErrorAction Stop
    if (@(Get-ConnectionInformation).Count -ne 0) { throw 'Unexpected existing session.' }
    $result.stage = 'connect'
    $attempted = $true
    $result.cleanup = 'unconfirmed'
    Connect-ExchangeOnline -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName $commands -ShowBanner:$false -EnableErrorReporting:$false -ErrorAction Stop | Out-Null
    $result.connection = 'accepted'
    $result.stage = 'identity'
    $connections = @(Get-ConnectionInformation)
    if ($connections.Count -ne 1 -or $connections[0].State -ne 'Connected' -or
        $connections[0].TokenStatus -ne 'Active' -or $connections[0].IsEopSession -ne $false -or
        $connections[0].CertificateAuthentication -ne $false -or [string]$connections[0].TenantID -ne $pilot.tenant) {
        throw 'Session identity mismatch.'
    }
    $result.sessionIdentity = 'verified'
    $result.stage = 'read'
    foreach ($command in $commands) { Read-GroupShape $command }
    $result.stage = 'complete'
} catch {
    # PowerShell errors can contain request details. Return the fixed stage only.
} finally {
    if ($attempted) {
        try { Disconnect-ExchangeOnline -Confirm:$false | Out-Null } catch {}
        # The end state is verified: no connection remains. Disconnect can report an error when a refused connection left no session.
        try { if (@(Get-ConnectionInformation).Count -eq 0) { $result.cleanup = 'confirmed' } } catch {}
    }
}
Write-Output ($result | ConvertTo-Json -Depth 8 -Compress)
`;

const DIAGNOSTIC_TYPE = /^[A-Za-z0-9_.+\[\],]{1,160}$/;
const DIAGNOSTIC_TOKEN = /^[A-Za-z][A-Za-z0-9,]{0,79}$/;
const GROUP_DIAGNOSTIC_PROPERTIES = ["EmailAddresses", "Description", "Notes", "RecipientTypeDetails", "GroupType",
  "ResourceProvisioningOptions", "IsMembershipDynamic", "AccessType", "ExternalDirectoryObjectId"];
const GROUP_DIAGNOSTIC_VALUES = ["RecipientTypeDetails", "GroupType", "IsMembershipDynamic", "AccessType", "ResourceProvisioningOptions"];
const GROUP_DIAGNOSTIC_SHAPES = ["null", "emptyString", "string", "emptyCollection", "collection", "scalar"];
const ADDRESS_COUNTS = ["primarySmtp", "secondarySmtp", "secondarySmtpMatchingPrimary", "x500", "spo", "otherPrefix",
  "nonString", "recordsWithSecondarySmtp", "recordsPrimaryOnly"];

function boundedCounts(value: unknown, keyPattern: RegExp, allowed?: string[]) {
  const counts: Record<string, number> = {};
  for (const [key, n] of Object.entries(record(value)).slice(0, 20)) {
    const valid = count(n, 100000);
    if (valid !== null && (allowed ? allowed.includes(key) : keyPattern.test(key))) counts[key] = valid;
  }
  return counts;
}

// Rebuilds the worker output from allowlisted, bounded fields only; anything else is dropped.
export function normalizeGroupPropertyDiagnostic(raw: unknown) {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const r = raw as Record<string, unknown>;
  const commands: Record<string, unknown> = {};
  for (const command of GROUP_COMMANDS) {
    const entry = record(record(r.commands)[command]);
    const properties: Record<string, unknown> = {};
    for (const name of GROUP_DIAGNOSTIC_PROPERTIES) {
      const stats = record(record(entry.properties)[name]);
      if (!Object.keys(stats).length) continue;
      properties[name] = { missing: count(stats.missing, 100000) ?? 0,
        shapes: boundedCounts(stats.shapes, DIAGNOSTIC_TOKEN, GROUP_DIAGNOSTIC_SHAPES),
        types: boundedCounts(stats.types, DIAGNOSTIC_TYPE), itemTypes: boundedCounts(stats.itemTypes, DIAGNOSTIC_TYPE) };
    }
    const values: Record<string, unknown> = {};
    for (const name of GROUP_DIAGNOSTIC_VALUES) {
      if (record(entry.values)[name] !== undefined) values[name] = boundedCounts(record(entry.values)[name], DIAGNOSTIC_TOKEN);
    }
    commands[command] = {
      execution: entry.execution === undefined ? "not_attempted" : oneOf(entry.execution, ["not_attempted", "unavailable", "empty", "captured", "partial",
        "permission_denied", "retrieval_failed"]),
      count: count(entry.count, 200), limitReached: entry.limitReached === true, recordLimit: 200,
      properties, values, emailAddresses: boundedCounts(entry.emailAddresses, DIAGNOSTIC_TOKEN, ADDRESS_COUNTS),
    };
  }
  return {
    commands,
    connection: oneOf(r.connection, ["not_attempted", "accepted"]),
    sessionIdentity: oneOf(r.sessionIdentity, ["unverified", "verified"]),
    stage: oneOf(r.stage, ["runtime", "connect", "identity", "read", "complete"]),
    cleanup: oneOf(r.cleanup, ["not_required", "confirmed", "unconfirmed"]),
    capturedAt: typeof r.capturedAt === "string" && !Number.isNaN(Date.parse(r.capturedAt)) ? r.capturedAt : null,
  };
}

export async function readGroupPropertyDiagnostic(request: Request, token: string, selectedTenant: string) {
  const { tenant, operator } = approvedDiagnosticIdentity(request, token, selectedTenant, "GROUP_PROPERTY_DIAGNOSTIC",
    "The local Groups property diagnostic is disabled.");
  const raw = await runPowerShell(token, tenant, operator, [], request.signal, GROUP_PROPERTY_DIAGNOSTIC_SCRIPT);
  const result = normalizeGroupPropertyDiagnostic(raw);
  if (!result) throw new ExchangeCollectionError(502, "The Groups property diagnostic did not return a verifiable result.");
  return result;
}

// A Purview pilot or diagnostic failure with a sanitized trace: fixed stage and reason names, the command and the
// worker's own allowlisted stage and failure category. It never carries exception text, tokens or tenant values.
export type PurviewDiagnosticTrace = { stage: string; reason?: string; command?: string; workerStage?: string;
  workerFailure?: string };

export class PurviewDiagnosticError extends ExchangeCollectionError {
  constructor(status: number, message: string, readonly diagnostic: PurviewDiagnosticTrace) { super(status, message); }
}

const IDENTITY_REASONS: Readonly<Record<number, string>> = {
  403: "selected_account_or_token_mismatch", 404: "local_runtime_or_collection_gate_disabled",
  503: "approved_identity_not_configured" };

export async function readPurviewImportPilot(request: Request, token: string, selectedTenant: string,
  requestedMode: "standard" | "targeted" | "property_diagnostic") {
  const trace: PurviewDiagnosticTrace = { stage: "configuration" };
  try {
    return await executePurviewImportPilot(request, token, selectedTenant, requestedMode, trace);
  } catch (error) {
    if (error instanceof PurviewDiagnosticError) throw error;
    const known = error instanceof ExchangeCollectionError;
    if (!trace.reason) {
      trace.reason = !known ? "unexpected_server_error"
        : trace.stage === "identity" ? IDENTITY_REASONS[error.status] ?? "identity_check_failed"
          : trace.stage === "validation" ? "worker_result_invalid" : `http_${error.status}`;
    }
    throw new PurviewDiagnosticError(known ? error.status : 502,
      known ? error.message : "The Purview diagnostic failed on the server.", { ...trace });
  }
}

async function executePurviewImportPilot(request: Request, token: string, selectedTenant: string,
  requestedMode: "standard" | "targeted" | "property_diagnostic", trace: PurviewDiagnosticTrace) {
  const readMode = process.env.NEXT_PUBLIC_PURVIEW_READ_PILOT === "1";
  const targetedRequested = process.env.NEXT_PUBLIC_PURVIEW_TARGETED_VALIDATION === "1";
  const targetedServer = process.env.PURVIEW_TARGETED_VALIDATION === "1";
  if (requestedMode === "targeted" ? !(readMode && targetedRequested && targetedServer)
    : targetedRequested || targetedServer) {
    trace.reason = "targeted_flags_mismatch";
    throw new ExchangeCollectionError(409, "The requested Purview pilot mode is not active. Restart the local server with the targeted flags.");
  }
  // The explicit diagnostic mode (the Purview Property Diagnostic panel) never silently falls back to the base read.
  if (requestedMode === "property_diagnostic" && !(readMode && process.env.PURVIEW_DETAIL_SHAPE_PILOT === "1")) {
    trace.reason = "diagnostic_flags_missing";
    throw new ExchangeCollectionError(409, "The Purview Property Diagnostic is not active. Restart the local server with "
      + "NEXT_PUBLIC_PURVIEW_READ_PILOT=1 and PURVIEW_DETAIL_SHAPE_PILOT=1.");
  }
  const targetedMode = requestedMode === "targeted";
  // The Purview Property Diagnostic: the existing detail-shape read, re-enabled behind the same server-only switch,
  // returning only counts, .NET type names and allowlisted Microsoft schema tokens.
  const detailShapeMode = readMode && !targetedMode && process.env.PURVIEW_DETAIL_SHAPE_PILOT === "1";
  trace.stage = "identity";
  const { tenant, operator } = approvedPurviewIdentity(request, token, selectedTenant);
  trace.stage = "worker";
  const commands = ["Get-Label", "Get-LabelPolicy", "Get-DlpCompliancePolicy", "Get-DlpComplianceRule"];
  const safe = (value: unknown) => typeof value === "string" && /^[A-Za-z]{1,50}$/.test(value) ? value : "unknown";
  // Kept identical to the worker's $detailFields (a test compares them).
  const fields: Record<string, readonly string[]> = {
    "Get-Label": [
      "Name", "DisplayName", "Priority", "ContentType", "Guid", "Tooltip", "Comment", "Settings", "LabelActions",
      "AdvancedSettings", "CreatedBy", "WhenCreated", "WhenChanged", "LastModifiedBy", "ParentId", "ImmutableId",
      "IsParent", "Disabled", "Mode", "Workload", "LocaleSettings", "Conditions", "EncryptionEnabled",
      "EncryptionProtectionType", "EncryptionTemplateId", "EncryptionContentExpiredOnDateInDaysOrNever",
      "EncryptionOfflineAccessDays", "EncryptionDoNotForward", "EncryptionEncryptOnly", "EncryptionPromptUser",
      "EncryptionRightsDefinitions", "ApplyContentMarkingHeaderEnabled", "ApplyContentMarkingHeaderText",
      "ApplyContentMarkingHeaderFontSize", "ApplyContentMarkingHeaderFontColor",
      "ApplyContentMarkingHeaderAlignment", "ApplyContentMarkingHeaderMargin", "ApplyContentMarkingFooterEnabled",
      "ApplyContentMarkingFooterText", "ApplyContentMarkingFooterFontSize", "ApplyContentMarkingFooterFontColor",
      "ApplyContentMarkingFooterAlignment", "ApplyContentMarkingFooterMargin", "ApplyWaterMarkingEnabled",
      "ApplyWaterMarkingText", "ApplyWaterMarkingFontSize", "ApplyWaterMarkingFontColor",
      "ApplyWaterMarkingLayout", "SiteAndGroupProtectionEnabled", "SiteAndGroupProtectionPrivacy",
      "TeamsProtectionEnabled", "TeamsLobbyRestrictionEnforced", "TeamsLobbyBypassScope",
      "TeamsPresentersRestrictionEnforced", "TeamsAllowedPresenters", "TeamsWhoCanRecord",
      "TeamsRecordAutomatically", "TeamsAllowMeetingChat", "TeamsCopyRestrictionEnforced",
      "TeamsEndToEndEncryptionEnabled", "TeamsVideoWatermark"],
    "Get-LabelPolicy": [
      "Name", "Labels", "Priority", "CreatedBy", "WhenCreated", "WhenChanged", "Comment", "ExchangeLocation",
      "ExchangeLocationException", "ModernGroupLocation", "ModernGroupLocationException", "PolicyRBACScopes",
      "Settings", "Setting", "AdvancedSettings", "Workload", "Mode", "Enabled", "DistributionStatus", "Type"],
    "Get-DlpCompliancePolicy": [
      "Name", "Mode", "Priority", "Guid", "Comment", "Enabled", "DistributionStatus", "WhenChanged", "CreatedBy",
      "ExchangeLocation", "SharePointLocation", "OneDriveLocation", "TeamsLocation", "EndpointDlpLocation",
      "ExchangeLocationException", "SharePointLocationException", "OneDriveLocationException",
      "TeamsLocationException", "EndpointDlpLocationException", "PowerBIDlpLocation", "ThirdPartyAppDlpLocation",
      "OnPremisesScannerDlpLocation", "Locations", "EnforcementPlanes", "PolicyRBACScopes", "Workload",
      "IsSimulationPolicy", "ExchangeSenderMemberOf"],
    "Get-DlpComplianceRule": [
      "Name", "Policy", "Priority", "WhenChanged", "Disabled", "Mode", "AdvancedRule", "IsAdvancedRule",
      "ContentContainsSensitiveInformation", "BlockAccess", "BlockAccessScope", "RestrictAccess",
      "EndpointDlpRestrictions", "RestrictWebGrounding", "EnforcePortalAccess", "EncryptRMSTemplate", "NotifyUser",
      "NotifyUserType", "NotifyPolicyTipCustomText", "NotifyPolicyTipDisplayOption", "NotifyEmailCustomText",
      "NotifyAllowOverride", "NotifyOverrideRequirements", "GenerateIncidentReport", "IncidentReportContent",
      "ReportSeverityLevel", "GenerateAlert", "AlertProperties", "AccessScope"],
  };
  const nestedNames = new Set(["Version", "Condition", "Operator", "SubConditions", "ConditionName", "Value",
    "Actions", "ActionName", "Settings", "Key", "Name", "Type", "Enabled", "Scope", "LabelId",
    "MinCount", "MaxCount", "Confidence", "Content", "AttachmentAction", "OutlookDefaultLabel",
    "TeamworkMandatory", "teamworkdefaultlabelid", "powerbidefaultlabelid"]);
  const shapeFields = new Set(["Settings", "LabelActions", "AdvancedRule", "RestrictAccess",
    "ContentContainsSensitiveInformation", "ExchangeLocation", "EndpointDlpLocation"]);
  const shapeKeys = new Set(["Version", "Condition", "Operator", "SubConditions", "ConditionName", "Value",
    "Type", "Settings", "Key", "Name", "Enabled", "Scope", "LabelId", "groups", "labels",
    "sensitivetypes", "confidencelevel", "mincount", "maxcount", "setting", "value",
    "mandatory", "requiredowngradejustification", "defaultlabelid"]);
  const formats = new Set(["over_limit", "empty", "json_array", "json_object", "malformed_json",
    "plain_string", "key_value_pair", "dictionary", "scalar", "object"]);
  const safeType = (value: unknown) => typeof value === "string" &&
    /^[A-Za-z0-9_.+`\[\],]{1,160}$/.test(value) ? value : "unknown";
  const normalize = (raw: Record<string, unknown> | null, selected: string[]) => {
    if (!raw || !["not_attempted", "accepted"].includes(String(raw.connection))
        || !["unverified", "verified"].includes(String(raw.sessionIdentity))
        || !["not_required", "unconfirmed", "confirmed"].includes(String(raw.cleanup))
        || !["runtime", "connect", "identity", "import", "metadata", "read", "complete"].includes(String(raw.stage))) {
      throw new ExchangeCollectionError(502, "The isolated Purview pilot returned invalid diagnostics.");
    }
    const imports = raw.imports as Record<string, unknown> | null;
    if (!imports || Object.keys(imports).length !== selected.length
        || selected.some(command => typeof imports[command] !== "boolean")) {
      throw new ExchangeCollectionError(502, "The isolated Purview pilot returned invalid command statuses.");
    }
    const failure = raw.failure as Record<string, unknown> | null;
    const result: Record<string, unknown> = { connection: raw.connection, sessionIdentity: raw.sessionIdentity,
      imports: Object.fromEntries(selected.map(command => [command, imports[command]])),
      cleanup: raw.cleanup, stage: raw.stage,
      failure: failure ? { category: safe(failure.category), exceptionType: safe(failure.exceptionType),
        webStatus: safe(failure.webStatus) } : null };
    if (targetedMode) {
      const command = selected[0];
      const count = raw.count;
      if (!command || !["Get-Label", "Get-LabelPolicy", "Get-DlpCompliancePolicy"].includes(command)
          || !["not_attempted", "captured", "empty", "partial", "permission_denied", "retrieval_failed",
            "unavailable", "metadata_captured"].includes(String(raw.execution))
          || !Number.isInteger(count) || Number(count) < 0 || Number(count) > 2000
          || typeof raw.limitExceeded !== "boolean"
          || (command === "Get-DlpCompliancePolicy" && Number(count) !== 0)
          || (raw.execution === "metadata_captured" && (command !== "Get-DlpCompliancePolicy"
            || raw.connection !== "accepted" || raw.sessionIdentity !== "verified"))) {
        throw new ExchangeCollectionError(502, "The targeted Purview diagnostic returned invalid coverage.");
      }
      result.execution = raw.execution;
      result.count = count;
      result.limitExceeded = raw.limitExceeded;
      const target = raw.targeted as Record<string, unknown> | null;
      if (target?.kind === "parameter_metadata") {
        const sets = target.parameterSets;
        if (command !== "Get-DlpCompliancePolicy" || raw.execution !== "metadata_captured"
            || typeof target.parameterAvailable !== "boolean"
            || typeof target.parameterType !== "string" || !/^[A-Za-z0-9_.+`\[\]]{1,160}$/.test(target.parameterType)
            || !Array.isArray(sets) || sets.length > 16
            || sets.some(name => typeof name !== "string" || !/^[A-Za-z0-9_.-]{1,80}$/.test(name))
            || !["Function", "Cmdlet", "Alias", "Filter"].includes(String(target.commandType))
            || !["yes", "no", "unverified"].includes(String(target.proxyFunction))) {
          throw new ExchangeCollectionError(502, "The targeted Purview metadata is invalid.");
        }
        result.targeted = { kind: target.kind, parameterAvailable: target.parameterAvailable,
          parameterType: target.parameterType, parameterSets: sets,
          commandType: target.commandType, proxyFunction: target.proxyFunction };
      } else if (target?.kind === "settings_format") {
        const formatNames = ["bracket_pair", "json_object", "json_array", "bracketed_or_braced_text",
          "xml_like", "equals_pair", "plain_text", "empty", "over_limit", "non_string", "unrecognized"];
        const keyNames = ["mandatory", "requiredowngradejustification", "defaultlabelid",
          "outlookdefaultlabel", "teamworkmandatory", "teamworkdefaultlabelid",
          "powerbidefaultlabelid", "powerbimandatory"];
        const valueNames = ["empty", "boolean_text", "guid_text", "integer_text", "other_text"];
        const bounded = (value: unknown) => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= 64_000;
        const counts = (value: unknown, names: string[]) => value && typeof value === "object"
          && !Array.isArray(value) && Object.keys(value).length === names.length
          && names.every(name => bounded((value as Record<string, unknown>)[name]));
        if (command === "Get-DlpCompliancePolicy" || ![target.propertyPresent, target.propertyNull,
          target.propertyMissing, target.inspected, target.truncated, target.unknownKeys].every(bounded)
            || Number(target.propertyPresent) + Number(target.propertyNull)
              + Number(target.propertyMissing) !== Number(count)
            || !counts(target.formats, formatNames) || !counts(target.knownKeys, keyNames)
            || !counts(target.valueShapes, valueNames)) {
          throw new ExchangeCollectionError(502, "The targeted Purview settings shape is invalid.");
        }
        result.targeted = { kind: target.kind, propertyPresent: target.propertyPresent,
          propertyNull: target.propertyNull, propertyMissing: target.propertyMissing,
          inspected: target.inspected, truncated: target.truncated, unknownKeys: target.unknownKeys,
          formats: target.formats, knownKeys: target.knownKeys, valueShapes: target.valueShapes };
      } else if (target !== null) {
        throw new ExchangeCollectionError(502, "The targeted Purview result is invalid.");
      }
      return result;
    }
    if (readMode) {
      const command = selected[0];
      const count = raw.count;
      const observed = raw.fields as Record<string, unknown> | null;
      if (!command || !["not_attempted", "captured", "empty", "partial", "permission_denied", "retrieval_failed", "unavailable"].includes(String(raw.execution))
          || !Number.isInteger(count) || Number(count) < 0 || Number(count) > 2000
          || typeof raw.limitExceeded !== "boolean" || !observed || typeof observed !== "object"
          || Object.keys(observed).some(name => !fields[command].includes(name))
          || (raw.execution === "captured" && Number(count) === 0)
          || (raw.execution === "empty" && Number(count) !== 0)
          || (["captured", "empty", "partial"].includes(String(raw.execution))
            && (raw.connection !== "accepted" || raw.sessionIdentity !== "verified"
              || Object.keys(observed).length !== fields[command].length))) {
        throw new ExchangeCollectionError(502, "The isolated Purview read returned invalid coverage.");
      }
      const safeFields: Record<string, unknown> = {};
      for (const name of fields[command]) {
        const entry = observed[name] as Record<string, unknown> | undefined;
        if (!entry) continue;
        const { present, null: nullCount, missing, types, minElements, maxElements, elementTypes, members } = entry;
        if (![present, nullCount, missing].every(value => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= Number(count))
            || Number(present) + Number(nullCount) + Number(missing) !== Number(count)
            || !Array.isArray(types) || types.length > 8
            || (minElements !== null && (!Number.isInteger(minElements) || Number(minElements) < 0 || Number(minElements) > 2000))
            || (maxElements !== null && (!Number.isInteger(maxElements) || Number(maxElements) < 0 || Number(maxElements) > 2000))
            || (minElements !== null && maxElements !== null && Number(minElements) > Number(maxElements))
            || !Array.isArray(elementTypes) || elementTypes.length > 8
            || !members || typeof members !== "object" || Array.isArray(members)
            || Object.keys(members).length > nestedNames.size
            || Object.entries(members).some(([key, value]) => !nestedNames.has(key)
              || !Array.isArray(value) || value.length > 8)) {
          throw new ExchangeCollectionError(502, "The isolated Purview read returned invalid field counts.");
        }
        safeFields[name] = { present, null: nullCount, missing,
          types: types.map(safeType), minElements, maxElements, elementTypes: elementTypes.map(safeType),
          members: Object.fromEntries(Object.entries(members).map(([key, value]) =>
            [key, (value as unknown[]).map(safeType)])) };
      }
      result.execution = raw.execution;
      result.count = count;
      result.limitExceeded = raw.limitExceeded;
      result.fields = safeFields;
      result.nestedShapeSamples = Math.min(Number(count), 3);
      result.nestedShapeCoverage = Number(count) > 3 ? "sampled" : "all_returned_records";
      // minElements and maxElements cover every returned record; element types and members are sampled.
      result.elementCountCoverage = "all_returned_records";
      if (detailShapeMode) {
        const rawShapes = raw.detailShapes as Record<string, unknown> | null;
        if (!rawShapes || typeof rawShapes !== "object" || Array.isArray(rawShapes)
            || Object.keys(rawShapes).some(name => !shapeFields.has(name) || !fields[command].includes(name))) {
          throw new ExchangeCollectionError(502, "The isolated Purview detail shape is invalid.");
        }
        const shapes: Record<string, unknown> = {};
        for (const [name, value] of Object.entries(rawShapes)) {
          const shape = value as Record<string, unknown>;
          const observedFormats = shape?.formats as Record<string, unknown> | null;
          const observedKeys = shape?.keys as Record<string, unknown> | null;
          const within = (value: unknown) => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= 64_000;
          if (!shape || !observedFormats || typeof observedFormats !== "object" || Array.isArray(observedFormats)
              || !observedKeys || typeof observedKeys !== "object" || Array.isArray(observedKeys)
              || !within(shape.unknownKeys) || !within(shape.truncated) || !within(shape.inspected)
              || Object.entries(observedFormats).some(([key, count]) => !formats.has(key) || !within(count))
              || Object.entries(observedKeys).some(([key, count]) => !shapeKeys.has(key) || !within(count))) {
            throw new ExchangeCollectionError(502, "The isolated Purview detail shape is invalid.");
          }
          shapes[name] = { formats: observedFormats, keys: observedKeys,
            unknownKeys: shape.unknownKeys, truncated: shape.truncated, inspected: shape.inspected };
        }
        result.detailShapes = shapes;
        const rawMarkers = raw.markers as Record<string, unknown> | null;
        const within = (value: unknown) => Number.isInteger(value) && Number(value) >= 0 && Number(value) <= 64_000;
        if (!rawMarkers || typeof rawMarkers !== "object" || Array.isArray(rawMarkers)
            || Object.keys(rawMarkers).length > 96
            || Object.entries(rawMarkers).some(([bucket, tokens]) => !/^[A-Za-z]{1,40}\.[A-Za-z]{1,40}$/.test(bucket)
              || !tokens || typeof tokens !== "object" || Array.isArray(tokens) || Object.keys(tokens).length > 65
              || Object.entries(tokens).some(([token, count]) => !/^[A-Za-z0-9._-]{1,64}$/.test(token) || !within(count)))) {
          throw new ExchangeCollectionError(502, "The Purview property diagnostic markers are invalid.");
        }
        result.markers = Object.fromEntries(Object.entries(rawMarkers).map(([bucket, tokens]) =>
          [bucket, Object.fromEntries(Object.entries(tokens as Record<string, number>))]));
      }
    }
    return result;
  };
  if (!readMode) {
    const raw = await runPowerShell(token, tenant, operator, [], request.signal, purviewImportScript) as Record<string, unknown> | null;
    return { tokenValidation: "passed", ...normalize(raw, commands) };
  }
  const outcomes: Record<string, unknown> = {};
  const selectedCommands = targetedMode ? ["Get-DlpCompliancePolicy", "Get-Label", "Get-LabelPolicy"] : commands;
  const workerStages = ["runtime", "connect", "identity", "import", "metadata", "read", "complete"];
  for (const command of selectedCommands) {
    trace.stage = "worker";
    trace.command = command;
    let failure: WorkerFailure | null = null;
    const raw = await runPowerShell(token, tenant, operator, [], request.signal, purviewImportScript,
      command, undefined, false, false, true, detailShapeMode, targetedMode,
      reported => { failure = reported; trace.stage = reported.stage; trace.reason = reported.reason; }
    ) as Record<string, unknown> | null;
    if (!failure) trace.stage = "validation";
    if (raw && typeof raw === "object" && !Array.isArray(raw)) {
      trace.workerStage = workerStages.includes(String(raw.stage)) ? String(raw.stage) : "unknown";
      const category = (raw.failure as Record<string, unknown> | null)?.category;
      if (category !== undefined) trace.workerFailure = safe(category);
    }
    outcomes[command] = normalize(raw, [command]);
    delete trace.workerStage;
    delete trace.workerFailure;
  }
  return targetedMode ? { tokenValidation: "passed", detailMode: "targeted", commands: outcomes }
    : { tokenValidation: "passed", detailMode: detailShapeMode ? "property_diagnostic" : "base", commands: outcomes,
      relationships: { labelToPolicy: "unverified", dlpPolicyToRule: "unverified" } };
}

const PURVIEW_SOURCES: Readonly<Record<string, string>> = {
  "purview:sensitivity-labels": "Get-Label",
  "purview:label-publishing-policies": "Get-LabelPolicy",
  "purview:dlp-policies": "Get-DlpCompliancePolicy",
  "purview:dlp-rules": "Get-DlpComplianceRule",
};

export async function collectPurviewConfiguration(request: Request, token: string, selectedTenant: string,
  categories: string[], verified?: StageCOperator, signal = request.signal, refusals: Refusals = {}) {
  const { tenant, operator, operatorId } = approvedPurviewIdentity(request, token, selectedTenant, true, verified);
  if (!categories.length || new Set(categories).size !== categories.length
      || categories.some(category => !Object.hasOwn(PURVIEW_SOURCES, category))) {
    throw new ExchangeCollectionError(400, "Select supported Microsoft Purview categories.");
  }
  const results = [];
  let total = 0;
  for (const categoryId of categories) {
    const command = PURVIEW_SOURCES[categoryId];
    if (verified && refusals.compliance) {
      // Microsoft refused the Security & Compliance connection earlier in this request: it is not attempted again.
      results.push({ categoryId, command, capturedAt: new Date().toISOString(), status: refusals.compliance, records: [],
        invalidRecords: 0 });
      continue;
    }
    const isolated = (result: Record<string, unknown> | null) => {
      if (!verified || !isolateCompliance(result, signal, refusals)) return false;
      results.push({ categoryId, command, capturedAt: new Date().toISOString(), status: "retrieval_failed", records: [],
        invalidRecords: 0 });
      return true;
    };
    const probe = workerTimeoutProbe(signal);
    let failure: WorkerFailure | null = null;
    let raw: Record<string, unknown> | null;
    try {
      raw = await runPowerShell(token, tenant, operator, [], signal, purviewImportScript, command, undefined, true, false,
        true, false, false, report => { failure = report; probe.report(report); }) as Record<string, unknown> | null;
    } catch (cause) {
      if (workerNotStarted(cause) && isolated(null)) continue;
      throw cause;
    }
    if (!raw && probe.timedOut()) {
      logWorkerFacts("purview", raw, failure, command);
      if (isolated(raw)) continue;
      throw new ExchangeCollectionError(504, `Purview ${command} did not finish within the time limit.`, true);
    }
    const imports = raw?.imports as Record<string, unknown> | undefined;
    if (!raw || raw.connection !== "accepted" || raw.sessionIdentity !== "verified"
        || raw.cleanup !== "confirmed" || raw.stage !== "complete"
        || !imports || Object.keys(imports).length !== 1 || typeof imports[command] !== "boolean"
        || !["captured", "empty", "partial", "permission_denied", "retrieval_failed", "unavailable"].includes(String(raw.execution))
        || !Number.isInteger(raw.count) || Number(raw.count) < 0 || Number(raw.count) > 2000
        || !Number.isInteger(raw.invalidRecords) || Number(raw.invalidRecords) < 0
        || typeof raw.limitExceeded !== "boolean" || !Array.isArray(raw.records)
        || raw.records.length > Number(raw.count) || typeof raw.capturedAt !== "string") {
      // The worker returns only fixed status fields on failure. Keep the
      // classification useful without forwarding exception text or source data.
      logWorkerFacts("purview", raw, failure, command);
      // Stage C: a refused Security & Compliance connection with no session left is isolated to this category.
      const refusal = verified ? connectionRefusal(raw) : null;
      if (refusal) {
        refusals.compliance = refusal;
        results.push({ categoryId, command, capturedAt: new Date().toISOString(), status: refusal, records: [],
          invalidRecords: 0 });
        continue;
      }
      if (isolated(raw)) continue;
      const stage = ["runtime", "connect", "identity", "import", "read", "complete"]
        .includes(String(raw?.stage)) ? String(raw?.stage) : "unknown";
      const execution = ["not_attempted", "captured", "empty", "partial", "permission_denied",
        "retrieval_failed", "unavailable"].includes(String(raw?.execution))
        ? String(raw?.execution) : "unknown";
      const cleanup = ["not_required", "confirmed", "unconfirmed"].includes(String(raw?.cleanup))
        ? String(raw?.cleanup) : "unknown";
      throw new ExchangeCollectionError(502, `Purview ${command} could not provide a verified collection result `
        + `(stage: ${stage}; result: ${execution}; cleanup: ${cleanup}).`);
    }
    if (raw.limitExceeded) throw new ExchangeCollectionError(413, "Purview collection exceeds the 2,000-record limit.");
    if (!["captured", "empty"].includes(String(raw.execution))) logWorkerFacts("purview", raw, null, command);
    total += Number(raw.count);
    if (total > 2000) throw new ExchangeCollectionError(413, "Purview collection exceeds the 2,000-record limit.");
    results.push({ categoryId, command, capturedAt: raw.capturedAt, status: raw.execution,
      records: raw.records, invalidRecords: raw.invalidRecords });
  }
  const payload = { verifiedTenantId: tenant, verifiedOperatorId: operatorId,
    payload: { provenance: "live", results } };
  if (Buffer.byteLength(JSON.stringify(payload), "utf8") > MAX_EXCHANGE_BYTES) {
    throw new ExchangeCollectionError(413, "Purview collection exceeds the 7 MiB payload limit.");
  }
  return payload;
}

export async function readDefenderAuthorizationPilot(request: Request, token: string, reportTenant: string) {
  const { tenant, operator } = approvedDefenderIdentity(request, token, reportTenant);
  const commands: Record<string, unknown> = {};
  const digestKey = randomBytes(32).toString("base64");
  let policyDigests: string[] = [];
  let ruleDigests: string[] = [];
  for (const command of ["Get-HostedContentFilterPolicy", "Get-HostedContentFilterRule", "Get-DkimSigningConfig"]) {
    const result = (await runPowerShell(token, tenant, operator, [], request.signal, defenderPilotScript, command, digestKey)) as Record<string, unknown> | null;
    if (!result || !["not_attempted", "failed", "accepted"].includes(String(result.connection))
        || !["unverified", "verified", "mismatch"].includes(String(result.sessionIdentity))
        || !["not_required", "confirmed", "unconfirmed"].includes(String(result.cleanup))
        || !["runtime", "connect", "identity", "import", "read", "complete"].includes(String(result.stage))
        || !["not_attempted", "failed", "succeeded", "limit_exceeded"].includes(String(result.execution))
        || typeof result.imported !== "boolean" || !Number.isInteger(result.count) || Number(result.count) < 0
        || Number(result.count) > 2000 || !result.fields || typeof result.fields !== "object"
        || !Array.isArray(result.relationshipDigests)
        || result.relationshipDigests.some(value => typeof value !== "string" || !/^[A-Za-z0-9+/]{43}=$/.test(value))) {
      throw new ExchangeCollectionError(502, `The isolated import for ${command} returned invalid diagnostics.`);
    }
    const failure = result.failure as Record<string, unknown> | null;
    const safeText = (value: unknown) => typeof value === "string" && /^[A-Za-z]{1,60}$/.test(value) ? value : "unknown";
    const httpStatus = Number.isInteger(failure?.httpStatus) && Number(failure?.httpStatus) >= 100
      && Number(failure?.httpStatus) <= 599 ? Number(failure?.httpStatus) : null;
    commands[command] = {
      connection: result.connection, sessionIdentity: result.sessionIdentity,
      imported: result.imported, cleanup: result.cleanup, stage: result.stage,
      execution: result.execution, count: result.count, limitExceeded: result.limitExceeded,
      fields: result.fields, defaultCount: result.defaultCount, customCount: result.customCount,
      unknownDefaultCount: result.unknownDefaultCount,
      failure: failure ? {
        category: safeText(failure.category), exceptionType: safeText(failure.exceptionType),
        webStatus: safeText(failure.webStatus), httpStatus,
      } : null,
    };
    if (command === "Get-HostedContentFilterPolicy") policyDigests = result.relationshipDigests as string[];
    if (command === "Get-HostedContentFilterRule") ruleDigests = result.relationshipDigests as string[];
    if (result.cleanup === "unconfirmed") {
      throw new ExchangeCollectionError(502, `The isolated import for ${command} could not confirm session cleanup.`);
    }
    if (result.sessionIdentity === "mismatch" || (result.connection === "accepted" && result.sessionIdentity !== "verified")) {
      throw new ExchangeCollectionError(403, `The isolated import for ${command} could not verify the approved tenant session.`);
    }
  }
  const policies = new Set(policyDigests);
  const matched = ruleDigests.filter(value => policies.has(value)).length;
  return { commands, relationships: {
    matched, unmatchedRules: ruleDigests.length - matched,
    policiesWithoutRules: policyDigests.filter(value => !ruleDigests.includes(value)).length,
  } };
}

// Development-only structural read. Configuration records and relationship digests never leave this function.
export async function readDefenderStructurePilot(request: Request, token: string, reportTenant: string) {
  const { tenant, operator } = approvedDefenderIdentity(request, token, reportTenant);
  const commands: Record<string, unknown> = {};
  const digestKey = randomBytes(32).toString("base64");
  let policyDigests: string[] = [];
  let ruleDigests: string[] = [];
  const phase3gMode = process.env.DEFENDER_PHASE3G_PILOT_MODE;
  const phase3g = phase3gMode === "import" || phase3gMode === "read";
  const phase3hMode = process.env.DEFENDER_PHASE3H_PILOT_MODE;
  const phase3h = phase3hMode?.split(":");
  const phase3hSources: Readonly<Record<string, readonly string[]>> = {
    attachments: INITIAL_DEFENDER_COMMANDS["defender:safe-attachments"],
    links: INITIAL_DEFENDER_COMMANDS["defender:safe-links"],
    sender: ["Get-TenantAllowBlockListItems:Sender"],
    url: ["Get-TenantAllowBlockListItems:Url"],
    filehash: ["Get-TenantAllowBlockListItems:FileHash"],
    ip: ["Get-TenantAllowBlockListItems:IP"],
  };
  if (phase3hMode && (phase3g || !phase3h || phase3h.length !== 2
      || !(phase3h[0] in phase3hSources) || !["import", "read"].includes(phase3h[1]))) {
    throw new ExchangeCollectionError(503, "The local Defender pilot mode is invalid.");
  }
  const selectedCommands = phase3hMode && phase3h
    ? phase3hSources[phase3h[0]]
    : phase3g
      ? ["Get-AntiPhishPolicy", "Get-AntiPhishRule", "Get-MalwareFilterPolicy", "Get-MalwareFilterRule"]
      : ["Get-HostedConnectionFilterPolicy", "Get-HostedOutboundSpamFilterPolicy", "Get-HostedOutboundSpamFilterRule"];
  const importOnly = phase3hMode ? phase3h?.[1] === "import" : phase3gMode === "import";
  for (const command of selectedCommands) {
    const result = await runPowerShell(token, tenant, operator, [], request.signal,
      defenderPilotScript, command, digestKey, false, importOnly, !importOnly) as Record<string, unknown> | null;
    if (!result || !["not_attempted", "failed", "accepted"].includes(String(result.connection))
        || !["unverified", "verified", "mismatch"].includes(String(result.sessionIdentity))
        || !["not_required", "confirmed", "unconfirmed"].includes(String(result.cleanup))
        || !["runtime", "connect", "identity", "import", "read", "complete"].includes(String(result.stage))
        || !["not_attempted", "failed", "succeeded", "partial", "permission_denied", "limit_exceeded"].includes(String(result.execution))
        || typeof result.imported !== "boolean" || !Number.isInteger(result.count) || Number(result.count) < 0
        || Number(result.count) > 2000 || typeof result.limitExceeded !== "boolean"
        || !result.fields || typeof result.fields !== "object" || Array.isArray(result.fields)
        || "records" in result || !Array.isArray(result.relationshipDigests)
        || result.relationshipDigests.some(value => typeof value !== "string" || !/^[A-Za-z0-9+/]{43}=$/.test(value))) {
      throw new ExchangeCollectionError(502, `The isolated import for ${command} returned invalid diagnostics.`);
    }
    const failure = result.failure as Record<string, unknown> | null;
    const safeText = (value: unknown) => typeof value === "string" && /^[A-Za-z]{1,60}$/.test(value) ? value : "unknown";
    const httpStatus = Number.isInteger(failure?.httpStatus) && Number(failure?.httpStatus) >= 100
      && Number(failure?.httpStatus) <= 599 ? Number(failure?.httpStatus) : null;
    commands[command] = {
      connection: result.connection, sessionIdentity: result.sessionIdentity,
      imported: result.imported, cleanup: result.cleanup, stage: result.stage,
      execution: result.execution, count: result.count, limitExceeded: result.limitExceeded,
      fields: result.fields, defaultCount: result.defaultCount, customCount: result.customCount,
      unknownDefaultCount: result.unknownDefaultCount,
      failure: failure ? {
        category: safeText(failure.category), exceptionType: safeText(failure.exceptionType),
        webStatus: safeText(failure.webStatus), httpStatus,
      } : null,
    };
    if (command === "Get-HostedOutboundSpamFilterPolicy" || command === "Get-AntiPhishPolicy"
        || command === "Get-MalwareFilterPolicy" || command === "Get-SafeAttachmentPolicy"
        || command === "Get-SafeLinksPolicy") policyDigests = result.relationshipDigests as string[];
    if (command === "Get-HostedOutboundSpamFilterRule" || command === "Get-AntiPhishRule"
        || command === "Get-MalwareFilterRule" || command === "Get-SafeAttachmentRule"
        || command === "Get-SafeLinksRule") ruleDigests = result.relationshipDigests as string[];
    if (result.cleanup === "unconfirmed") {
      throw new ExchangeCollectionError(502, `The isolated import for ${command} could not confirm session cleanup.`);
    }
    if (result.sessionIdentity === "mismatch" || (result.connection === "accepted" && result.sessionIdentity !== "verified")) {
      throw new ExchangeCollectionError(403, `The isolated import for ${command} could not verify the approved tenant session.`);
    }
  }
  const policies = new Set(policyDigests);
  const matched = ruleDigests.filter(value => policies.has(value)).length;
  return { commands, relationships: {
    complete: selectedCommands.every(command =>
      (commands[command] as { execution: unknown }).execution === "succeeded"),
    policyKeysObserved: policyDigests.length, ruleReferencesObserved: ruleDigests.length,
    matched, unmatchedRules: ruleDigests.length - matched,
    policiesWithoutRules: policyDigests.filter(value => !ruleDigests.includes(value)).length,
  } };
}

const INITIAL_DEFENDER_COMMANDS = {
  "defender:anti-spam": ["Get-HostedContentFilterPolicy", "Get-HostedContentFilterRule"],
  "defender:dkim": ["Get-DkimSigningConfig"],
  "defender:connection-filter": ["Get-HostedConnectionFilterPolicy"],
  "defender:outbound-anti-spam": ["Get-HostedOutboundSpamFilterPolicy", "Get-HostedOutboundSpamFilterRule"],
  "defender:anti-phishing": ["Get-AntiPhishPolicy", "Get-AntiPhishRule"],
  "defender:anti-malware": ["Get-MalwareFilterPolicy", "Get-MalwareFilterRule"],
  "defender:safe-attachments": ["Get-SafeAttachmentPolicy", "Get-SafeAttachmentRule"],
  "defender:safe-links": ["Get-SafeLinksPolicy", "Get-SafeLinksRule"],
  "defender:tenant-allow-block-list": [
    "Get-TenantAllowBlockListItems:Sender", "Get-TenantAllowBlockListItems:Url",
    "Get-TenantAllowBlockListItems:FileHash", "Get-TenantAllowBlockListItems:IP"],
} as const;

const PHASE3H_CATEGORY_LABELS: Readonly<Record<string, string>> = {
  "defender:safe-attachments": "Safe Attachments",
  "defender:safe-links": "Safe Links",
  "defender:tenant-allow-block-list": "Tenant Allow/Block List",
};

export function requireApprovedPhase3hCategories(selected: readonly string[]) {
  const blocked = selected.filter(key => Object.hasOwn(PHASE3H_CATEGORY_LABELS, key));
  if (blocked.length && process.env.DEFENDER_PHASE3H_COLLECTION !== "1") {
    throw new ExchangeCollectionError(503,
      `Defender collection is awaiting approved local read-only acceptance for: ${blocked.map(key => PHASE3H_CATEGORY_LABELS[key]).join(", ")}.`);
  }
}

// ---- Access discovery for the selector (Stage C, owner-approved 2026-12-21) ----
// One process per verified connection reads which of the collectors' own commands Microsoft includes in the operator's
// Exchange Online session and then in the Security & Compliance session. No configuration command is ever run. The answer
// only greys the selector: Generate never reads it and Microsoft still authorizes every collection request.
const DISCOVERY_MARK = "# access-discovery";
const DISCOVERY_TIMEOUT_MS = 60_000;
const discoveryScript = (exchange: readonly string[], compliance: readonly string[]) => DISCOVERY_MARK + String.raw`
$ErrorActionPreference = 'Stop'
$WarningPreference = 'SilentlyContinue'
$ProgressPreference = 'SilentlyContinue'
$InformationPreference = 'SilentlyContinue'
[Console]::InputEncoding = [Text.Encoding]::UTF8
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$pilot = [Console]::In.ReadToEnd() | ConvertFrom-Json
` + /function Get-SafeFailure\(\$err\) \{[\s\S]*?\n\}\n/.exec(mailFlowScript)![0] + `
$exchangeCommands = @(${exchange.map(name => `'${name}'`).join(", ")})
$complianceCommands = @(${compliance.map(name => `'${name}'`).join(", ")})
` + String.raw`
$previousConnection = $null
# Nothing of any session may exist before a session starts or after it ends: no connection, no generated command module
# and none of the inspected commands. A later session can therefore only show its own commands and its own identity.
function Test-NoSession {
    if (@(Get-ConnectionInformation).Count -ne 0) { return $false }
    if (@(Get-Module -Name 'tmpEXO_*').Count -ne 0) { return $false }
    foreach ($name in $exchangeCommands + $complianceCommands) {
        if (Get-Command -Name $name -ListImported -ErrorAction SilentlyContinue) { return $false }
    }
    return $true
}
function Read-SessionCommands([bool]$compliance, [string[]]$wanted) {
    $entry = [ordered]@{ connection = 'not_attempted'; sessionIdentity = 'unverified'; cleanup = 'unconfirmed';
        stage = 'runtime'; complete = $false; commands = @(); failure = $null }
    try {
        if (-not (Test-NoSession)) { throw 'Unexpected existing session.' }
        $entry.stage = 'connect'
        $entry.connection = 'failed'
        if ($compliance) {
            Connect-IPPSSession -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName $wanted -ShowBanner:$false -EnableErrorReporting:$false -ErrorAction Stop | Out-Null
        } else {
            Connect-ExchangeOnline -AccessToken $pilot.token -UserPrincipalName $pilot.operator -CommandName $wanted -ShowBanner:$false -EnableErrorReporting:$false -ErrorAction Stop | Out-Null
        }
        $entry.connection = 'accepted'
        $entry.stage = 'identity'
        $connections = @(Get-ConnectionInformation)
        $id = if ($connections.Count -eq 1) { [string]$connections[0].ConnectionId } else { '' }
        if ($connections.Count -ne 1 -or $connections[0].State -ne 'Connected' -or $connections[0].TokenStatus -ne 'Active' -or
            $connections[0].IsEopSession -ne $compliance -or $connections[0].CertificateAuthentication -ne $false -or
            [string]$connections[0].TenantID -ne $pilot.tenant -or ($id -and $id -eq $script:previousConnection)) {
            $entry.sessionIdentity = 'mismatch'
        } else {
            $script:previousConnection = $id
            $entry.sessionIdentity = 'verified'
            $entry.stage = 'import'
            # The commands come only from the one module this session generated, never from another module or a leftover.
            $modules = @(Get-Module -Name 'tmpEXO_*')
            if ($modules.Count -eq 1) {
                $entry.commands = @($wanted | Where-Object { $modules[0].ExportedCommands.ContainsKey($_) })
                $entry.complete = $true
            }
            $entry.stage = 'complete'
        }
    } catch {
        $entry.failure = Get-SafeFailure $_
    } finally {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction Stop | Out-Null } catch {}
        try { if (Test-NoSession) { $entry.cleanup = 'confirmed' } } catch {}
    }
    return $entry
}
$result = [ordered]@{ module = $false; exchange = $null; compliance = $null }
try {
    Import-Module ExchangeOnlineManagement -RequiredVersion 3.11.1
    $result.module = $true
    $clean = $true
    if ($exchangeCommands.Count) {
        $result.exchange = Read-SessionCommands $false $exchangeCommands
        $clean = $result.exchange.cleanup -eq 'confirmed' -and $result.exchange.sessionIdentity -ne 'mismatch'
    }
    # The second session starts only after the first one is proven gone.
    if ($clean -and $complianceCommands.Count) { $result.compliance = Read-SessionCommands $true $complianceCommands }
} catch {} finally { $pilot = $null }
Write-Output ($result | ConvertTo-Json -Depth 6 -Compress)
`;

// Categories whose commands Microsoft documents for every organization with cloud mailboxes, so a command missing from a
// verified session is Microsoft's authorization answer. Safe Links and Safe Attachments need a licence, and the
// availability of Tenant Allow/Block List and of the individual Security & Compliance commands is not documented for every
// subscription: a missing command there is ambiguous and never greys the category.
const DEFENDER_IN_EVERY_TENANT = ["defender:anti-spam", "defender:dkim", "defender:connection-filter",
  "defender:outbound-anti-spam", "defender:anti-phishing", "defender:anti-malware"];

type DiscoveryPlan = { exchange: string[]; compliance: string[]; always: string[];
  sources: Record<string, { session: "exchange" | "compliance"; commands: readonly string[]; reliable: boolean }> };

// Built from the collectors' own command tables for the categories this server has enabled.
export function exchangeFamilyDiscoveryPlan(): DiscoveryPlan {
  const sources: DiscoveryPlan["sources"] = {};
  if (exchangeCollectionEnabled()) {
    sources[MAIL_FLOW] = { session: "exchange", commands: ["Get-TransportConfig", "Get-OrganizationConfig"], reliable: true };
    if (alertPolicyCollectionEnabled()) sources[ALERT_POLICIES] = { session: "compliance", commands: ["Get-ProtectionAlert"], reliable: false };
  }
  if (defenderCollectionEnabled()) for (const [category, commands] of Object.entries(INITIAL_DEFENDER_COMMANDS)) {
    if (Object.hasOwn(PHASE3H_CATEGORY_LABELS, category) && process.env.DEFENDER_PHASE3H_COLLECTION !== "1") continue;
    sources[category] = { session: "exchange", commands: [...new Set(commands.map(command => command.split(":")[0]))],
      reliable: DEFENDER_IN_EVERY_TENANT.includes(category) };
  }
  if (purviewCollectionEnabled()) for (const [category, command] of Object.entries(PURVIEW_SOURCES)) {
    sources[category] = { session: "compliance", commands: [command], reliable: false };
  }
  const commandsOf = (session: string) => [...new Set(Object.values(sources).filter(source => source.session === session)
    .flatMap(source => [...source.commands]))];
  const exchange = commandsOf("exchange");
  return { sources, compliance: commandsOf("compliance"),
    // The group commands only show that the session returned a usable command list; Groups itself is never greyed here.
    exchange: exchange.length ? [...exchange, ...GROUP_COMMANDS] : [],
    // How much of these inventories the operator can see is known only from the read, so they always stay selectable.
    always: exchangeCollectionEnabled() ? [MAILBOXES, GROUPS] : [] };
}

export function unverifiedExchangeFamilyAccess(plan = exchangeFamilyDiscoveryPlan()): Record<string, string> {
  return Object.fromEntries([...Object.keys(plan.sources), ...plan.always].map(category => [category, "unverified"]));
}

// Fail-closed first: an identity or tenant mismatch, a rejected token, an unconfirmed cleanup or an unreadable result makes
// the whole Exchange family "unverified" (not selectable for this connection), never "unknown". Only then is a refused
// connection or a missing command read as Microsoft's answer, and anything ambiguous leaves the category out (unknown).
// On the hosted site a broken Security & Compliance session closes only Purview and Alert Policies: Microsoft does not support
// it on Linux, and the Exchange Online session was already verified and closed. Another tenant there still closes everything.
export function classifyExchangeFamilyAccess(raw: unknown, plan: DiscoveryPlan): Record<string, string> {
  const result = record(raw);
  if (result.module === false && !result.exchange && !result.compliance) return {}; // Nothing connected.
  if (result.module !== true) return unverifiedExchangeFamilyAccess(plan);
  const verdicts: Partial<Record<string, "refused" | "unknown" | "unverified" | string[]>> = {};
  for (const name of ["exchange", "compliance"] as const) {
    if (!plan[name].length) continue;
    const session = record(result[name]);
    const failure = record(session.failure);
    const origin = Array.isArray(failure.origin) ? String(failure.origin[0] ?? "") : "";
    const own = name === "compliance" && m365Runtime() === "hosted" && session.sessionIdentity !== "mismatch" && session.stage !== "identity";
    if (session.cleanup !== "confirmed" || failure.httpStatus === 401
        || (Array.isArray(failure.aadstsCodes) && failure.aadstsCodes.length > 0)
        || origin.endsWith(".CheckResponseHeadersAndGetNewTokenIfNeeded")) {
      if (!own) return unverifiedExchangeFamilyAccess(plan);
      verdicts[name] = "unverified";
      continue;
    }
    if (session.connection === "accepted" && session.sessionIdentity === "verified" && session.stage === "complete") {
      const exposed = Array.isArray(session.commands) ? session.commands.filter(command => plan[name].includes(command)) as string[] : [];
      // Without one inspected command in the session's own module the list proves nothing.
      verdicts[name] = session.complete === true && exposed.length ? exposed : "unknown";
    } else if (session.connection === "failed" && session.sessionIdentity === "unverified" && session.stage === "connect") {
      // A failure that names a local folder is a file-system problem, whatever its category says.
      const local = failure.httpStatus !== 403 && !["none", "unnamed"].includes(String(failure.pathScope));
      verdicts[name] = !local && connectionRefusal(session) === "permission_denied" ? "refused" : "unknown";
    } else if (own) verdicts[name] = "unverified";
    else return unverifiedExchangeFamilyAccess(plan);
  }
  return Object.fromEntries(Object.entries(plan.sources).filter(([, { session, commands, reliable }]) => {
    const verdict = verdicts[session];
    return verdict === "refused" || verdict === "unverified"
      || (reliable && Array.isArray(verdict) && !commands.some(command => verdict.includes(command)));
  }).map(([category, { session }]) => [category, verdicts[session] === "unverified" ? "unverified" : "denied"]));
}

// The existing collection gates, unchanged, for every enabled service: same origin, approved tenant, the selected account
// and the delegated Exchange token of the operator verified for this connection.
export function approvedDiscoveryIdentity(request: Request, token: string, reportTenant: string, verified: StageCOperator) {
  requireLocalExchange(request);
  const services = { exchange: exchangeCollectionEnabled(), defender: defenderCollectionEnabled(), purview: purviewCollectionEnabled() };
  requireExchangeFamilyIdentity(request, token, reportTenant, services, verified);
  return { tenant: verified.tenant, operator: verified.upn };
}

// Never rejects: an unexpected failure is fail-closed for the selector. A timeout leaves access unknown only when the
// worker process is confirmed to have ended, which removes its sessions, tokens and command modules with it.
export async function discoverExchangeFamilyAccess(token: string, identity: { tenant: string; operator: string },
  signal: AbortSignal): Promise<Record<string, string>> {
  const plan = exchangeFamilyDiscoveryPlan();
  if (!plan.exchange.length && !plan.compliance.length) return {};
  const started = Date.now();
  let failure: (WorkerFailure & { exited?: boolean }) | null = null;
  let raw: unknown = null;
  try {
    raw = await runPowerShell(token, identity.tenant, identity.operator, [], signal, discoveryScript(plan.exchange, plan.compliance),
      undefined, undefined, false, false, false, false, false, value => { failure = value; }, DISCOVERY_TIMEOUT_MS);
  } catch { /* A worker that never started is reported through the failure above. */ }
  const ended = failure as (WorkerFailure & { exited?: boolean }) | null;
  const nothingRan = ended?.stage === "worker_launch" || (ended?.reason === "timeout_or_terminated" && ended.exited === true && !signal.aborted);
  const statuses = raw ? classifyExchangeFamilyAccess(raw, plan) : nothingRan ? {} : unverifiedExchangeFamilyAccess(plan);
  const session = (value: unknown) => value ? { ...workerFacts(record(value)), commands: Array.isArray(record(value).commands)
    ? (record(value).commands as unknown[]).filter(name => [...plan.exchange, ...plan.compliance].includes(String(name))) : [] } : null;
  globalThis.console?.warn?.(`[exchange-access] ${JSON.stringify({ seconds: Math.round((Date.now() - started) / 1000),
    worker: ended && { stage: ended.stage, reason: ended.reason, exited: ended.exited === true }, statuses,
    exchange: session(record(raw).exchange), compliance: session(record(raw).compliance) })}`);
  return statuses;
}

// Internal Phase 3C boundary. A future server-side task may pass this payload to
// validate_initial_defender_collection; this function is not a browser route.
export async function collectInitialDefenderConfiguration(
  request: NextRequest, token: string, reportTenant: string, selected: string[], verified?: StageCOperator, signal = request.signal,
  refusals: Refusals = {},
) {
  const secret = process.env.NEXTAUTH_SECRET;
  let owner: string | undefined;
  try {
    owner = secret ? (await getToken({ req: request, secret }))?.sub : undefined;
  } catch {
    throw new ExchangeCollectionError(502, "Defender collection stopped while checking the application session.");
  }
  if (!owner) {
    throw new ExchangeCollectionError(401, "Sign in to Document Generator first.");
  }
  let identity: ReturnType<typeof approvedDefenderIdentity>;
  try {
    identity = approvedDefenderIdentity(request, token, reportTenant, true, verified);
  } catch (cause) {
    if (cause instanceof ExchangeCollectionError) throw cause;
    throw new ExchangeCollectionError(502, "Defender collection stopped while checking the selected identity.");
  }
  const { tenant, operator, operatorId } = identity;
  if (!Array.isArray(selected) || selected.length === 0 || selected.length > 9
      || new Set(selected).size !== selected.length
      || selected.some(key => !(key in INITIAL_DEFENDER_COMMANDS))) {
    throw new ExchangeCollectionError(400, "Select approved Defender collection categories.");
  }
  // New Phase 3H sources require a separately approved local read pilot.
  requireApprovedPhase3hCategories(selected);
  const digestKey = randomBytes(32).toString("base64");
  const results: Record<string, unknown>[] = [];
  let recordCount = 0;
  for (const categoryId of selected) {
    for (const command of INITIAL_DEFENDER_COMMANDS[categoryId as keyof typeof INITIAL_DEFENDER_COMMANDS]) {
      if (verified && refusals.exchange) {
        // Microsoft refused the Exchange Online connection earlier in this request: it is not attempted again.
        results.push({ categoryId, command, capturedAt: new Date().toISOString(), status: refusals.exchange, records: [] });
        continue;
      }
      const prepared = categoryId === "defender:connection-filter" || categoryId === "defender:outbound-anti-spam"
        || categoryId === "defender:anti-phishing" || categoryId === "defender:anti-malware"
        || categoryId === "defender:safe-attachments" || categoryId === "defender:safe-links"
        || categoryId === "defender:tenant-allow-block-list";
      let raw: Record<string, unknown> | null;
      const probe = workerTimeoutProbe(signal);
      try {
        raw = await runPowerShell(token, tenant, operator, [], signal,
          defenderPilotScript, command, digestKey, true, false, prepared, false, false, probe.report) as Record<string, unknown> | null;
      } catch (cause) {
        if (cause instanceof ExchangeCollectionError) throw cause;
        const failure = cause && typeof cause === "object" ? cause as { name?: unknown; code?: unknown } : null;
        const name = failure?.name === "AbortError" ? "abort" : failure?.name === "TypeError" ? "type" :
          failure?.name === "Error" ? "error" : "other";
        const code = ["ABORT_ERR", "ENOENT", "EACCES", "ERR_INVALID_ARG_TYPE", "ERR_CHILD_PROCESS_STDIO_MAXBUFFER"]
          .includes(String(failure?.code)) ? String(failure?.code) : "other";
        throw new ExchangeCollectionError(502, `Defender ${command} could not start the collector (${name}/${code}; request ${signal.aborted ? "aborted" : "active"}).`);
      }
      if (!raw && probe.timedOut()) {
        throw new ExchangeCollectionError(504, `Defender ${command} did not finish within the time limit.`, true);
      }
      if (!raw || raw.cleanup !== "confirmed" || raw.sessionIdentity === "mismatch"
          || typeof raw.imported !== "boolean"
          || !["succeeded", "partial", "permission_denied", "failed", "not_attempted", "limit_exceeded"].includes(String(raw.execution))) {
        logWorkerFacts("defender", raw);
        throw new ExchangeCollectionError(502, `Defender ${command} could not verify the delegated session or cleanup.`);
      }
      if (raw.connection === "failed" && raw.sessionIdentity === "unverified") {
        logWorkerFacts("defender", raw);
        const refusal = connectionRefusal(raw) ?? "retrieval_failed";
        if (verified) refusals.exchange = refusal;
        results.push({ categoryId, command, capturedAt: new Date().toISOString(), status: refusal, records: [] });
        continue;
      }
      if (raw.connection !== "accepted" || raw.sessionIdentity !== "verified") {
        throw new ExchangeCollectionError(403, `Defender ${command} could not verify the delegated tenant session.`);
      }
      if (raw.limitExceeded || raw.execution === "limit_exceeded") {
        throw new ExchangeCollectionError(413, `Defender ${command} exceeds the 2,000-record limit.`);
      }
      const records = raw.records;
      if (raw.imported && !Array.isArray(records)) {
        throw new ExchangeCollectionError(502, `Defender ${command} returned an invalid result.`);
      }
      const safeRecords = Array.isArray(records) ? records : [];
      recordCount += safeRecords.length;
      if (recordCount > 2000 || Buffer.byteLength(JSON.stringify(safeRecords)) > MAX_EXCHANGE_BYTES) {
        throw new ExchangeCollectionError(413, `Defender ${command} exceeds the collection limit.`);
      }
      const status = !raw.imported ? "unavailable" : raw.execution === "succeeded"
        ? (safeRecords.length ? "captured" : "empty")
        : raw.execution === "partial" ? "partial"
        : raw.execution === "permission_denied" ? "permission_denied" : "retrieval_failed";
      results.push({ categoryId, command,
        capturedAt: typeof raw.capturedAt === "string" ? raw.capturedAt : new Date().toISOString(),
        status, records: safeRecords });
    }
  }
  const payload = { serviceId: "defender", results };
  if (Buffer.byteLength(JSON.stringify(payload)) > MAX_EXCHANGE_BYTES) {
    throw new ExchangeCollectionError(413, "Defender collection exceeds the 7 MiB payload limit.");
  }
  return { verifiedTenantId: tenant, verifiedOperatorId: operatorId, payload };
}

function approvedExchangeIdentity(request: Request, token: string, reportTenant: string, verified?: StageCOperator) {
  requireLocalExchange(request);
  if (!exchangeCollectionEnabled()) {
    throw new ExchangeCollectionError(404, "Exchange Online collection is unavailable in this runtime.");
  }
  const { tenant, operator, operatorId } = approvedAccount(verified);
  const clientId = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (!tenant || !GUID.test(tenant) || !operator || !/^[^\s@]+@[^\s@]+$/.test(operator)
      || !operatorId || !GUID.test(operatorId) || !clientId || !GUID.test(clientId)) {
    throw new ExchangeCollectionError(503, "Exchange collection is not configured on this server: the tenant, the operator or the application ID is missing.");
  }
  if (!matchesGuid(request.headers.get("x-exchange-selected-tenant"), tenant)
      || !matchesGuid(request.headers.get("x-exchange-selected-operator"), operatorId)
      || !matchesGuid(reportTenant, tenant)) {
    throw new ExchangeCollectionError(403, "The selected account or tenant does not match the approved account and client tenant.");
  }

  if (!token || token.length > MAX_TOKEN_BYTES) {
    throw new ExchangeCollectionError(400, "Invalid Exchange token request.");
  }
  if (!matchesExchangeClaims(token, tenant, operatorId, clientId)) {
    throw new ExchangeCollectionError(403, "The Exchange token could not be bound to the approved delegated account.");
  }
  return { tenant, operator, operatorId };
}

export async function readExchangeConfiguration(request: Request, token: string, reportTenant: string, categories: ExchangeCategory[], verified?: StageCOperator, signal = request.signal,
  refusals: Refusals = {}) {
  const { tenant, operator, operatorId } = approvedExchangeIdentity(request, token, reportTenant, verified);
  const alerts = categories.includes(ALERT_POLICIES);
  if (alerts && !alertPolicyCollectionEnabled()) {
    throw new ExchangeCollectionError(503, "Alert Policies collection is not enabled on this server.");
  }
  const onlineCategories = categories.filter(key => key !== ALERT_POLICIES);
  const collection: Record<string, unknown> = !onlineCategories.length ? { tenant, operatorId, sources: {} }
    : verified && refusals.exchange ? refusedExchangeOnline(onlineCategories, tenant, operatorId, refusals.exchange === "permission_denied" ? "permission_denied" : "failed")
    : await readExchangeOnline(signal, token, tenant, operator, operatorId, onlineCategories, Boolean(verified), refusals);
  if (alerts) {
    // Separate Security & Compliance session in its own process, with the same token and identity checks.
    const policies = verified && refusals.compliance ? refusedAlertPolicies(refusals.compliance)
      : await readAlertPolicies(token, tenant, operator, signal, Boolean(verified), refusals);
    collection.alertPolicies = policies.state;
    collection.sources = { ...collection.sources as Record<string, unknown>, "Get-ProtectionAlert": policies.source };
  }
  globalThis.console?.warn?.(`[exchange-collect] ${JSON.stringify(exchangeReadCounts(collection))}`);
  if (Buffer.byteLength(JSON.stringify(collection)) > MAX_EXCHANGE_BYTES) {
    const label = categories.includes(GROUPS) ? "Exchange Online collection including Groups"
      : alerts && !categories.includes(MAILBOXES) ? "Alert Policies collection" : "All Mailboxes collection";
    throw new ExchangeCollectionError(413, `${label} exceeds the 7 MiB Exchange export payload limit.`);
  }
  return collection;
}

const ALERT_STATES: Record<string, ReadState> = {
  captured: "ok", empty: "empty", partial: "partial", permission_denied: "permission_denied",
  unavailable: "unavailable", retrieval_failed: "failed",
};

function refusedAlertPolicies(refusal: "permission_denied" | "retrieval_failed") {
  return { state: ALERT_STATES[refusal], source: { capturedAt: new Date().toISOString(), records: [], policiesRead: 0,
    excluded: { otherCategory: 0, disabled: 0, unclassified: 0 } } };
}

async function readAlertPolicies(token: string, tenant: string, operator: string, signal: AbortSignal, stageC = false,
  refusals: Refusals = {}) {
  const isolated = (result: Record<string, unknown> | null) => stageC && isolateCompliance(result, signal, refusals);
  const probe = workerTimeoutProbe(signal);
  let failure: WorkerFailure | null = null;
  let raw: Record<string, unknown> | null;
  try {
    raw = await runPowerShell(token, tenant, operator, [], signal, ALERT_POLICY_DIAGNOSTIC_SCRIPT,
      "Get-ProtectionAlert", undefined, true, false, true, false, false, report => { failure = report; probe.report(report); }) as Record<string, unknown> | null;
  } catch (cause) {
    if (workerNotStarted(cause) && isolated(null)) return refusedAlertPolicies("retrieval_failed");
    throw cause;
  }
  if (!raw && probe.timedOut()) {
    logWorkerFacts("alert-policies", raw, failure);
    if (isolated(raw)) return refusedAlertPolicies("retrieval_failed");
    throw new ExchangeCollectionError(504, "Alert Policies did not finish within the time limit.", true);
  }
  if (!raw || raw.connection !== "accepted" || raw.sessionIdentity !== "verified" || raw.cleanup !== "confirmed") {
    logWorkerFacts("alert-policies", raw, failure);
    // Stage C: the Security & Compliance connection was refused and no session remains. Alert Policies is excluded for
    // this operator and the other selected categories are still collected.
    const refusal = stageC ? connectionRefusal(raw) : null;
    if (refusal) {
      refusals.compliance = refusal;
      return refusedAlertPolicies(refusal);
    }
    if (isolated(raw)) return refusedAlertPolicies("retrieval_failed");
    throw new ExchangeCollectionError(502, "Alert Policies could not confirm the delegated Security & Compliance session and its cleanup. No report was created.");
  }
  if (raw.limitExceeded === true) {
    throw new ExchangeCollectionError(413, "Alert Policies exceeds the export limit of 2,000 records across Exchange Online.");
  }
  const excluded = record(raw.excluded);
  const state = ALERT_STATES[String(raw.execution)];
  if (!state || raw.stage !== "complete" || !Array.isArray(raw.records) || count(raw.count) === null
      || typeof raw.capturedAt !== "string" || ["otherCategory", "disabled", "unclassified"].some(key => count(excluded[key]) === null)) {
    logWorkerFacts("alert-policies", raw);
    if (isolated(raw)) return refusedAlertPolicies("retrieval_failed");
    throw new ExchangeCollectionError(502, "Alert Policies did not return valid collection coverage.");
  }
  if (!["ok", "empty"].includes(state)) logWorkerFacts("alert-policies", raw);
  return { state, source: { capturedAt: raw.capturedAt, records: raw.records, policiesRead: raw.count,
    excluded: { otherCategory: excluded.otherCategory, disabled: excluded.disabled, unclassified: excluded.unclassified } } };
}

function refusedExchangeOnline(categories: ExchangeCategory[], tenant: string, operatorId: string, state: ReadState) {
  const capturedAt = new Date().toISOString();
  const sources: Record<string, unknown> = {};
  if (categories.includes(MAIL_FLOW)) for (const command of ["Get-TransportConfig", "Get-OrganizationConfig"]) {
    sources[command] = { capturedAt, properties: null };
  }
  if (categories.includes(MAILBOXES)) sources["Get-EXOMailbox"] = { capturedAt, records: [] };
  if (categories.includes(GROUPS)) for (const command of GROUP_COMMANDS) sources[command] = { capturedAt, records: [] };
  return { tenant, operatorId, sources,
    ...(categories.includes(MAIL_FLOW) && { transport: state, organization: state }),
    ...(categories.includes(MAILBOXES) && { mailboxes: state }),
    ...(categories.includes(GROUPS) && { groups: Object.fromEntries(GROUP_COMMANDS.map(command => [command, state])) }),
  };
}

async function readExchangeOnline(signal: AbortSignal, token: string, tenant: string, operator: string, operatorId: string,
  categories: ExchangeCategory[], stageC = false, refusals: Refusals = {}) {
  const probe = workerTimeoutProbe(signal);
  let failure: WorkerFailure | null = null;
  const result = await runPowerShell(token, tenant, operator, categories, signal, mailFlowScript, undefined,
    undefined, false, false, false, false, false, report => { failure = report; probe.report(report); }) as Record<string, unknown> | null;
  if (!result && probe.timedOut()) {
    throw new ExchangeCollectionError(504, "Exchange Online did not finish within the time limit.", true);
  }
  if (!result || result.accepted !== true || result.tenantMatch !== true || result.stage !== "reads" || result.disconnected !== true) {
    logWorkerFacts("exchange-online", result, failure);
    const refusal = stageC ? connectionRefusal(result) : null;
    if (refusal) {
      refusals.exchange = refusal;
      return refusedExchangeOnline(categories, tenant, operatorId, refusal === "permission_denied" ? "permission_denied" : "failed");
    }
  }
  if (!result || !["runtime", "connect", "identity", "reads"].includes(result.stage as string)
      || !READ_STATES.includes(result.transport as ReadState) || !READ_STATES.includes(result.organization as ReadState)) {
    throw new ExchangeCollectionError(502, "The PowerShell collector failed or timed out.");
  }
  if (result.accepted !== true || result.tenantMatch !== true || result.stage !== "reads" || result.disconnected !== true) {
    throw new ExchangeCollectionError(502, "Exchange collection could not confirm the delegated session and its cleanup. No report was created.");
  }
  if (categories.includes(MAILBOXES)) {
    if (!READ_STATES.includes(result.mailboxes as ReadState)) {
      throw new ExchangeCollectionError(502, "All Mailboxes did not return valid collection coverage.");
    }
    if (result.mailboxes === "limit_exceeded") {
      throw new ExchangeCollectionError(413, "All Mailboxes exceeds the export limit of 2,000 records across Exchange Online.");
    }
  }
  const groupStates = result.groups as Record<string, ReadState> | null;
  if (categories.includes(GROUPS)) {
    if (!groupStates || Object.keys(groupStates).length !== GROUP_COMMANDS.length
        || GROUP_COMMANDS.some(command => !READ_STATES.includes(groupStates[command]) || groupStates[command] === "skipped")) {
      throw new ExchangeCollectionError(502, "Groups did not return valid per-command collection coverage.");
    }
    if (GROUP_COMMANDS.some(command => groupStates[command] === "limit_exceeded")) {
      throw new ExchangeCollectionError(413, "Groups exceeds the export limit of 2,000 records across Exchange Online.");
    }
  }
  return { tenant, operatorId, sources: result.reads,
    ...(categories.includes(MAIL_FLOW) && { transport: result.transport, organization: result.organization }),
    ...(categories.includes(MAILBOXES) && { mailboxes: result.mailboxes }),
    ...(categories.includes(GROUPS) && { groups: groupStates }),
  };
}
