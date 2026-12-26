"""SharePoint/OneDrive validation and reporting: offline fixtures, and the server-verified live collection handed over by
the authenticated Next.js proxy (2026-12-16). No tenant I/O here."""

from collections import Counter
from dataclasses import dataclass
from datetime import datetime, timezone
import json
import re
from urllib.parse import urlsplit
from uuid import UUID

from m365_final_config_agents import CollectionSource, ReportCategory, ReportParagraph, ReportTable, ServiceSection


MAX_SITES = 2000
MAX_BYTES = 7 * 1024 * 1024
CATEGORIES = {
    "sharepoint:active-sites": "Active Sites",
    "sharepoint:deleted-sites": "Deleted Sites",
    "sharepoint:sharing": "Sharing Policies",
    "sharepoint:access-control": "Access Control Settings",
}
SOURCES = {
    "sharepoint:active-sites": ("Get-SPOSite",),
    "sharepoint:deleted-sites": ("Get-SPODeletedSite",),
    "sharepoint:sharing": ("Get-SPOTenant", "Get-SPOSite"),
    "sharepoint:access-control": ("Get-SPOTenant", "Get-SPOBrowserIdleSignOut"),
}
# Live collection (PnP.PowerShell 3.5.0, fixed read-only commands; see nextjs-frontend/app/api/m365/sharepoint/collector.ts).
# Each command runs once; Get-PnPTenant and Get-PnPTenantSite serve two categories each.
LIVE_SOURCES = {
    "sharepoint:active-sites": ("Get-PnPTenantSite",),
    "sharepoint:deleted-sites": ("Get-PnPTenantDeletedSite",),
    "sharepoint:sharing": ("Get-PnPTenant", "Get-PnPTenantSite"),
    "sharepoint:access-control": ("Get-PnPTenant", "Get-PnPBrowserIdleSignout"),
}
COMMAND_ROLES = {
    "Get-SPOSite": "site", "Get-SPODeletedSite": "deleted", "Get-SPOTenant": "tenant", "Get-SPOBrowserIdleSignOut": "idle",
    "Get-PnPTenantSite": "site", "Get-PnPTenantDeletedSite": "deleted", "Get-PnPTenant": "tenant",
    "Get-PnPBrowserIdleSignout": "idle",
}
LIVE_AUTHENTICATION = "on-behalf-of"
STATUS = {"captured", "empty", "partial", "permission_denied", "unsupported", "retrieval_failed"}
# The worker reports a cut-off inventory as truncated; "partial" is derived here, never accepted from the worker.
LIVE_STATUS = STATUS - {"partial"}
SITE_FIELDS = {"Url": str, "Title": str, "Template": str, "LockState": str,
               "Owner": str, "StorageUsageCurrent": int, "StorageQuota": int,
               "InformationBarriersMode": str, "SharingCapability": str,
               "SensitivityLabel": str, "ConditionalAccessPolicy": str}
DELETED_FIELDS = {"Url": str, "Title": str, "Template": str, "DeletionTime": str}
TENANT_FIELDS = {"SharingCapability": str, "OneDriveSharingCapability": str,
                 "DefaultSharingLinkType": str, "DefaultLinkPermission": str,
                 "ConditionalAccessPolicy": str, "IPAddressEnforcement": bool,
                 "IPAddressAllowList": str, "LegacyAuthProtocolsEnabled": bool}
IDLE_FIELDS = {"Enabled": bool, "WarnAfter": str, "SignOutAfter": str}
ROLE_FIELDS = {"site": SITE_FIELDS, "deleted": DELETED_FIELDS, "tenant": TENANT_FIELDS, "idle": IDLE_FIELDS}
# Live projection (collector.ts FIELD_TYPES), checked against the installed PnP.PowerShell 3.5.0 SPOSite, SPOTenant and
# SPODeletedSite models (2026-12-16). Guids arrive as text; a list (such as security group IDs) arrives only as its
# number of entries.
LIVE_SITE_FIELDS = {"Url": str, "Title": str, "Template": str, "Owner": str, "OwnerName": str, "OwnerEmail": str,
                    "OwnerLoginName": str,
                    "StorageUsageCurrent": int, "StorageQuota": int, "InformationBarrierMode": str,
                    "IsTeamsConnected": bool, "IsTeamsChannelConnected": bool, "GroupId": str, "RelatedGroupId": str,
                    "HubSiteId": str, "SiteId": str, "SharingCapability": str, "SensitivityLabel": str,
                    "ConditionalAccessPolicy": str, "LastContentModifiedDate": str}
LIVE_DELETED_FIELDS = {"Url": str, "DeletionTime": str}
LIVE_TENANT_FIELDS = {"SharingCapability": str, "CoreSharingCapability": str, "OneDriveSharingCapability": str,
                      "DefaultSharingLinkType": str, "DefaultLinkPermission": str,
                      "CoreDefaultShareLinkScope": str, "CoreDefaultShareLinkRole": str,
                      "OneDriveDefaultShareLinkScope": str, "OneDriveDefaultShareLinkRole": str,
                      "SharingDomainRestrictionMode": str, "SharingAllowedDomainList": str,
                      "SharingBlockedDomainList": str, "WhoCanShareAnonymousAllowList": int,
                      "WhoCanShareAuthenticatedGuestAllowList": int, "PreventExternalUsersFromResharing": bool,
                      "ExternalUserExpirationRequired": bool, "ExternalUserExpireInDays": int,
                      "EmailAttestationRequired": bool, "EmailAttestationReAuthDays": int,
                      "DisplayNamesOfFileViewers": bool, "DisplayNamesOfFileViewersInSpo": bool,
                      "ConditionalAccessPolicy": str, "IPAddressEnforcement": bool, "IPAddressAllowList": str,
                      "LegacyAuthProtocolsEnabled": bool, "AllowSelectSGsInODBListInTenant": int}
LIVE_ROLE_FIELDS = {"site": LIVE_SITE_FIELDS, "deleted": LIVE_DELETED_FIELDS, "tenant": LIVE_TENANT_FIELDS,
                    "idle": IDLE_FIELDS}
DATE_FIELDS = frozenset({"DeletionTime", "LastContentModifiedDate"})
GUID_FIELDS = frozenset({"GroupId", "RelatedGroupId", "HubSiteId", "SiteId"})
COUNT_FIELDS = frozenset({"WhoCanShareAnonymousAllowList", "WhoCanShareAuthenticatedGuestAllowList",
                          "AllowSelectSGsInODBListInTenant"})
DAY_FIELDS = frozenset({"ExternalUserExpireInDays", "EmailAttestationReAuthDays"})
# Per-site values that a listing without -Detailed can return as defaults: kept only from a detailed listing.
DETAIL_ONLY = ("SharingCapability", "ConditionalAccessPolicy", "SensitivityLabel", "InformationBarrierMode",
               "IsTeamsConnected", "IsTeamsChannelConnected", "GroupId", "RelatedGroupId", "HubSiteId", "OwnerName",
               "OwnerEmail", "OwnerLoginName")
ENUM_PREFIX = "Microsoft.Online.SharePoint.TenantManagement."
SHARING_ENUM_PREFIX = "Microsoft.SharePoint.Client.Sharing."
# The .NET type of each enum-valued property.
ENUM_TYPES = {
    "SharingCapability": ENUM_PREFIX + "SharingCapabilities",
    "CoreSharingCapability": ENUM_PREFIX + "SharingCapabilities",
    "OneDriveSharingCapability": ENUM_PREFIX + "SharingCapabilities",
    "DefaultSharingLinkType": ENUM_PREFIX + "SharingLinkType",
    "DefaultLinkPermission": ENUM_PREFIX + "SharingPermissionType",
    "ConditionalAccessPolicy": ENUM_PREFIX + "SPOConditionalAccessPolicyType",
    "SharingDomainRestrictionMode": ENUM_PREFIX + "SharingDomainRestrictionModes",
    "CoreDefaultShareLinkScope": SHARING_ENUM_PREFIX + "SharingScope",
    "OneDriveDefaultShareLinkScope": SHARING_ENUM_PREFIX + "SharingScope",
    "CoreDefaultShareLinkRole": SHARING_ENUM_PREFIX + "Role",
    "OneDriveDefaultShareLinkRole": SHARING_ENUM_PREFIX + "Role",
}
TIMESPAN = re.compile(r"^-?(?:\d+\.)?\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?$")
ENUM_MEMBER = re.compile(r"^[A-Za-z][A-Za-z0-9_]{0,127}$")
FIELD_LABELS = {
    "Url": "Site URL", "Title": "Site title", "Template": "Site template",
    "LockState": "Lock state", "StorageUsageCurrent": "Storage used (source units)",
    "Owner": "Primary owner (source value)", "StorageQuota": "Storage quota (source units)",
    "InformationBarriersMode": "Information barriers mode",
    "SensitivityLabel": "Site sensitivity label (source value)",
    "SharingCapability": "SharePoint/site sharing level",
    "OneDriveSharingCapability": "OneDrive sharing level",
    "DefaultSharingLinkType": "Default sharing link type",
    "DefaultLinkPermission": "Default link permission",
    "ConditionalAccessPolicy": "Unmanaged-device access policy",
    "IPAddressEnforcement": "Network location enforcement",
    "IPAddressAllowList": "Allowed IP ranges", "LegacyAuthProtocolsEnabled": "Legacy authentication protocols",
    "Enabled": "Idle sign-out enabled", "WarnAfter": "Warn after",
    "SignOutAfter": "Sign out after", "DeletionTime": "Deleted at",
}
ACCESS_HEADINGS = (
    "Unmanaged Device", "Idle Session Timeout", "Network Location",
    "Apps That Don't Use Modern Authentication", "OneDrive Access Restriction",
)
SHARING_DESCRIPTIONS = {
    "Disabled": "External sharing disabled",
    "ExistingExternalUserSharingOnly": "Existing guests only",
    "ExternalUserSharingOnly": "New and existing guests; anonymous links disabled",
    "ExternalUserAndGuestSharing": "External users and anonymous guest links allowed",
}
# Client-facing wording for the live document (presentation guideline, 2026-12-13): no collection terms in the
# document; the technical explanations stay in the internal collection source and source notes (Appendix A was
# removed on 2026-12-16, owner decision).
LIVE_INTRODUCTIONS = {
    "sharepoint:active-sites": "The following tables list the active SharePoint sites.",
    "sharepoint:deleted-sites": "The following table lists the SharePoint sites in the deleted sites list.",
    "sharepoint:sharing": ("The following tables describe the organization-wide sharing settings for SharePoint and "
                           "OneDrive, and the sharing setting of each site."),
    "sharepoint:access-control": "The following tables describe the SharePoint and OneDrive access control settings.",
}


def _live_introduction(category, results):
    """The active site inventory is always an embedded workbook; the site configuration joins it when it is large."""
    data, detailed = (results[0][1][key] for key in ("data", "identity_detailed"))
    if category != "sharepoint:active-sites" or not data:
        return LIVE_INTRODUCTIONS[category]
    if not detailed:
        return "The active SharePoint sites are listed in the embedded workbook."
    from m365_final_config_docx import table_presentation
    configuration = ReportTable([("",) * len(SITE_CONFIGURATION_HEADERS)] * len(data), headers=SITE_CONFIGURATION_HEADERS,
                                widths=SITE_CONFIGURATION_WIDTHS, kind="inventory")
    if table_presentation(configuration) == "excel":
        return "The active SharePoint sites are listed in the embedded workbooks."
    return "The active SharePoint sites are listed in the embedded workbook and in the table after it."


SERVICE_FALLBACK_INTRODUCTION = "Below are the SharePoint and OneDrive configurations for {client}."
NOT_AVAILABLE = "Not available"
UNAVAILABLE_DETAILS = "Configuration details are not available in this report."
LIVE_SOURCE_NAME = ("SharePoint Online administration through PnP.PowerShell 3.5.0 (read-only commands, delegated "
                    "On-Behalf-Of token)")
# Internal collection record only: how the live data was obtained and what it does not cover.
LIVE_SOURCE_DESCRIPTION = (
    "Fixed read-only commands (Get-PnPTenant, Get-PnPTenantSite, Get-PnPTenantDeletedSite and "
    "Get-PnPBrowserIdleSignout) ran on the Document Generator server with the selected operator's delegated SharePoint "
    "token, obtained on the operator's behalf from the Client Tenant Connection without an additional sign-in. That "
    "token carries the delegated AllSites.FullControl permission, which is privileged and write-capable, not "
    "read-only; the collection ran only read-only commands from a fixed command allowlist. Before any read, the "
    "token's tenant and operator matched the approved Client Tenant Connection and SharePoint confirmed that the "
    "signed-in user was the approved operator. The token was not stored, logged or included in this document. Site "
    "content (lists, libraries, files and pages) was not collected, and personal OneDrive sites were not requested. "
    "Storage values are returned in megabytes and shown in gigabytes (1 GB = 1,024 MB); Storage used (%) is the "
    "storage used divided by the storage limit, and is Not available when the limit is zero or was not returned. "
    "Channel sites counts the Teams channel sites in the site listing whose related Microsoft 365 group is the "
    "site's group (Not applicable for sites that are not connected to Microsoft Teams); Hub is the title of the listed "
    "hub site whose site ID matches the site's hub site ID. Site activity, creation details and usage statistics are "
    "not returned by these commands and are not in the document. "
    "Sensitivity label names are not resolved; a site's label is shown as the label ID returned. The SharePoint "
    "external sharing level is the SharePoint-specific setting (CoreSharingCapability) or, when that is not returned, "
    "the organization-wide setting (SharingCapability). The default sharing link type and permission are the "
    "SharePoint and OneDrive settings (CoreDefaultShareLinkScope, CoreDefaultShareLinkRole, "
    "OneDriveDefaultShareLinkScope and OneDriveDefaultShareLinkRole) once initialized, and otherwise the "
    "organization defaults (DefaultSharingLinkType and DefaultLinkPermission). Security-group settings are reported "
    "as On or Off from the number of configured groups only; group identifiers are not collected. The short links "
    "setting is not returned by these commands and is not in the document. In the main document, Not available means "
    "that a value was not returned or cannot be determined from the returned values."
)
ENUM_DESCRIPTIONS = {
    "DefaultSharingLinkType": {"Direct": "Specific people link", "Internal": "People in the organization link",
                               "AnonymousAccess": "Anyone link"},
    "DefaultLinkPermission": {"Edit": "Edit permission", "View": "View permission"},
    "ConditionalAccessPolicy": {"AllowFullAccess": "Full access permitted",
                                "AllowLimitedAccess": "Limited access", "BlockAccess": "Access blocked"},
}
# Live, client-facing presentation (document review 2026-12-16): SharePoint admin center terms, never PowerShell enum
# or property names. Not available whenever a value was not returned or cannot be determined from returned values.
STATUS_HEADERS = ("Description", "Configuration Status")
NOT_APPLICABLE = "Not applicable"
EMPTY_GUID = "00000000-0000-0000-0000-000000000000"
SHARING_LEVELS = {
    "ExternalUserAndGuestSharing": "Anyone",
    "ExternalUserSharingOnly": "New and existing guests",
    "ExistingExternalUserSharingOnly": "Existing guests",
    "Disabled": "Only people in your organization",
}
# The organization defaults (DefaultSharingLinkType, DefaultLinkPermission) and the SharePoint and OneDrive settings
# that replace them once initialized (SharingScope Uninitialized and Role None fall back to the organization default).
LINK_TYPES = {"Direct": "Specific people", "Internal": "Only people in your organization",
              "AnonymousAccess": "Anyone with the link"}
LINK_SCOPES = {"SpecificPeople": "Specific people", "Organization": "Only people in your organization",
               "Anyone": "Anyone with the link"}
LINK_PERMISSIONS = {"View": "View", "Edit": "Edit"}
LINK_ROLES = {"View": "View", "Edit": "Edit", "Review": "Review", "RestrictedView": "Restricted view"}
UNMANAGED_ACCESS = {"AllowFullAccess": "Allow full access from desktop apps, mobile apps, and the web",
                    "AllowLimitedAccess": "Allow limited, web-only access", "BlockAccess": "Block access",
                    "AuthenticationContext": "Authentication context"}
# Site template IDs (compared without case) and their SharePoint names; any other template is shown as returned.
SITE_TEMPLATES = {
    "GROUP#0": "Team site", "STS#3": "Team site (no Microsoft 365 group)", "STS#0": "Team site (classic experience)",
    "SITEPAGEPUBLISHING#0": "Communication site", "TEAMCHANNEL#0": "Teams channel site",
    "TEAMCHANNEL#1": "Teams channel site", "APPCATALOG#0": "App catalog site", "SRCHCEN#0": "Search Center",
    "SPSMSITEHOST#0": "My Site host",
}
IB_MODES = {"OwnerModerated": "Owner Moderated"}
# Detailed Active site Inventory: the reference workbook's columns in its order, each with its workbook width (Excel
# character units) and number format. Its activity, creation and usage columns are left out: no approved read-only command
# returns them (Microsoft Graph usage reports need Reports.Read.All).
INVENTORY_COLUMNS = (
    ("Site name", 32, None), ("URL", 52, None), ("Teams", 9, None), ("Channel sites", 15, "0"), ("IBMode", 12, None),
    ("Storage used (GB)", 19, "0.00"), ("Primary admin", 30, None), ("Hub", 24, None), ("Template", 32, None),
    ("Storage limit (GB)", 20, "0.00"), ("Storage used (%)", 18, "0.00"), ("Microsoft 365 group", 21, None),
    ("Sensitivity", 18, None), ("External sharing", 32, None), ("Last content modified", 24, None),
)
SITE_CONFIGURATION_WIDTHS = (22, 34, 16, 16, 12)
SITE_CONFIGURATION_HEADERS = ("Site name", "URL", "External sharing", "Unmanaged devices", "Sensitivity")
SITE_SHARING_HEADERS = ("Site name", "URL", "External sharing")
# Internal-record names of the live properties (values not returned, or returned in an unexpected form).
LIVE_LABELS = {
    "site": {"Url": "URL", "Title": "Site name", "Template": "Template", "Owner": "Primary admin (account)",
             "OwnerName": "Primary admin (name)", "OwnerEmail": "Primary admin (email)",
             "OwnerLoginName": "Primary admin (sign-in name)",
             "StorageUsageCurrent": "Storage used", "StorageQuota": "Storage limit", "InformationBarrierMode": "IBMode",
             "IsTeamsConnected": "Teams", "IsTeamsChannelConnected": "Teams channel site",
             "GroupId": "Microsoft 365 group", "RelatedGroupId": "Related Microsoft 365 group", "HubSiteId": "Hub",
             "SiteId": "Site ID", "SharingCapability": "External sharing", "SensitivityLabel": "Sensitivity",
             "ConditionalAccessPolicy": "Unmanaged devices", "LastContentModifiedDate": "Last content modified"},
    "deleted": {"Url": "URL", "DeletionTime": "Deleted at"},
    "tenant": {"SharingCapability": "Organization external sharing", "CoreSharingCapability": "SharePoint external sharing",
               "OneDriveSharingCapability": "OneDrive external sharing",
               "DefaultSharingLinkType": "Organization default sharing link type",
               "DefaultLinkPermission": "Organization default permission",
               "CoreDefaultShareLinkScope": "SharePoint default sharing link type",
               "CoreDefaultShareLinkRole": "SharePoint default permission",
               "OneDriveDefaultShareLinkScope": "OneDrive default sharing link type",
               "OneDriveDefaultShareLinkRole": "OneDrive default permission",
               "SharingDomainRestrictionMode": "Limit external sharing by domain",
               "SharingAllowedDomainList": "Allowed domains", "SharingBlockedDomainList": "Blocked domains",
               "WhoCanShareAnonymousAllowList": "Security groups that can share with anyone",
               "WhoCanShareAuthenticatedGuestAllowList": "Security groups that can share with authenticated guests",
               "PreventExternalUsersFromResharing": "Allow guests to share items they don't own",
               "ExternalUserExpirationRequired": "Guest access expiration",
               "ExternalUserExpireInDays": "Guest access expiration days",
               "EmailAttestationRequired": "Verification code reauthentication",
               "EmailAttestationReAuthDays": "Verification code reauthentication days",
               "DisplayNamesOfFileViewers": "Names of people who viewed files in OneDrive",
               "DisplayNamesOfFileViewersInSpo": "Names of people who viewed files or pages in SharePoint",
               "ConditionalAccessPolicy": "Unmanaged devices", "IPAddressEnforcement": "Network location",
               "IPAddressAllowList": "Allowed IP address ranges",
               "LegacyAuthProtocolsEnabled": "Apps that don't use modern authentication",
               "AllowSelectSGsInODBListInTenant": "OneDrive access restriction"},
    "idle": {"Enabled": "Idle session sign-out", "WarnAfter": "Warn after", "SignOutAfter": "Sign out after"},
}


class SharePointValidationError(ValueError):
    """Fixed errors never include a response value."""


@dataclass(frozen=True)
class SharePointSource:
    category: str
    command: str
    status: str
    captured_at: datetime
    records: tuple[dict, ...]
    limitation: str = ""
    # Live only: the site listing used Get-PnPTenantSite -Detailed, so per-site sharing, access and label values are kept.
    detailed: bool = False


@dataclass(frozen=True)
class SharePointSnapshot:
    verified_tenant_id: UUID
    verified_operator_id: UUID
    sources: tuple[SharePointSource, ...]
    authentication: str = LIVE_AUTHENTICATION


def _record(value, fields, *, detailed=False, live=False):
    if not isinstance(value, dict):
        raise SharePointValidationError("Invalid SharePoint record.")
    result = {}
    for key, expected in fields.items():
        if key not in value:
            continue
        item = value[key]
        # A future PowerShell adapter can serialize .NET values as a bounded,
        # explicit type/value pair. Never infer a setting from its type alone.
        if isinstance(item, dict):
            if set(item) != {"type", "value"} or not isinstance(item["type"], str):
                raise SharePointValidationError("Invalid SharePoint typed property.")
            source_type, raw = item["type"], item["value"]
            if raw is None:
                item = None
            elif key in ENUM_TYPES and source_type == ENUM_TYPES[key] and isinstance(raw, str) and ENUM_MEMBER.fullmatch(raw):
                item = raw
            elif key in ("WarnAfter", "SignOutAfter") and source_type == "System.TimeSpan" and isinstance(raw, str) and TIMESPAN.fullmatch(raw):
                item = raw
            elif key in DATE_FIELDS and source_type == "System.DateTime" and isinstance(raw, str):
                try:
                    parsed = datetime.fromisoformat(raw.replace("Z", "+00:00"))
                    # Live: a DateTime without a time zone (DateTimeKind.Unspecified) stays as returned, unzoned.
                    if parsed.tzinfo is None and not (live and len(raw) <= 32):
                        raise ValueError
                except ValueError as exc:
                    raise SharePointValidationError("Invalid SharePoint date property.") from exc
                item = (parsed.replace(microsecond=0).isoformat() if parsed.tzinfo is None else
                        parsed.astimezone(timezone.utc).isoformat().replace("+00:00", "Z"))
            elif key in ("IPAddressEnforcement", "LegacyAuthProtocolsEnabled", "Enabled") and source_type == "System.Boolean" and type(raw) is bool:
                item = raw
            elif key in ("StorageUsageCurrent", "StorageQuota") and source_type == "System.Int64" and type(raw) is int and -(2**63) <= raw < 2**63:
                item = raw
            else:
                raise SharePointValidationError("Unsupported SharePoint typed property.")
        if item is not None and (type(item) is not expected or
                                 (isinstance(item, str) and len(item) > 2048)):
            raise SharePointValidationError("Invalid SharePoint property type or size.")
        if item is not None and key in GUID_FIELDS:
            try:
                canonical = str(UUID(item)) == item.lower()
            except ValueError:
                canonical = False
            if not canonical:
                raise SharePointValidationError("Invalid SharePoint identifier.")
        if item is not None and key in COUNT_FIELDS | DAY_FIELDS and not 0 <= item <= 100_000:
            raise SharePointValidationError("Invalid SharePoint setting value.")
        # Limited/filtered site listings may return defaults for these fields.
        if not detailed and ((fields is SITE_FIELDS and key in ("SharingCapability", "ConditionalAccessPolicy",
                                                                 "SensitivityLabel"))
                             or (fields is LIVE_SITE_FIELDS and key in DETAIL_ONLY)):
            continue
        result[key] = item
    if any(fields is known for known in (SITE_FIELDS, DELETED_FIELDS, LIVE_SITE_FIELDS, LIVE_DELETED_FIELDS)):
        url = result.get("Url")
        parsed = urlsplit(url) if isinstance(url, str) else None
        if (not parsed or parsed.scheme != "https" or not parsed.hostname
                or not parsed.hostname.endswith(".sharepoint.com") or parsed.username
                or parsed.password or parsed.fragment):
            raise SharePointValidationError("Invalid SharePoint site URL.")
    return result


def collect_mocked_sharepoint(selected, responses, *, captured_at=None):
    """Validate already supplied PowerShell-shaped fixtures; never starts PowerShell."""
    if not selected or len(set(selected)) != len(selected) or any(key not in CATEGORIES for key in selected):
        raise SharePointValidationError("Invalid SharePoint category selection.")
    if not isinstance(responses, dict):
        raise SharePointValidationError("Invalid mocked SharePoint responses.")
    stamp = captured_at or datetime.now(timezone.utc)
    if stamp.tzinfo is None:
        raise SharePointValidationError("Collection timestamp needs a timezone.")
    sources = []
    for category in selected:
        for command in SOURCES[category]:
            key = f"{category}:{command}"
            response = responses.get(key)
            if response is None:
                sources.append(SharePointSource(category, command, "retrieval_failed", stamp, (),
                                                "Mocked source response unavailable."))
                continue
            if not isinstance(response, dict) or len(str(response).encode("utf-8")) > MAX_BYTES:
                raise SharePointValidationError("Invalid or oversized SharePoint response.")
            status = response.get("status")
            if status not in STATUS:
                raise SharePointValidationError("Invalid SharePoint source status.")
            values = response.get("records")
            if not isinstance(values, list) or len(values) > MAX_SITES:
                raise SharePointValidationError("Invalid or excessive SharePoint records.")
            if command == "Get-SPOSite":
                fields = SITE_FIELDS
            elif command == "Get-SPODeletedSite":
                fields = DELETED_FIELDS
            elif command == "Get-SPOTenant":
                fields = TENANT_FIELDS
            else:
                fields = IDLE_FIELDS
            detailed = response.get("identityDetailed") is True
            records = tuple(_record(item, fields, detailed=detailed) for item in values)
            if command in ("Get-SPOTenant", "Get-SPOBrowserIdleSignOut") and len(records) > 1:
                raise SharePointValidationError("Tenant settings source returned multiple records.")
            if status == "empty" and records or status == "captured" and not records:
                raise SharePointValidationError("SharePoint source status conflicts with record count.")
            if status in ("permission_denied", "unsupported", "retrieval_failed") and records:
                raise SharePointValidationError("Failed SharePoint source contained records.")
            if response.get("truncated") is True:
                status = "partial" if records else "retrieval_failed"
            limitation = ("Site sharing, sensitivity and access fields omitted: filtered or limited query may return defaults."
                          if command == "Get-SPOSite" and not detailed else
                          "Identity-specific site read; values apply only to the queried site."
                          if command == "Get-SPOSite" and detailed else "")
            if command in ("Get-SPOSite", "Get-SPODeletedSite") and response.get("personalSitesIncluded") is not True:
                limitation += " Personal OneDrive sites are not verified as included."
            if status == "partial":
                limitation += " Inventory or settings coverage is incomplete."
            sources.append(SharePointSource(category, command, status, stamp, records, limitation.strip()))
    return tuple(sources)


LIVE_RESPONSE_KEYS = {"status", "records", "truncated", "unexpected"}


def _live_limitation(role, records, *, detailed, truncated, unexpected):
    """Internal source note for one live command: coverage, values not returned and unreported properties."""
    labels = LIVE_LABELS[role]
    notes = []
    if role == "site":
        notes.append("Detailed site listing (Get-PnPTenantSite -Detailed)." if detailed else
                     "Site listing without -Detailed: per-site sharing, unmanaged-device access, sensitivity label, "
                     "Teams, group, hub and information barriers values are not reported, because such a listing "
                     "can return default values.")
    if role in ("site", "deleted"):
        notes.append("Personal OneDrive sites were not requested.")
        missing = [labels[key] for key in LIVE_ROLE_FIELDS[role]
                   if key != "Url" and (detailed or role != "site" or key not in DETAIL_ONLY)
                   and records and not any(key in record for record in records)]
        if missing:
            notes.append(f"Not returned for any {'deleted ' if role == 'deleted' else ''}site, so shown as Not "
                         f"available: {', '.join(missing)}.")
        if role == "deleted" and any(isinstance(record.get("DeletionTime"), str)
                                     and not record["DeletionTime"].endswith("Z") for record in records):
            notes.append("Deletion times returned without a time zone are shown as returned, without UTC.")
    if truncated:
        notes.append(f"More than {MAX_SITES:,} records were returned; only the first {MAX_SITES:,} are included, so "
                     "this list is incomplete.")
    shown = [key for key in unexpected if detailed or role != "site" or key not in DETAIL_ONLY]
    if shown:
        notes.append("Returned in an unexpected form and not reported: "
                     + ", ".join(labels[key] for key in shown) + ".")
    return " ".join(notes)


def validate_live_sharepoint_collection(selected, payload, *, tenant_id: UUID):
    """Validate the authenticated proxy's fixed PnP.PowerShell worker output; perform no network I/O."""
    keys = {"verifiedTenantId", "verifiedOperatorId", "capturedAt", "authentication", "responses"}
    if (not isinstance(payload, dict) or set(payload) != keys or payload["authentication"] != LIVE_AUTHENTICATION
            or len(json.dumps(payload, ensure_ascii=False).encode("utf-8")) > MAX_BYTES):
        raise SharePointValidationError("Invalid delegated SharePoint collection.")
    try:
        tenant = UUID(payload["verifiedTenantId"])
        operator = UUID(payload["verifiedOperatorId"])
        captured = datetime.fromisoformat(payload["capturedAt"].replace("Z", "+00:00"))
    except (ValueError, TypeError, AttributeError):
        raise SharePointValidationError("Invalid SharePoint collection provenance.") from None
    if tenant != tenant_id or not tenant.int or not operator.int or captured.tzinfo is None:
        raise SharePointValidationError("SharePoint collection identity mismatch.")
    if (not isinstance(selected, (list, tuple)) or not selected or len(set(selected)) != len(selected)
            or any(category not in CATEGORIES for category in selected)):
        raise SharePointValidationError("Invalid SharePoint selection.")
    responses = payload["responses"]
    expected = {command for category in selected for command in LIVE_SOURCES[category]}
    # The worker returns each command needed by the selected categories once, and nothing else.
    if not isinstance(responses, dict) or set(responses) != expected:
        raise SharePointValidationError("Unapproved or missing SharePoint response source.")
    checked = {}
    for command in sorted(expected):
        response, role = responses[command], COMMAND_ROLES[command]
        if not isinstance(response, dict) or set(response) != LIVE_RESPONSE_KEYS | ({"detailed"} if role == "site" else set()):
            raise SharePointValidationError("Invalid SharePoint source response.")
        status, values, truncated, unexpected = (response[key] for key in ("status", "records", "truncated", "unexpected"))
        detailed = response.get("detailed", False)
        if (status not in LIVE_STATUS or not isinstance(values, list) or len(values) > MAX_SITES
                or type(truncated) is not bool or type(detailed) is not bool
                or (truncated and (status != "captured" or role not in ("site", "deleted")))
                or not isinstance(unexpected, list) or len({str(key) for key in unexpected}) != len(unexpected)
                or any(not isinstance(key, str) or key not in LIVE_ROLE_FIELDS[role] for key in unexpected)):
            raise SharePointValidationError("Invalid SharePoint source status or record count.")
        records = tuple(_record(item, LIVE_ROLE_FIELDS[role], detailed=detailed, live=True) for item in values)
        if role in ("tenant", "idle") and len(records) > 1:
            raise SharePointValidationError("Tenant settings source returned multiple records.")
        if ((status == "captured" and not records) or (status != "captured" and records)
                or (unexpected and not records) or any(key in record for key in unexpected for record in records)):
            raise SharePointValidationError("SharePoint source status conflicts with record count.")
        checked[command] = ("partial" if truncated else status, records,
                            _live_limitation(role, records, detailed=detailed, truncated=truncated,
                                             unexpected=unexpected), detailed)
    sources = tuple(SharePointSource(category, command, checked[command][0], captured, checked[command][1],
                                     checked[command][2], checked[command][3])
                    for category in selected for command in LIVE_SOURCES[category])
    return SharePointSnapshot(tenant, operator, sources)


def build_sharepoint_section(sources, *, verified_snapshot=None):
    if not sources or any(not isinstance(row, SharePointSource) for row in sources):
        raise SharePointValidationError("Invalid SharePoint fixture sources.")
    live = verified_snapshot is not None
    if live and (not isinstance(verified_snapshot, SharePointSnapshot) or tuple(sources) != verified_snapshot.sources):
        raise SharePointValidationError("SharePoint sources lack verified provenance.")
    source_map = LIVE_SOURCES if live else SOURCES
    categories = []
    for category in dict.fromkeys(row.category for row in sources):
        if category not in CATEGORIES:
            raise SharePointValidationError("Invalid SharePoint fixture category.")
        matching = [row for row in sources if row.category == category]
        if len(matching) != len(source_map[category]) or {row.command for row in matching} != set(source_map[category]):
            raise SharePointValidationError("Incomplete SharePoint fixture source set.")
        if live:
            results = tuple((row.command, {"status": row.status, "count": len(row.records),
                                           "data": [dict(record) for record in row.records],
                                           "identity_detailed": row.detailed,
                                           "message": (f"{len(row.records)} record{'' if len(row.records) == 1 else 's'}; "
                                                       f"captured {row.captured_at.astimezone(timezone.utc):%Y-%m-%d %H:%M:%S} "
                                                       f"UTC. {row.limitation}").strip()}) for row in matching)
            categories.append(ReportCategory(category, CATEGORIES[category], results,
                                              introduction=_live_introduction(category, results)))
            continue
        results = tuple((row.command, {"status": row.status, "count": len(row.records),
                                       "data": [dict(record) for record in row.records],
                                       "identity_detailed": row.limitation.startswith("Identity-specific"),
                                       "message": (f"{len(row.records)} synthetic records; fixture timestamp "
                                                   f"{row.captured_at.astimezone(timezone.utc):%Y-%m-%d %H:%M:%S} UTC. "
                                                   f"{row.limitation}")}) for row in matching)
        categories.append(ReportCategory(category, CATEGORIES[category], results,
                                          introduction="Synthetic SharePoint/OneDrive fixture; live collection is disabled."))
    if live:
        return ServiceSection("sharepoint", "SharePoint & OneDrive", tuple(categories),
                              CollectionSource(LIVE_SOURCE_NAME, LIVE_SOURCE_DESCRIPTION),
                              add_content=_live_content, fallback_introduction=SERVICE_FALLBACK_INTRODUCTION,
                              category_availability=False)
    return ServiceSection("sharepoint", "SharePoint & OneDrive", tuple(categories),
                          CollectionSource("Synthetic SharePoint Online Management Shell fixture",
                                           "No tenant connection or PowerShell command was run."),
                          add_content=_content,
                          introduction="Offline configuration fixtures only; no tenant data was queried.")


def _on_off(record, key):
    value = record.get(key)
    return ("On" if value else "Off") if type(value) is bool else NOT_AVAILABLE


def _days(record, key):
    value = record.get(key)
    return str(value) if type(value) is int and value >= 0 else NOT_AVAILABLE


def _listed(value):
    """A returned list setting (domains or IP ranges, separated by spaces or commas) as a comma-separated list."""
    if not isinstance(value, str):
        return NOT_AVAILABLE
    items = [item for item in re.split(r"[\s,;]+", value) if item]
    return ", ".join(items) if items else "None"


def _sharing_level(value):
    return SHARING_LEVELS.get(value, NOT_AVAILABLE) if isinstance(value, str) else NOT_AVAILABLE


def _text(record, key):
    """A returned text value: Not available when not returned, None when returned empty."""
    value = record.get(key)
    if not isinstance(value, str):
        return NOT_AVAILABLE
    return value if value.strip() else "None"


def _guid(value):
    return value.lower() if isinstance(value, str) else None


def _site_setting(record, key):
    """A per-site text setting of the detailed listing. PnP's SPOSite copies each property without a fallback, so a
    returned null is SharePoint's own value (nothing set) and is shown as None, like an empty value; a value that was
    not returned is Not available."""
    if key not in record:
        return NOT_AVAILABLE
    value = record[key]
    return value.strip() if isinstance(value, str) and value.strip() else "None"


def _sensitivity(record):
    label = _site_setting(record, "SensitivityLabel")
    return "None" if label.lower() == EMPTY_GUID else label


USER_CLAIM = re.compile(r"i:0#\.f\|membership\|([^|\s]+@[^|\s]+)", re.IGNORECASE)
GROUP_OWNERS_CLAIM = re.compile(r"[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}_o", re.IGNORECASE)


def _primary_admin(record):
    """The site owner's display name, else e-mail, else account (a user claim is shown as its account).

    "Group owners" only for a site connected to a Microsoft 365 group (GroupId of the detailed listing), when SharePoint
    names that group's owners (claim "<group ID>_o") or returned the owner blank, so no individual is set: the owners of
    the connected group are then the site admins (Microsoft Learn, "Sharing and permissions in the SharePoint modern
    experience"). An owner property that was not returned, or that names another group or any other claim, is Not available."""
    owners = []
    for key in ("OwnerName", "OwnerEmail", "Owner", "OwnerLoginName"):
        value = record.get(key)
        value = value.strip() if isinstance(value, str) else ""
        user = USER_CLAIM.fullmatch(value)
        if user:
            return user.group(1)
        if value and "|" not in value and not GROUP_OWNERS_CLAIM.fullmatch(value):
            return value
        if value:
            owners.append(value.lower())
    group = _guid(record.get("GroupId"))
    if group in (None, EMPTY_GUID) or any(key not in record for key in ("OwnerName", "OwnerEmail", "Owner")):
        return NOT_AVAILABLE
    own = (f"{group}_o", f"|federateddirectoryclaimprovider|{group}_o")
    return "Group owners" if all(owner == own[0] or owner.endswith(own[1]) for owner in owners) else NOT_AVAILABLE


def _duration(record, key):
    """A returned time span ([days.]hh:mm:ss) in minutes, as in the SharePoint admin center."""
    match = re.fullmatch(r"(?:(\d+)\.)?(\d+):(\d+):(\d+)(?:\.\d+)?", str(record.get(key)))
    if not match:
        return NOT_AVAILABLE
    days, hours, minutes, seconds = (int(part or 0) for part in match.groups())
    total = ((days * 24 + hours) * 60 + minutes) * 60 + seconds
    amount, unit = (total // 3600, "hour") if total and total % 3600 == 0 else (
        (total // 60, "minute") if total % 60 == 0 else (total, "second"))
    return f"{amount} {unit}{'' if amount == 1 else 's'}"


def _cell_text(value):
    if type(value) is bool:
        return "Yes" if value else "No"
    if type(value) is float:
        return f"{value:.2f}"
    return str(value)


def _default_links(record):
    """File and folder links. The SharePoint and OneDrive settings replace the organization defaults once initialized;
    until then the organization defaults apply. One row when SharePoint and OneDrive agree, otherwise one each."""
    legacy_type = LINK_TYPES.get(record.get("DefaultSharingLinkType"))
    legacy_permission = LINK_PERMISSIONS.get(record.get("DefaultLinkPermission"))
    rows = []
    for label, sharepoint, onedrive in (
        ("Default sharing link type", LINK_SCOPES.get(record.get("CoreDefaultShareLinkScope")) or legacy_type,
         LINK_SCOPES.get(record.get("OneDriveDefaultShareLinkScope")) or legacy_type),
        ("Default permission", LINK_ROLES.get(record.get("CoreDefaultShareLinkRole")) or legacy_permission,
         LINK_ROLES.get(record.get("OneDriveDefaultShareLinkRole")) or legacy_permission),
    ):
        if sharepoint == onedrive:
            rows.append((label, sharepoint or NOT_AVAILABLE))
        else:
            rows.extend(((f"{label} (SharePoint)", sharepoint or NOT_AVAILABLE),
                         (f"{label} (OneDrive)", onedrive or NOT_AVAILABLE)))
    return rows


def _security_groups(record):
    """On when either security group list has an entry; Off only when both were returned empty."""
    counts = [record.get(key) for key in ("WhoCanShareAnonymousAllowList", "WhoCanShareAuthenticatedGuestAllowList")]
    if any(type(count) is int and count > 0 for count in counts):
        return "On"
    return "Off" if all(type(count) is int for count in counts) else NOT_AVAILABLE


def _sharing_tables(record):
    """(caption, rows) for the Sharing page of the SharePoint admin center, from the tenant settings record."""
    sharepoint = record.get("CoreSharingCapability")
    if sharepoint not in SHARING_LEVELS:  # Not returned: the organization-wide level, which covers SharePoint sites.
        sharepoint = record.get("SharingCapability")
    mode = record.get("SharingDomainRestrictionMode")
    more = [("Limit external sharing by domain", {"None": "Off", "AllowList": "On", "BlockList": "On"}.get(mode, NOT_AVAILABLE)
             if isinstance(mode, str) else NOT_AVAILABLE)]
    if mode == "AllowList":
        more.append(("Allowed domains", _listed(record.get("SharingAllowedDomainList"))))
    elif mode == "BlockList":
        more.append(("Blocked domains", _listed(record.get("SharingBlockedDomainList"))))
    resharing = record.get("PreventExternalUsersFromResharing")
    more += [("Allow only users in specific security groups to share externally", _security_groups(record)),
             ("Allow guests to share items they don't own",
              ("Off" if resharing else "On") if type(resharing) is bool else NOT_AVAILABLE),
             ("Guest access to a site or OneDrive will expire automatically",
              _on_off(record, "ExternalUserExpirationRequired"))]
    if record.get("ExternalUserExpirationRequired") is True:
        more.append(("Guest access expires after (days)", _days(record, "ExternalUserExpireInDays")))
    more.append(("People who use a verification code must reauthenticate", _on_off(record, "EmailAttestationRequired")))
    if record.get("EmailAttestationRequired") is True:
        more.append(("Reauthenticate after (days)", _days(record, "EmailAttestationReAuthDays")))
    return (
        ("External sharing settings", [("SharePoint", _sharing_level(sharepoint)),
                                       ("OneDrive", _sharing_level(record.get("OneDriveSharingCapability")))]),
        ("More external sharing settings", more),
        ("File and folder link settings", _default_links(record)),
        ("Other sharing settings", [
            ("Show owners the names of people who viewed their files in OneDrive",
             _on_off(record, "DisplayNamesOfFileViewers")),
            ("Let site owners choose to display the names of people who viewed files or pages in SharePoint",
             _on_off(record, "DisplayNamesOfFileViewersInSpo"))]),
    )


def _access_sections(tenant, idle):
    """(heading, rows) for the five Access control settings; rows is None when the source was not read."""
    unmanaged = network = legacy = onedrive = None
    if tenant is not None:
        unmanaged = [("Access from unmanaged devices",
                      UNMANAGED_ACCESS.get(tenant.get("ConditionalAccessPolicy"), NOT_AVAILABLE))]
        network = [("Allow access only from specific IP address ranges", _on_off(tenant, "IPAddressEnforcement"))]
        if tenant.get("IPAddressEnforcement") is True:
            network.append(("Allowed IP address ranges", _listed(tenant.get("IPAddressAllowList"))))
        allowed = tenant.get("LegacyAuthProtocolsEnabled")
        legacy = [("Access from apps that don't use modern authentication",
                   ("Allow access" if allowed else "Block access") if type(allowed) is bool else NOT_AVAILABLE)]
        groups = tenant.get("AllowSelectSGsInODBListInTenant")
        onedrive = [("Restrict OneDrive access to only users in specified security groups",
                     ("On" if groups else "Off") if type(groups) is int else NOT_AVAILABLE)]
    signout = None if idle is None else [("Sign out inactive users automatically", _on_off(idle, "Enabled"))]
    if signout and idle.get("Enabled") is True:
        signout += [("Warn users after", _duration(idle, "WarnAfter")),
                    ("Sign out users after", _duration(idle, "SignOutAfter"))]
    return tuple(zip(ACCESS_HEADINGS, (unmanaged, signout, network, legacy, onedrive)))


def _site_inventory(records, *, complete):
    """Detailed Active site Inventory: one row of typed cells (text, numbers and Booleans) per site, in
    INVENTORY_COLUMNS order. A value that was not returned is Not available, never derived from other properties."""
    titles = {_guid(record.get("SiteId")): record.get("Title") for record in records
              if _guid(record.get("SiteId")) not in (None, EMPTY_GUID)}
    # Channel sites: the listed Teams channel sites whose related Microsoft 365 group is the site's group. Counted only
    # from a complete listing in which every site states whether it is a channel site and every channel site names
    # its related group.
    counted = complete and all(type(record.get("IsTeamsChannelConnected")) is bool for record in records)
    channels = Counter()
    for record in records:
        if record.get("IsTeamsChannelConnected") is True:
            related = _guid(record.get("RelatedGroupId"))
            if related in (None, EMPTY_GUID):
                counted = False
            else:
                channels[related] += 1
    rows = []
    for record in records:
        teams, group = record.get("IsTeamsConnected"), _guid(record.get("GroupId"))
        if type(teams) is not bool:
            channel_sites = NOT_AVAILABLE
        elif not teams:
            channel_sites = NOT_APPLICABLE
        else:
            channel_sites = channels[group] if counted and group not in (None, EMPTY_GUID) else NOT_AVAILABLE
        hub = _guid(record.get("HubSiteId"))
        hub_title = titles.get(hub)
        used, limit = record.get("StorageUsageCurrent"), record.get("StorageQuota")
        used_known = type(used) is int and used >= 0
        limit_known = type(limit) is int and limit >= 0
        template, mode = record.get("Template"), _site_setting(record, "InformationBarrierMode")
        rows.append((
            _text(record, "Title"),
            _text(record, "Url"),
            teams if type(teams) is bool else NOT_AVAILABLE,
            channel_sites,
            IB_MODES.get(mode, mode),
            used / 1024 if used_known else NOT_AVAILABLE,
            _primary_admin(record),
            NOT_AVAILABLE if hub is None else "None" if hub == EMPTY_GUID else (
                hub_title if isinstance(hub_title, str) and hub_title.strip() else NOT_AVAILABLE),
            (SITE_TEMPLATES.get(template.upper(), template) if template.strip() else "None")
            if isinstance(template, str) else NOT_AVAILABLE,
            limit / 1024 if limit_known else NOT_AVAILABLE,
            used / limit * 100 if used_known and limit_known and limit > 0 else NOT_AVAILABLE,
            group != EMPTY_GUID if group is not None else NOT_AVAILABLE,
            _sensitivity(record),
            _sharing_level(record.get("SharingCapability")),
            _date_time(record.get("LastContentModifiedDate")),
        ))
    return rows


def _date_time(value):
    if not isinstance(value, str):
        return NOT_AVAILABLE
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    if parsed.year == 1:  # An unset .NET date, not a date of the site.
        return NOT_AVAILABLE
    if parsed.tzinfo is None:  # Returned without a time zone, so shown without UTC.
        return parsed.strftime("%Y-%m-%d %H:%M")
    return parsed.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")


def _live_content(blocks, category, depth, table_numbers):
    """Client-facing live content in SharePoint admin center terms; collection details stay in the internal collection record."""
    from m365_final_config_agents import add_numbered_subsection, add_table, category_number, text

    by_role = {COMMAND_ROLES[command]: result for command, result in category.results}

    def available(result, empty_text):
        # Client-facing status before a live table; the exact source status stays in the internal collection record.
        if not result["data"]:
            blocks.append(ReportParagraph(empty_text if result["status"] == "empty" else UNAVAILABLE_DETAILS))
            return False
        if result["status"] == "partial":
            blocks.append(ReportParagraph("This list may be incomplete."))
        return True

    def settings(rows, title):
        add_table(blocks, ReportTable([(text(label), text(value)) for label, value in rows], headers=STATUS_HEADERS),
                  title, table_numbers)

    def sites(rows, headers, widths, title):
        # The site list is counted once, in the inventory; further site tables do not repeat it.
        add_table(blocks, ReportTable([tuple(text(_cell_text(value)) for value in row) for row in rows],
                                      headers=headers, widths=widths, kind="inventory", keep_rows_whole=True,
                                      count_note=False), title, table_numbers)

    if category.key == "sharepoint:deleted-sites":
        result = by_role["deleted"]
        if available(result, "There are no sites in the deleted sites list."):
            add_table(blocks, ReportTable([(text(_text(record, "Url")), _date_time(record.get("DeletionTime")))
                                           for record in result["data"]], headers=("Site URL", "Deleted At"),
                                          widths=(68, 32), kind="inventory", keep_rows_whole=True),
                      "Deleted site inventory", table_numbers)
        return
    if category.key == "sharepoint:active-sites":
        result = by_role["site"]
        if available(result, "No active sites are listed."):
            typed = [tuple(text(value) if isinstance(value, str) else value for value in row)
                     for row in _site_inventory(result["data"], complete=result["status"] != "partial")]
            total = sum(width for _, width, _ in INVENTORY_COLUMNS)
            # This many columns cannot be read as a Word table: the inventory always moves to its embedded workbook, with
            # numeric and Boolean cells.
            add_table(blocks, ReportTable(
                [tuple(_cell_text(value) for value in row) for row in typed],
                headers=tuple(header for header, _, _ in INVENTORY_COLUMNS),
                widths=tuple(max(1, round(width * 100 / total)) for _, width, _ in INVENTORY_COLUMNS),
                kind="inventory", keep_rows_whole=True, excel_rows=typed,
                excel_formats=tuple(number_format for _, _, number_format in INVENTORY_COLUMNS),
                workbook_widths=tuple(width for _, width, _ in INVENTORY_COLUMNS), prefer_workbook=True),
                "Active site inventory", table_numbers)
            if result["identity_detailed"]:
                sites([(_text(record, "Title"), _text(record, "Url"), _sharing_level(record.get("SharingCapability")),
                        UNMANAGED_ACCESS.get(record.get("ConditionalAccessPolicy"), NOT_AVAILABLE),
                        _sensitivity(record)) for record in result["data"]],
                      SITE_CONFIGURATION_HEADERS, SITE_CONFIGURATION_WIDTHS, "Active site configuration")
            else:
                blocks.append(ReportParagraph("Per-site sharing, unmanaged-device access and sensitivity label "
                                              "settings are not included in this report."))
        return
    if category.key == "sharepoint:sharing":
        tenant = by_role["tenant"]["data"]
        if tenant:
            for title, rows in _sharing_tables(tenant[0]):
                settings(rows, title)
        else:
            blocks.append(ReportParagraph(UNAVAILABLE_DETAILS))
        site_result = by_role["site"]
        if site_result["data"] and not site_result["identity_detailed"]:
            blocks.append(ReportParagraph("Site-level sharing settings are not included in this report."))
        elif available(site_result, "No active sites are listed."):
            sites([(_text(record, "Title"), _text(record, "Url"), _sharing_level(record.get("SharingCapability")))
                   for record in site_result["data"]], SITE_SHARING_HEADERS, (30, 45, 25), "Site sharing settings")
        return
    tenant, idle = by_role["tenant"]["data"], by_role["idle"]["data"]
    # Numbered under the category heading (for example 3.4.1), so the contents and the body agree in any report.
    prefix = category_number(blocks, category.heading or category.label)
    for index, (heading, rows) in enumerate(_access_sections(tenant[0] if tenant else None,
                                                              idle[0] if idle else None), 1):
        add_numbered_subsection(blocks, prefix, index, heading, depth)
        if rows is None:
            blocks.append(ReportParagraph(UNAVAILABLE_DETAILS))
        else:
            settings(rows, heading + " settings")


def _content(blocks, category, depth, table_numbers):
    """Offline fixture content (synthetic Get-SPO* responses; never a live collection)."""
    from m365_final_config_agents import add_heading, add_table, observed_value

    def table(rows, title):
        add_table(blocks, ReportTable(rows, headers=("Configuration", "Value")), title, table_numbers)

    def inventory(records, keys, headers, widths, title):
        add_table(blocks, ReportTable([tuple(display(key, record) for key in keys) for record in records],
                                      headers=headers, widths=widths, kind="inventory", keep_rows_whole=True),
                  title, table_numbers)

    def display(key, record, *, idle_enabled=None):
        if key not in record:
            return "Not returned"
        value = record[key]
        if value is None:
            return "Null"
        if value == "":
            return "Empty string"
        if key in ("SharingCapability", "OneDriveSharingCapability") and value in SHARING_DESCRIPTIONS:
            return f"{SHARING_DESCRIPTIONS[value]} ({value})"
        meaning = ENUM_DESCRIPTIONS.get(key, {}).get(value) if isinstance(value, str) else None
        if meaning:
            return f"{meaning} ({value})"
        if key in ("IPAddressEnforcement", "Enabled") and type(value) is bool:
            return f"{'On' if value else 'Off'} ({value})"
        if key == "LegacyAuthProtocolsEnabled" and type(value) is bool:
            return f"{'Allowed' if value else 'Blocked'} ({value})"
        if key == "DeletionTime" and isinstance(value, str):
            try:  # Validated UTC timestamps only; any other source text is shown unchanged.
                parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
                if parsed.tzinfo is None:
                    return parsed.strftime("%Y-%m-%d %H:%M")
                return parsed.astimezone(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
            except ValueError:
                return value
        if key in ("WarnAfter", "SignOutAfter") and idle_enabled is False:
            return f"{value} (configured duration; idle sign-out is off)"
        return observed_value(value)

    by_command = dict(category.results)
    by_role = {COMMAND_ROLES[command]: result for command, result in category.results}
    records = [record for result in by_command.values() for record in result["data"]]
    if category.key in ("sharepoint:active-sites", "sharepoint:deleted-sites"):
        command = SOURCES[category.key][0]
        result = by_command[command]
        if not records:
            text = ("The synthetic source returned no sites." if result["status"] == "empty" else
                    "No site records are available; collection did not establish an empty inventory.")
            blocks.append(ReportParagraph(text))
        elif command == "Get-SPODeletedSite":
            inventory(records, ("Title", "Url", "Template", "DeletionTime"),
                      ("Site Title", "Site URL", "Template", "Deleted At"), (24, 42, 14, 20),
                      "Deleted site inventory")
        else:
            # Reference workbook order: inventory first, then identity-verified per-site configuration.
            inventory(records, ("Title", "Url", "Template", "Owner", "StorageUsageCurrent", "StorageQuota",
                                "LockState"),
                      ("Site Title", "Site URL", "Template", "Primary Owner (source value)",
                       "Storage Used (source units)", "Storage Quota (source units)", "Lock State"),
                      (15, 22, 16, 16, 10, 10, 11), "Active site inventory")
            if result.get("identity_detailed"):
                inventory(records, ("Title", "SharingCapability", "ConditionalAccessPolicy", "SensitivityLabel",
                                    "InformationBarriersMode"),
                          ("Site Title", "External Sharing", "Unmanaged-Device Access",
                           "Sensitivity Label (source value)", "Information Barriers Mode"),
                          (20, 24, 20, 18, 18), "Active site configuration (identity-specific reads)")
            else:
                blocks.append(ReportParagraph(
                    "Per-site sharing, unmanaged-device access and sensitivity values are not reported because "
                    "a limited or filtered Get-SPOSite query can return defaults; identity-specific reads are required."))
            blocks.append(ReportParagraph(
                "The reference workbook's Teams, channel-site, hub, group association, "
                "creation and activity columns are not collected by this source. "
                "Storage figures retain source units."
            ))
        return
    tenant = by_role["tenant"]
    tenant_record = tenant["data"][0] if tenant["data"] else {}
    if category.key == "sharepoint:sharing":
        keys = ("SharingCapability", "OneDriveSharingCapability", "DefaultSharingLinkType",
                "DefaultLinkPermission")
        table([(FIELD_LABELS[key], display(key, tenant_record))
               for key in keys], "Tenant sharing settings")
        site_result = by_role["site"]
        if site_result["data"]:
            rows = []
            for site in site_result["data"]:
                rows.extend((("Site URL", observed_value(site.get("Url"))),
                             ("Site sharing level", display("SharingCapability", site)
                              if "SharingCapability" in site else "Not verified from detailed identity read")))
            table(rows, "Site sharing overrides")
        else:
            blocks.append(ReportParagraph("No site-level sharing overrides were verified."))
        return
    idle = by_role["idle"]
    idle_record = idle["data"][0] if idle["data"] else {}
    fields = (
        (("ConditionalAccessPolicy",), tenant_record),
        (("Enabled", "WarnAfter", "SignOutAfter"), idle_record),
        (("IPAddressEnforcement", "IPAddressAllowList"), tenant_record),
        (("LegacyAuthProtocolsEnabled",), tenant_record),
        ((), tenant_record),
    )
    for heading, (keys, record) in zip(ACCESS_HEADINGS, fields):
        add_heading(blocks, heading, 3)
        rows = ([(FIELD_LABELS[key], display(key, record,
                                            idle_enabled=idle_record.get("Enabled") if record is idle_record else None))
                 for key in keys] if keys else
                [("OneDrive security-group restriction", "Not available")])
        table(rows, heading + " settings")
    blocks.append(ReportParagraph("The report does not verify which security groups, if any, can access OneDrive."))
