"""Purview source validation and shared-report adapter; authentication stays in the proxy."""

import json
import re
import uuid
from collections import Counter
from dataclasses import dataclass, replace
from datetime import datetime, timezone


SOURCE = "Synthetic Microsoft Purview structural fixture"
MAX_RECORDS = 2_000
MAX_PAYLOAD_BYTES = 7 * 1024 * 1024
CATEGORIES = {
    "purview:sensitivity-labels": ("Sensitivity Labels", "Get-Label"),
    "purview:label-publishing-policies": ("Label Publishing Policies", "Get-LabelPolicy"),
    "purview:dlp-policies": ("DLP Policies", "Get-DlpCompliancePolicy"),
    "purview:dlp-rules": ("DLP Rules", "Get-DlpComplianceRule"),
}
# These source-specific fields were verified by the approved structural pilot.
# Detailed properties remain outside the live projection pending source-shape checks.
SOURCE_FIELDS = {
    "purview:sensitivity-labels": ("Name", "DisplayName", "Priority", "ContentType", "Guid",
                                    "Tooltip", "Comment", "Settings", "LabelActions", "CreatedBy",
                                    "WhenCreated", "WhenChanged", "LastModifiedBy", "ParentId",
                                    "EncryptionEnabled", "ApplyContentMarkingHeaderEnabled",
                                    "ApplyContentMarkingFooterEnabled", "ApplyWaterMarkingEnabled",
                                    "ImmutableId", "IsParent", "Conditions", "EncryptionProtectionType",
                                    "EncryptionTemplateId", "EncryptionContentExpiredOnDateInDaysOrNever",
                                    "EncryptionOfflineAccessDays", "EncryptionDoNotForward", "EncryptionEncryptOnly",
                                    "EncryptionPromptUser", "EncryptionRightsDefinitions",
                                    "ApplyContentMarkingHeaderText", "ApplyContentMarkingHeaderFontSize",
                                    "ApplyContentMarkingHeaderFontColor", "ApplyContentMarkingHeaderAlignment",
                                    "ApplyContentMarkingHeaderMargin", "ApplyContentMarkingFooterText",
                                    "ApplyContentMarkingFooterFontSize", "ApplyContentMarkingFooterFontColor",
                                    "ApplyContentMarkingFooterAlignment", "ApplyContentMarkingFooterMargin",
                                    "ApplyWaterMarkingText", "ApplyWaterMarkingFontSize", "ApplyWaterMarkingFontColor",
                                    "ApplyWaterMarkingLayout", "TeamsProtectionEnabled",
                                    "TeamsLobbyRestrictionEnforced", "TeamsLobbyBypassScope",
                                    "TeamsPresentersRestrictionEnforced", "TeamsAllowedPresenters",
                                    "TeamsWhoCanRecord", "TeamsRecordAutomatically", "TeamsAllowMeetingChat",
                                    "TeamsCopyRestrictionEnforced", "TeamsEndToEndEncryptionEnabled",
                                    "TeamsVideoWatermark"),
    "purview:label-publishing-policies": ("Name", "Labels", "Priority", "CreatedBy",
                                            "WhenCreated", "WhenChanged", "Comment", "Settings",
                                            "ExchangeLocation", "ExchangeLocationException", "PolicyRBACScopes"),
    "purview:dlp-policies": ("Name", "Mode", "Priority", "Guid", "Comment", "Enabled",
                             "DistributionStatus", "WhenChanged", "CreatedBy", "ExchangeLocation",
                             "SharePointLocation", "OneDriveLocation", "TeamsLocation",
                             "EndpointDlpLocation", "SharePointLocationException",
                             "OneDriveLocationException", "TeamsLocationException",
                             "EndpointDlpLocationException", "ExchangeLocationException", "PowerBIDlpLocation",
                             "PowerBIDlpLocationException", "PolicyRBACScopes", "EnforcementPlanes", "IsSimulationPolicy", "Locations",
                             "ExchangeSenderMemberOf", "ExchangeSenderMemberOfException", "OneDriveSharedBy",
                             "OneDriveSharedByMemberOf", "ExceptIfOneDriveSharedBy", "ExceptIfOneDriveSharedByMemberOf",
                             "ExchangeAdaptiveScopes", "ExchangeAdaptiveScopesException", "SharePointAdaptiveScopes",
                             "SharePointAdaptiveScopesException", "OneDriveAdaptiveScopes",
                             "OneDriveAdaptiveScopesException", "TeamsAdaptiveScopes", "TeamsAdaptiveScopesException",
                             "EndpointDlpAdaptiveScopes", "EndpointDlpAdaptiveScopesException"),
    "purview:dlp-rules": ("Name", "Policy", "Priority", "WhenChanged", "AdvancedRule",
                          "BlockAccess", "NotifyUser", "NotifyPolicyTipCustomText",
                          "GenerateIncidentReport", "GenerateAlert", "RestrictAccess", "Disabled", "Mode",
                          "BlockAccessScope", "EndpointDlpRestrictions", "RestrictWebGrounding",
                          "EnforcePortalAccess", "EncryptRMSTemplate", "NotifyUserType",
                          "NotifyPolicyTipDisplayOption", "NotifyAllowOverride", "NotifyOverrideRequirements",
                          "ReportSeverityLevel", "AlertProperties"),
}
DETAIL_LIMITATIONS = {
    "purview:sensitivity-labels": "Get-Label is read with the documented -IncludeDetailedLabelActions switch, which "
        "returns the encryption and content-marking flags and their detailed properties. A flag shows Enabled or "
        "Disabled when returned as a Boolean; when it is null, the label action's explicit Disabled setting is used "
        "and the table says so; an action configuration without that setting never establishes Enabled. When the "
        "flattened property and the label action disagree, both values are shown and counted as conflicts. Action "
        "types and keys without a verified meaning (for example additional settings) are shown as returned. Scope "
        "shows Get-Label.ContentType; Files, Email, Sites and Microsoft 365 Groups are translated, while Teamwork, "
        "SchematizedData and PurviewAssets are shown as returned because no documented per-value description "
        "exists. Any Settings contenttype disagreement is listed below. Auto-labeling shows the returned Conditions "
        "structure (Set-Label documents Conditions for automatic labeling of files and email); whether a condition "
        "applies or recommends the label is not established by the returned data and is not claimed. Meeting "
        "properties (Teams*) are shown when returned; a null value is not read as Off or None. The Settings key "
        "defaultcontentlabel is shown as the documented DefaultContentLabel parameter (the label for meetings "
        "created in a labeled Teams channel), not as a publishing-policy default. Name is the label's internal "
        "identity, DisplayName the name shown to users and Guid the label ID; ImmutableId is shown separately and "
        "is not treated as interchangeable with Guid. Invalid projected fields are counted by field without "
        "retaining the rejected value.",
    "purview:label-publishing-policies": "Published label references are resolved against the collected labels by "
        "label GUID or by the unique label Name, never by display name; unresolved references are shown as returned. "
        "Policy switches are interpreted only from explicit true/false values. Default labels are read from the "
        "documented outlookdefaultlabel, teamworkdefaultlabelid and powerbidefaultlabelid settings; no documented "
        "setting exists for the document or sites-and-groups default label, so there is no row for them. Settings "
        "without a documented description (for example inheritlabelfromcontent, applylabeltoartifacts and "
        "siteandgroupmandatory) are listed as returned. Administrative units are the PolicyRBACScopes object IDs; "
        "names are not resolved, and an empty list means no administrative unit is assigned, not that the policy "
        "is organization-wide. Assignment Type codes are not interpreted because their meaning is undocumented.",
    "purview:dlp-policies": "Enabled, Mode, IsSimulationPolicy and DistributionStatus are separate source "
        "properties. Enforcement follows the documented Mode values; Enable is reported as configured to enforce, "
        "and a Pending or other non-Success distribution status means deployment is not confirmed. A rule's own "
        "Mode never establishes enforcement under a disabled or simulated policy. An empty location list is shown "
        "as Not included, as Microsoft documents an omitted location, and its exclusions as Not applicable. None "
        "means the returned exclusion lists are empty; a list the source did not return is shown as Not available. "
        "Exchange and OneDrive are limited and excluded by groups and accounts (ExchangeSenderMemberOf, OneDriveSharedBy, "
        "OneDriveSharedByMemberOf and their exceptions). Power BI exclusions exist only for a "
        "policy that includes all workspaces and are Not applicable otherwise. EnforcementPlanes "
        "values are shown as returned. The structured Locations property is kept in Purview_DLP.xlsx with its "
        "nesting; administrative units are the PolicyRBACScopes object IDs. Third-party app and on-premises "
        "locations are not in the approved projection. DistributionDetail is not used: it adds per-policy reads and "
        "Microsoft documents its DistributionResults property as unreliable.",
    "purview:dlp-rules": "Collected actions are BlockAccess (with BlockAccessScope), the RestrictAccess and "
        "EndpointDlpRestrictions entries, RestrictWebGrounding and EncryptRMSTemplate. EnforcePortalAccess is shown "
        "as a returned property, not a configured action: Microsoft documents it only with the ApplyBrandingTemplate "
        "action (Microsoft Purview Message Encryption), which is not collected, and states no default value or "
        "workload scope. Each entry keeps every returned key: endpoint activities "
        "are named only where Microsoft documents the same activity, other settings are shown as returned, and an "
        "entry without a setting key is kept without inventing one. A configured action applies only when the "
        "parent policy enforces it. Notification types, policy tip display, overrides and severity use their "
        "documented values; NotifyOverrideRequirements and the AlertProperties keys are not documented and are "
        "shown as returned. GenerateAlert can return a Boolean value and recipients; they are shown as separate rows. "
        "Documented AdvancedRule condition trees up to 64 KiB, nesting depth 32 and 8,192 nodes are interpreted; "
        "larger structures and other condition text are kept in the workbook in ordered parts without "
        "interpretation.",
}
OVERVIEW_COLUMNS = {
    "purview:sensitivity-labels": ("Name", "Priority", "Scope", "Created by", "Last modified"),
    "purview:label-publishing-policies": ("Name", "Priority", "Created by", "Last modified"),
    "purview:dlp-policies": ("Name", "Priority", "Mode", "Enabled", "Last modified"),
    "purview:dlp-rules": ("Name", "Parent Policy", "Priority", "Status", "Last modified"),
}
OVERVIEW_WIDTHS = {
    "purview:sensitivity-labels": (18, 12, 22, 15, 33),
    "purview:label-publishing-policies": (30, 10, 22, 38),
    "purview:dlp-policies": (22, 12, 14, 17, 35),
    "purview:dlp-rules": (20, 20, 12, 12, 36),
}
PRESENTATION_GROUPS = {
    "purview:sensitivity-labels": ("General Labels", "M4D Labels", "Demo Labels", "MDV Labels",
                                    "Copilot Workshop Labels", "Data AI Labels", "Other Tagged Labels"),
    "purview:label-publishing-policies": ("Demo", "M4D", "MDV", "Data AI", "Copilot Workshop",
                                            "General / Other"),
    "purview:dlp-policies": ("General Policies", "DSPM for AI", "M4D", "MDV", "Demo",
                             "Data AI", "Copilot Workshop", "Other Tagged Policies"),
}
PRESENTATION_GROUP_IDS = {
    "purview:sensitivity-labels": ("general", "m4d", "demo", "mdv", "copilot-workshop",
                                    "data-ai", "other-tagged"),
    "purview:label-publishing-policies": ("demo", "m4d", "mdv", "data-ai", "copilot-workshop",
                                            "general-other"),
    "purview:dlp-policies": ("general", "dspm-for-ai", "m4d", "mdv", "demo",
                             "data-ai", "copilot-workshop", "other-tagged"),
}
SHARED_GROUP_IDS = PRESENTATION_GROUP_IDS["purview:sensitivity-labels"]


def presentation_group(category_id, name):
    """Use name prefixes for navigation only, never as configuration evidence."""
    tag = re.match(r"^\[([^\]]{1,80})\]", name)
    prefix = tag.group(1).casefold().strip() if tag else ""
    known = {"m4d": "M4D", "demo": "Demo", "mdv": "MDV",
             "data ai": "Data AI", "copilot workshop": "Copilot Workshop"}
    if category_id == "purview:sensitivity-labels":
        return f"{known[prefix]} Labels" if prefix in known else (
            "Other Tagged Labels" if tag else "General Labels")
    if category_id == "purview:label-publishing-policies":
        if prefix in known:
            return known[prefix]
        return "Demo" if not tag and name.casefold().startswith("demo ") else "General / Other"
    if category_id == "purview:dlp-policies":
        if prefix in known:
            return known[prefix]
        if tag:
            return "Other Tagged Policies"
        return "DSPM for AI" if name.casefold().startswith("dspm for ai") else "General Policies"
    raise ValueError("Unsupported Purview presentation category.")


def shared_group_id(category_id, name):
    """Classify a source name for the shared filter, without inferring relationships."""
    tag = re.match(r"^\[([^\]]{1,80})\]", name)
    prefix = tag.group(1).casefold().strip() if tag else ""
    known = {"m4d": "m4d", "demo": "demo", "mdv": "mdv",
             "data ai": "data-ai", "copilot workshop": "copilot-workshop"}
    if prefix in known:
        return known[prefix]
    if tag:
        return "other-tagged"
    if category_id == "purview:label-publishing-policies" and name.casefold().startswith("demo "):
        return "demo"
    return "general"


def grouped_presentation_records(category_id, records):
    """Order groups and rows deterministically while retaining every validated record."""
    buckets = {group: [] for group in PRESENTATION_GROUPS[category_id]}
    for source_index, record in enumerate(records):
        buckets[presentation_group(category_id, record["Name"])].append((source_index, record))
    return tuple((group, tuple(record for _, record in sorted(items, key=lambda pair: (
        pair[1].get("Priority") if type(pair[1].get("Priority")) is int else float("inf"),
        pair[1]["Name"].casefold(), pair[0]))))
                 for group, items in buckets.items() if items)
DLP_MODE_LABELS = {
    "Enable": "On",
    "Disable": "Off",
    "TestWithNotifications": "Simulation - with user notifications",
    "TestWithoutNotifications": "Simulation - no user notifications",
}
# Optional properties are synthetic candidates; live shape awaits an approved read.
TEXT_FIELDS = {"DisplayName", "ContentType", "Mode", "Guid", "Policy", "Tooltip", "Comment",
               "CreatedBy", "LastModifiedBy", "ParentId", "DistributionStatus", "AdvancedRule",
               "NotifyPolicyTipCustomText"}
INTEGER_FIELDS = {"Priority"}
LIST_FIELDS = {"Labels", "Settings", "LabelActions", "NotifyUser", "GenerateIncidentReport", "GenerateAlert"}
OBJECT_LIST_FIELDS = {"ExchangeLocation", "ExchangeLocationException", "SharePointLocation",
                      "OneDriveLocation", "TeamsLocation", "EndpointDlpLocation",
                      "SharePointLocationException", "OneDriveLocationException",
                      "TeamsLocationException", "EndpointDlpLocationException"}
BOOLEAN_FIELDS = {"Enabled", "BlockAccess", "EncryptionEnabled", "ApplyContentMarkingHeaderEnabled",
                  "ApplyContentMarkingFooterEnabled", "ApplyWaterMarkingEnabled", "IsParent", "IsSimulationPolicy",
                  "Disabled", "RestrictWebGrounding", "EnforcePortalAccess"}
TEXT_FIELDS |= {"ImmutableId", "Locations"}
# Enumerations, numbers and settings text projected by the worker as text, Boolean, integer or a list of text.
VALUE_FIELDS = {"EncryptionProtectionType", "EncryptionTemplateId", "EncryptionContentExpiredOnDateInDaysOrNever",
                "EncryptionOfflineAccessDays", "EncryptionDoNotForward", "EncryptionEncryptOnly",
                "EncryptionPromptUser", "EncryptionRightsDefinitions", "ApplyContentMarkingHeaderText",
                "ApplyContentMarkingHeaderFontSize", "ApplyContentMarkingHeaderFontColor",
                "ApplyContentMarkingHeaderAlignment", "ApplyContentMarkingHeaderMargin",
                "ApplyContentMarkingFooterText", "ApplyContentMarkingFooterFontSize",
                "ApplyContentMarkingFooterFontColor", "ApplyContentMarkingFooterAlignment",
                "ApplyContentMarkingFooterMargin", "ApplyWaterMarkingText", "ApplyWaterMarkingFontSize",
                "ApplyWaterMarkingFontColor", "ApplyWaterMarkingLayout", "TeamsProtectionEnabled",
                "TeamsLobbyRestrictionEnforced", "TeamsLobbyBypassScope", "TeamsPresentersRestrictionEnforced",
                "TeamsAllowedPresenters", "TeamsWhoCanRecord", "TeamsRecordAutomatically", "TeamsAllowMeetingChat",
                "TeamsCopyRestrictionEnforced", "TeamsEndToEndEncryptionEnabled", "TeamsVideoWatermark",
                "EnforcementPlanes", "BlockAccessScope", "EncryptRMSTemplate", "NotifyUserType",
                "NotifyPolicyTipDisplayOption", "NotifyAllowOverride", "NotifyOverrideRequirements",
                "ReportSeverityLevel"}
# Hashtable collections, each entry kept as ordered {Key, Value} pairs (an unsupported value shape is marked).
ENTRY_FIELDS = {"RestrictAccess", "EndpointDlpRestrictions", "AlertProperties"}
# Administrative unit object IDs and Power BI locations: lists of identifiers or names.
NAME_LIST_FIELDS = {"PolicyRBACScopes", "PowerBIDlpLocation", "PowerBIDlpLocationException", "ExchangeSenderMemberOf",
                    "ExchangeSenderMemberOfException", "OneDriveSharedBy", "OneDriveSharedByMemberOf",
                    "ExceptIfOneDriveSharedBy", "ExceptIfOneDriveSharedByMemberOf"}
NAME_LIST_FIELDS |= {f"{location}AdaptiveScopes{suffix}" for suffix in ("", "Exception")
                     for location in ("Exchange", "SharePoint", "OneDrive", "Teams", "EndpointDlp")}
OVER_LIMIT_FIELDS = {"AdvancedRule", "Locations"}
ENTRY_KEY = re.compile(r"\A[A-Za-z][A-Za-z0-9_]{0,63}\Z")
DATE_FIELDS = {"WhenCreated", "WhenChanged"}
SOURCE_DATE = re.compile(r"\A\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?(?:Z|[+-]\d{2}:\d{2})?\Z")
STATUS_TEXT = {
    "captured": "The synthetic source returned validated records; detailed live properties await a bounded verification.",
    "empty": "The synthetic source completed and returned no records.",
    "partial": "The synthetic source returned incomplete results; available names are retained.",
    "permission_denied": "The synthetic operator cannot read this source.",
    "unavailable": "The source command is unavailable in this synthetic session.",
    "retrieval_failed": "The synthetic source failed without usable records.",
}
LIVE_STATUS_TEXT = {
    "captured": "The delegated source returned validated records.",
    "empty": "The delegated source completed with no records.",
    "partial": "The delegated source returned incomplete results; available records are retained.",
    "permission_denied": "The selected operator could not read this source.",
    "unavailable": "The source command was unavailable in the delegated session.",
    "retrieval_failed": "The delegated source failed without usable records.",
}
TIMESTAMP = re.compile(r"\A\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d{1,7})?(?:Z|\+00:00)\Z")
SAFE_NAME = re.compile(r"\A[^\x00-\x1f\x7f]{1,256}\Z")
SAFE_TEXT = re.compile(r"\A[^\x00-\x1f\x7f]{0,2048}\Z")
# Descriptions, comments, policy tips and settings may be multi-line: tab, CR and LF are accepted, other control
# characters and the 2,048-character bound are still rejected.
SAFE_MULTILINE = re.compile(r"\A[^\x00-\x08\x0b\x0c\x0e-\x1f\x7f]{0,2048}\Z")
MULTILINE_FIELDS = frozenset({"Tooltip", "Comment", "NotifyPolicyTipCustomText"})
MAX_ADVANCED_RULE = 65_536
SAFE_ADVANCED_RULE = re.compile(r"\A[^\x00-\x08\x0b\x0c\x0e-\x1f\x7f]{0,65536}\Z")
SECRET = re.compile(r"\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+", re.I)
BRACKET_SETTING = re.compile(r"\[\s*([A-Za-z][A-Za-z0-9._-]{0,79})\s*,\s*(.*?)\s*\]", re.ASCII | re.DOTALL)
CONTENT_TYPES = frozenset({"File", "Email", "Site", "UnifiedGroup", "PurviewAssets",
                           "Teamwork", "SchematizedData"})
PUBLISHING_SWITCHES = (
    ("mandatory", "Mandatory labeling for files and email"),
    ("requiredowngradejustification", "Require justification when lowering or removing a label"),
    ("teamworkmandatory", "Mandatory labeling for meetings and calendar events"),
    ("powerbimandatory", "Mandatory labeling for Fabric and Power BI content"),
)
PUBLISHING_EXTRA_SWITCHES = (("disablemandatoryinoutlook", "Outlook exempt from mandatory labeling"),)
ACTION_NAMES = {"encrypt": "Encryption", "applycontentmarking": "Content marking",
                "applywatermarking": "Watermark", "protectgroup": "Group protection",
                "protectsite": "Site protection", "protectteamschannel": "Teams channel protection",
                "applydynamicwatermarking": "Dynamic watermark"}
ACTION_KEYS = {
    "encrypt": {"disabled": "Status", "protectiontype": "Protection type",
                "templateid": "Template ID", "templatearchived": "Template archived",
                "linkedtemplateid": "Linked template ID", "contentexpiredondateindaysornever": "Content expiry",
                "offlineaccessdays": "Offline access days", "rightsdefinitions": "Rights definitions",
                "disableautomaticownerrights": "Disable automatic owner rights",
                "donotforward": "Do not forward", "promptuser": "Prompt user", "encryptonly": "Encrypt only"},
    "applycontentmarking": {"text": "Text", "fontsize": "Font size", "fontcolor": "Font color",
                            "alignment": "Alignment", "margin": "Margin", "placement": "Placement",
                            "disabled": "Status"},
    "applywatermarking": {"text": "Text", "fontsize": "Font size", "fontcolor": "Font color",
                          "layout": "Layout", "disabled": "Status"},
    # Set-Label SiteAndGroupProtection* parameters: privacy Public or Private; the access settings are Booleans.
    "protectgroup": {"privacy": "Privacy", "allowemailfromguestusers": "Allow email from guest users",
                     "allowaccesstoguestusers": "Allow access to guest users", "disabled": "Status"},
    "protectsite": {"allowfullaccess": "Allow full access", "allowlimitedaccess": "Allow limited access",
                    "blockaccess": "Block access", "externalsharingcontroltype": "External sharing control type",
                    "disabled": "Status"},
    # Set-Label TeamsChannel* and TeamsAllowPrivateTeamsToBeDiscoverableUsingSearch Booleans (descriptions are not
    # documented, so the returned names are shown without further interpretation).
    "protectteamschannel": {"disabled": "Status",
                            "allowprivateteamstobediscoverableusingsearch":
                                "Allow private teams to be discoverable using search",
                            "ischannelsharedwithexternaltenants": "Channel shared with external tenants",
                            "ischannelsharedwithsamelabelonly": "Channel shared with same label only",
                            "ischannelsharedwithprivateteamsonly": "Channel shared with private teams only"},
    # Set-Label DynamicWatermarkDisplay: the watermark text, with ${Consumer.PrincipalName} and ${Device.DateTime}.
    "applydynamicwatermarking": {"disabled": "Status", "dynamicwatermarkdisplay": "Dynamic watermark text"},
}
BOOLEAN_ACTION_KEYS = frozenset({"donotforward", "promptuser", "encryptonly", "templatearchived",
                                 "disableautomaticownerrights", "allowemailfromguestusers",
                                 "allowaccesstoguestusers", "allowfullaccess", "allowlimitedaccess", "blockaccess",
                                 "allowprivateteamstobediscoverableusingsearch", "ischannelsharedwithexternaltenants",
                                 "ischannelsharedwithsamelabelonly", "ischannelsharedwithprivateteamsonly"})
# Flattened Get-Label properties returned with -IncludeDetailedLabelActions and the label action key they mirror.
FLATTENED_ACTIONS = {
    "Encryption": ("encrypt", None, "EncryptionEnabled", (
        ("protectiontype", "EncryptionProtectionType"), ("templateid", "EncryptionTemplateId"),
        ("contentexpiredondateindaysornever", "EncryptionContentExpiredOnDateInDaysOrNever"),
        ("offlineaccessdays", "EncryptionOfflineAccessDays"), ("donotforward", "EncryptionDoNotForward"),
        ("encryptonly", "EncryptionEncryptOnly"), ("promptuser", "EncryptionPromptUser"))),
    "Header": ("applycontentmarking", "header", "ApplyContentMarkingHeaderEnabled", (
        ("text", "ApplyContentMarkingHeaderText"), ("fontsize", "ApplyContentMarkingHeaderFontSize"),
        ("fontcolor", "ApplyContentMarkingHeaderFontColor"), ("alignment", "ApplyContentMarkingHeaderAlignment"),
        ("margin", "ApplyContentMarkingHeaderMargin"))),
    "Footer": ("applycontentmarking", "footer", "ApplyContentMarkingFooterEnabled", (
        ("text", "ApplyContentMarkingFooterText"), ("fontsize", "ApplyContentMarkingFooterFontSize"),
        ("fontcolor", "ApplyContentMarkingFooterFontColor"), ("alignment", "ApplyContentMarkingFooterAlignment"),
        ("margin", "ApplyContentMarkingFooterMargin"))),
    "Watermark": ("applywatermarking", None, "ApplyWaterMarkingEnabled", (
        ("text", "ApplyWaterMarkingText"), ("fontsize", "ApplyWaterMarkingFontSize"),
        ("fontcolor", "ApplyWaterMarkingFontColor"), ("layout", "ApplyWaterMarkingLayout"))),
}


class PurviewValidationError(ValueError):
    """Fixed error text; never includes fixture values or raw PowerShell output."""


@dataclass(frozen=True)
class PurviewSourceResult:
    category_id: str
    command: str
    captured_at: datetime
    status: str
    records: tuple[dict, ...]
    invalid_records: int = 0


@dataclass(frozen=True)
class PurviewSnapshot:
    results: tuple[PurviewSourceResult, ...]
    verified_tenant_id: uuid.UUID | None = None
    verified_operator_id: uuid.UUID | None = None
    report_groups: tuple[tuple[str, tuple[str, ...]], ...] = ()
    source_counts: tuple[tuple[str, int], ...] = ()


def select_purview_report_groups(snapshot: PurviewSnapshot, selection):
    """Filter only validated report records, retaining full-source counts and provenance."""
    if not isinstance(selection, dict) or not selection:
        raise PurviewValidationError("Invalid Purview report group selection.")
    sources = {result.category_id: result for result in snapshot.results}
    chosen = {}
    shared = None
    for category, identifiers in selection.items():
        if category == "shared":
            if (not isinstance(identifiers, list) or not identifiers
                    or len(identifiers) >= len(SHARED_GROUP_IDS)
                    or any(type(identifier) is not str or identifier not in SHARED_GROUP_IDS
                           for identifier in identifiers)
                    or len(set(identifiers)) != len(identifiers)
                    or not any(key in sources for key in PRESENTATION_GROUPS)):
                raise PurviewValidationError("Invalid Purview report group selection.")
            shared = set(identifiers)
            continue
        allowed = PRESENTATION_GROUP_IDS.get(category)
        if (shared is not None or category not in sources or allowed is None or not isinstance(identifiers, list)
                or not identifiers or len(identifiers) >= len(allowed)
                or any(type(identifier) is not str or identifier not in allowed for identifier in identifiers)
                or len(set(identifiers)) != len(identifiers)):
            raise PurviewValidationError("Invalid Purview report group selection.")
        chosen[category] = {PRESENTATION_GROUPS[category][allowed.index(identifier)] for identifier in identifiers}
    if shared is not None and chosen:
        raise PurviewValidationError("Invalid Purview report group selection.")
    def included(category, record):
        return (shared_group_id(category, record["Name"]) in shared if shared is not None
                else presentation_group(category, record["Name"]) in chosen[category])
    results = []
    selected_policy_guids = None
    if "purview:dlp-policies" in chosen or (shared is not None and "purview:dlp-policies" in sources):
        selected_policy_guids = {_relationship_guid(record.get("Guid")) for record in
                                 sources["purview:dlp-policies"].records
                                 if included("purview:dlp-policies", record)}
        selected_policy_guids.discard(None)
    for result in snapshot.results:
        if result.category_id in chosen or (shared is not None and result.category_id in PRESENTATION_GROUPS):
            records = tuple(record for record in result.records if included(result.category_id, record))
            results.append(replace(result, records=records))
        elif result.category_id == "purview:dlp-rules" and selected_policy_guids is not None:
            records = tuple(record for record in result.records
                            if _relationship_guid(record.get("Policy")) in selected_policy_guids)
            results.append(replace(result, records=records))
        else:
            results.append(result)
    return replace(snapshot, results=tuple(results),
                   report_groups=tuple((category, tuple(selection[category])) for category in selection),
                   source_counts=tuple((result.category_id, len(result.records)) for result in snapshot.results))


def _unique_pairs(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise PurviewValidationError("Duplicate Purview fixture key.")
        result[key] = value
    return result


def parse_bracket_setting(entry):
    """Parse only the bounded [key, value] text shape verified by the local pilot."""
    if not isinstance(entry, str) or not SAFE_MULTILINE.fullmatch(entry) or SECRET.search(entry):
        return None
    match = BRACKET_SETTING.fullmatch(entry.strip())
    return (match.group(1).casefold(), match.group(2).strip()) if match else None


def label_scope(record):
    """Use Get-Label.ContentType directly; retain conflicting Settings evidence."""
    value = record.get("ContentType")
    if "ContentType" not in record:
        return "Not available", None
    if value is None:
        return "Not set", None
    if isinstance(value, dict):
        return "Not available", None
    parts = tuple(part.strip() for part in value.split(","))
    scope = value if parts and all(part in CONTENT_TYPES for part in parts) and len(set(parts)) == len(parts) else "Unrecognized source scope"
    settings = record.get("Settings")
    if not isinstance(settings, list):
        return scope, None
    candidates = [pair[1] for entry in settings if (pair := parse_bracket_setting(entry)) and pair[0] == "contenttype"]
    if len(candidates) == 1 and candidates[0] != value:
        return scope, f"Get-Label.ContentType: {value}; Settings contenttype: {candidates[0]}"
    if len(candidates) > 1:
        return scope, "Multiple Settings contenttype entries; comparison unverified"
    return scope, None


def decode_label_actions(entries):
    """Validated action envelopes as (type, subtype, settings) and the count of entries or keys not interpreted.

    Action types and setting keys without a verified mapping are kept (and counted), so they can be shown exactly as
    returned; an entry whose envelope or values fail validation is counted and not shown."""
    if not isinstance(entries, list):
        return (), 0
    actions, unknown = [], 0
    for entry in entries:
        if not isinstance(entry, str) or len(entry) > 2048 or not entry.startswith("{"):
            unknown += 1
            continue
        try:
            action = json.loads(entry, object_pairs_hook=_unique_pairs)
        except (ValueError, TypeError, PurviewValidationError):
            unknown += 1
            continue
        if (not isinstance(action, dict) or set(action) != {"Type", "SubType", "Settings"}
                or not isinstance(action["Type"], str) or not isinstance(action["Settings"], list)
                or len(action["Settings"]) > 32 or not re.fullmatch(r"[A-Za-z][A-Za-z0-9]{0,63}", action["Type"])):
            unknown += 1
            continue
        kind = action["Type"].casefold()
        subtype = action["SubType"]
        if subtype is not None and (not isinstance(subtype, str) or not re.fullmatch(r"[A-Za-z]{1,32}", subtype)):
            unknown += 1
            continue
        settings = {}
        for item in action["Settings"]:
            if (not isinstance(item, dict) or set(item) != {"Key", "Value"}
                    or not isinstance(item["Key"], str) or not re.fullmatch(r"[A-Za-z0-9_.-]{1,64}", item["Key"])
                    or not isinstance(item["Value"], str)
                    or not SAFE_TEXT.fullmatch(item["Value"]) or SECRET.search(item["Value"])):
                settings = None
                break
            key = item["Key"].casefold()
            if key in settings:
                settings = None
                break
            settings[key] = item["Value"]
        if settings is None:
            unknown += 1
            continue
        if kind not in ACTION_KEYS:
            unknown += 1
        else:
            unknown += sum(key not in ACTION_KEYS[kind] for key in settings)
        actions.append((kind, subtype.casefold() if subtype else None, settings))
    return tuple(actions), unknown


def parse_label_actions(entries):
    """Readable (setting, value) rows for the decoded actions and the count of entries or keys not interpreted."""
    actions, unknown = decode_label_actions(entries)
    rows = []
    for kind, subtype, settings in actions:
        if kind not in ACTION_KEYS:
            label = f"Other action ({kind}{f', {subtype}' if subtype else ''})"
            rows.extend((f"{label}: {key}", value or "None") for key, value in settings.items())
            if not settings:
                rows.append((f"{label}: Settings", "None"))
            continue
        label = ACTION_NAMES[kind] + (f" ({subtype})" if subtype else "")
        for key, value in settings.items():
            if key not in ACTION_KEYS[kind]:
                # Retained as returned; counted as not interpreted.
                rows.append((f"{label}: Additional setting {key}", value or "None"))
                continue
            if key == "disabled":
                state = {"true": "Disabled", "false": "Enabled"}.get(value.casefold())
                rows.append((f"{label}: Status", state or "Not available"))
                if state is None:
                    unknown += 1
                continue
            if value.casefold() in {"true", "false"} and key in BOOLEAN_ACTION_KEYS:
                rows.append((f"{label}: {ACTION_KEYS[kind][key]}", "Yes" if value.casefold() == "true" else "No"))
                continue
            if key == "rightsdefinitions":
                try:
                    rights = json.loads(value, object_pairs_hook=_unique_pairs)
                except (ValueError, TypeError, PurviewValidationError):
                    rights = None
                if (not isinstance(rights, list) or len(rights) > 32 or
                        any(not isinstance(item, dict) or set(item) != {"Identity", "Rights"} or
                            any(not isinstance(part, str) or len(part) > 512 or
                                not SAFE_TEXT.fullmatch(part) or SECRET.search(part)
                                for part in item.values()) for item in rights)):
                    unknown += 1
                    continue
                if not rights:
                    rows.append((f"{label}: Rights definitions", "None"))
                for index, item in enumerate(rights, 1):
                    rows.append((f"{label}: Rights identity {index}", item["Identity"]))
                    rows.append((f"{label}: Rights {index}", item["Rights"]))
                continue
            shown = ("None" if not value else SITE_SHARING_LEVELS.get(value, value)
                     if key == "externalsharingcontroltype" else
                     value if len(value) <= 512 else f"Over display limit ({len(value)} characters)")
            rows.append((f"{label}: {ACTION_KEYS[kind][key]}", shown))
    return tuple(rows), unknown


def classify_publishing_settings(entries):
    """Interpret four documented Boolean keys; retain all other source entries."""
    if not isinstance(entries, list):
        return {}, ()
    allowed = {key for key, _ in (*PUBLISHING_SWITCHES, *PUBLISHING_EXTRA_SWITCHES)}
    states, leftovers, originals = {}, [], {}
    for entry in entries:
        pair = parse_bracket_setting(entry)
        if pair is None or pair[0] not in allowed:
            leftovers.append(entry)
            continue
        key, value = pair
        if key in states:
            if key in originals:
                leftovers.append(originals.pop(key))
            states[key] = "Ambiguous duplicate setting"
            leftovers.append(entry)
        elif value.casefold() == "true":
            states[key] = True
            originals[key] = entry
        elif value.casefold() == "false":
            states[key] = False
            originals[key] = entry
        elif not value:
            states[key] = "None"
            originals[key] = entry
        else:
            states[key] = "Unrecognized source value"
            leftovers.append(entry)
    return states, tuple(leftovers)


# Readable scope names only where the source value names the workload unambiguously. Teamwork, SchematizedData and
# PurviewAssets have no documented per-value description, so they are shown exactly as returned.
SCOPE_LABELS = {"File": "Files", "Email": "Email", "Site": "Sites", "UnifiedGroup": "Microsoft 365 Groups"}
# Set-Label -EncryptionProtectionType values: Template is used with administrator rights definitions, UserDefined
# with user prompts, RemoveProtection removes encryption.
PROTECTION_TYPES = {"Template": "Administrator-defined permissions", "UserDefined": "User-defined permissions",
                    "RemoveProtection": "Remove encryption"}
# New-LabelPolicy -AdvancedSettings keys documented as default labels. No documented key exists for the document or
# the sites-and-groups default label, so there is no row for them; a returned key is listed in Additional Policy Settings.
DEFAULT_LABEL_SETTINGS = (
    ("Default label for emails", "outlookdefaultlabel"),
    ("Default label for meetings and calendar events", "teamworkdefaultlabelid"),
    ("Default label for Fabric and Power BI content", "powerbidefaultlabelid"),
)
DEFAULT_LABEL_KEYS = frozenset(key for _, key in DEFAULT_LABEL_SETTINGS)
# New-DlpComplianceRule -NotifyUser / -GenerateIncidentReport / -GenerateAlert documented recipient values.
RECIPIENT_ROLES = {"lastmodifier": "Last modifier", "owner": "Owner", "siteadmin": "Site administrator"}
# New-DlpCompliancePolicy -Mode: Enable enforces actions; the two test modes are simulations without actions.
MISSING = object()  # absent-field sentinel; never equal to a collected value
MODE_ENFORCEMENT = {"Enable": "Configured to enforce rule actions",
                    "TestWithNotifications": "Not enforced: simulation mode",
                    "TestWithoutNotifications": "Not enforced: simulation mode",
                    "Disable": "Not enforced: the policy mode is Off"}
# AdvancedRule structure limits (the 64 KiB text limit is MAX_ADVANCED_RULE); a valid tree beyond them is kept as
# source text in ordered parts and marked as not interpreted.
MAX_CONDITION_DEPTH = 32
MAX_CONDITION_NODES = 8192
# Documented values (Set-Label SiteExternalSharingControlType; New-DlpComplianceRule AccessScope and FromScope;
# New-DlpCompliancePolicy EnforcementPlanes). Any other value is shown as returned.
SITE_SHARING_LEVELS = {"ExternalUserAndGuestSharing": "Anyone", "ExternalUserSharingOnly": "New and existing guests",
                       "ExistingExternalUserSharingOnly": "Existing guests",
                       "Disabled": "Only people in your organization"}
SCOPE_VALUES = {"InOrganization": "Inside the organization", "NotInOrganization": "Outside the organization"}
PLANE_NAMES = {"CopilotExperiences": "Microsoft 365 Copilot and Copilot Chat"}
# Documented New-DlpComplianceRule condition parameters. Other condition names are shown with spaces added.
CONDITION_NAMES = {"AccessScope": "Access scope",
                   "ContentContainsSensitiveInformation": "Content contains sensitive information",
                   "SharedByIRMUserRisk": "Shared by a user with an insider risk level",
                   "ContentFileTypeMatches": "Content file type matches",
                   "FromScope": "Sender location",
                   "ContentExtensionMatchesWords": "File extension matches words",
                   "ContentIsNotLabeled": "Content is not labeled",
                   "ContentPropertyContainsWords": "Document property contains words"}
IRM_RISK_LEVELS = {"fcb9fa93-6269-4acf-a756-832e79b36a2a": "Elevated risk level",
                   "797c4446-5c73-484f-8e58-0cca08d6df6c": "Moderate risk level",
                   "75a4318b-94a2-4323-ba42-2ca6db29aafe": "Minor risk level"}
CONDITION_TERMS = {"sensitivetypes": "Sensitive information type", "mincount": "Minimum count",
                   "maxcount": "Maximum count", "confidencelevel": "Confidence level",
                   "minconfidence": "Minimum confidence", "maxconfidence": "Maximum confidence",
                   "classifiertype": "Classifier type", "groups": "Group", "labels": "Label",
                   "operator": "Operator", "name": "Name", "id": "ID", "type": "Type"}


def readable_scope(value):
    """Translate verified ContentType tokens; anything else is returned unchanged."""
    parts = [part.strip() for part in value.split(",")]
    return ", ".join(SCOPE_LABELS.get(part, part) for part in parts)


def _actions_complete(record):
    """LabelActions returned as a list whose entries were all interpreted."""
    actions = record.get("LabelActions")
    return isinstance(actions, list) and parse_label_actions(actions)[1] == 0


ACTION_DIFFERS = "the label action has a different value:"


def label_flag_state(record, field, action_rows, prefix):
    """Enabled/Disabled from the expanded flag; otherwise from the action's explicit Disabled setting.

    A configuration action without a Disabled setting never establishes Enabled. Conflicting values are both kept."""
    flag = record.get(field, MISSING)
    rows = [(key, value) for key, value in action_rows if key.startswith(f"{prefix}:")]
    status = next((value for key, value in rows if key == f"{prefix}: Status"), None)
    if type(flag) is bool:
        state = "Enabled" if flag else "Disabled"
        if status in {"Enabled", "Disabled"} and status != state:
            return f"{state}; {ACTION_DIFFERS} {status}"
        return state
    if status in {"Enabled", "Disabled"}:
        return status
    if rows:
        return "Configured; whether it is turned on is not available"
    if flag is None and _actions_complete(record):
        return "Not configured"
    return "Not available"


def access_control_summary(record, action_rows):
    """Encryption state from the expanded EncryptionEnabled flag or the decoded encrypt action.

    Not configured requires two concurring source facts: EncryptionEnabled returned as null and a fully interpreted
    LabelActions list without an encrypt action. Missing or uninterpreted data stays Not available."""
    state = label_flag_state(record, "EncryptionEnabled", action_rows, "Encryption")
    if state.startswith("Enabled"):
        protection = record.get("EncryptionProtectionType")
        if not isinstance(protection, str) or not protection:
            protection = dict(action_rows).get("Encryption: Protection type")
        return ("Encryption enabled" + state[len("Enabled"):]
                + (f"\n{PROTECTION_TYPES.get(protection, protection)}" if protection else ""))
    if state.startswith("Disabled"):
        return "Encryption disabled" + state[len("Disabled"):]
    return state


def content_marking_summary(record, action_rows):
    """Header, footer and watermark states; an action configuration alone does not establish Enabled."""
    parts = [(label, label_flag_state(record, field, action_rows, prefix))
             for label, field, prefix in (("Header", "ApplyContentMarkingHeaderEnabled", "Content marking (header)"),
                                          ("Footer", "ApplyContentMarkingFooterEnabled", "Content marking (footer)"),
                                          ("Watermark", "ApplyWaterMarkingEnabled", "Watermark"))]
    if all(state == "Not configured" for _, state in parts):
        return "Not configured"
    return "\n".join(f"{label}: {state}" for label, state in parts)


def label_state_conflicts(record):
    """Count of expanded flags that disagree with the action's explicit Disabled setting."""
    rows = parse_label_actions(record.get("LabelActions"))[0]
    return sum(ACTION_DIFFERS in label_flag_state(record, field, rows, prefix)
               for field, prefix in (("EncryptionEnabled", "Encryption"),
                                     ("ApplyContentMarkingHeaderEnabled", "Content marking (header)"),
                                     ("ApplyContentMarkingFooterEnabled", "Content marking (footer)"),
                                     ("ApplyWaterMarkingEnabled", "Watermark")))


def _comparable(value):
    if type(value) is bool:
        return "true" if value else "false"
    return line_breaks(str(value)).strip().casefold()


def label_detail_value(key, value):
    """Display form of a flattened property or action setting value."""
    if type(value) is bool or isinstance(value, str) and value.casefold() in {"true", "false"} \
            and key in BOOLEAN_ACTION_KEYS:
        return "Yes" if _comparable(value) == "true" else "No"
    if isinstance(value, list):
        return ", ".join(value) if value else "None"
    if key == "protectiontype" and isinstance(value, str):
        return PROTECTION_TYPES.get(value, value)
    if key == "contentexpiredondateindaysornever" and (type(value) is int or isinstance(value, str)
                                                       and value.isdigit()):
        return f"{value} days"
    shown = line_breaks(str(value)) if value != "" else "None"
    return shown if len(shown) <= 2048 else f"Over display limit ({len(shown)} characters)"


def label_detail_rows(record, group, action_rows):
    """Flattened -IncludeDetailedLabelActions properties merged with the matching label action.

    The flattened property is shown when returned; the action value is shown when the property is null or missing.
    When both are returned and differ, both are kept and marked as conflicting."""
    kind, subtype, flag_field, pairs = FLATTENED_ACTIONS[group]
    actions, _ = decode_label_actions(record.get("LabelActions"))
    matches = [settings for action_kind, action_subtype, settings in actions
               if action_kind == kind and action_subtype == subtype]
    action = matches[0] if len(matches) == 1 else {}
    prefix = {"Encryption": "Encryption", "Header": "Content marking (header)",
              "Footer": "Content marking (footer)", "Watermark": "Watermark"}[group]
    rows = []
    for key, field in pairs:
        flat = record.get(field, MISSING)
        action_value = action.get(key)
        label = ACTION_KEYS[kind][key]
        if isinstance(flat, dict):
            rows.append((label, "Not available" if action_value is None else
                         f"{label_detail_value(key, action_value)} (from the label action)"))
        elif flat is not MISSING and flat is not None:
            shown = label_detail_value(key, flat)
            if action_value is not None and _comparable(flat) != _comparable(action_value):
                shown += f"\nThe label action has a different value: {label_detail_value(key, action_value)}"
            rows.append((label, shown))
        elif action_value is not None:
            rows.append((label, label_detail_value(key, action_value)))
    # Action-only settings (rights definitions, template flags) and additional keys keep their decoded rows.
    mirrored = {f"{prefix}: {ACTION_KEYS[kind][key]}" for key, _ in pairs} | {f"{prefix}: Status"}
    rows.extend((label.removeprefix(f"{prefix}: "), value) for label, value in action_rows
                if label.startswith(f"{prefix}:") and label not in mirrored)
    if group == "Encryption" and not any(label.startswith("Rights") for label, _ in rows):
        rights = record.get("EncryptionRightsDefinitions", MISSING)
        if rights is not MISSING and rights is not None and not isinstance(rights, dict):
            rows.append(("Rights definitions", label_detail_value("rightsdefinitions", rights)))
    state = label_flag_state(record, flag_field, action_rows, prefix)
    has_data = rows or type(record.get(flag_field)) is bool or not state.startswith(("Not ", "Configured"))
    return ((("Status", state), *rows) if has_data else ())


TEAMS_MEETING_FIELDS = (
    ("TeamsProtectionEnabled", "Teams meeting protection"), ("TeamsLobbyRestrictionEnforced", "Lobby restriction"),
    ("TeamsLobbyBypassScope", "Who can bypass the lobby"),
    ("TeamsPresentersRestrictionEnforced", "Presenter restriction"), ("TeamsAllowedPresenters", "Who can present"),
    ("TeamsWhoCanRecord", "Who can record"), ("TeamsRecordAutomatically", "Record meetings automatically"),
    ("TeamsAllowMeetingChat", "Meeting chat"), ("TeamsCopyRestrictionEnforced", "Copy restriction"),
    ("TeamsEndToEndEncryptionEnabled", "End-to-end encryption"), ("TeamsVideoWatermark", "Video watermark"))


def source_value_text(value):
    """A projected scalar or list value exactly as returned (True/False are not translated)."""
    if value is UNSUPPORTED:
        return "Not available"
    if value is None:
        return "Not set"
    if type(value) is bool:
        return "True" if value else "False"
    if isinstance(value, list):
        return ", ".join(value) if value else "None"
    if value == "":
        return "None"
    shown = line_breaks(str(value))
    return shown if len(shown) <= 2048 else f"Over display limit ({len(shown)} characters)"


def meeting_settings(record):
    """Teams meeting properties of a label: a null value is not interpreted as Off or None."""
    present = [(field, label) for field, label in TEAMS_MEETING_FIELDS if field in record]
    if not present:
        return "Not available", ()
    values = [(label, record[field]) for field, label in present if record[field] is not None]
    if not values:
        return ("Not set" if len(present) == len(TEAMS_MEETING_FIELDS) else "Not available"), ()
    rows = tuple((label, "Not set" if record[field] is None else
                  "Not available" if isinstance(record[field], dict) else
                  source_value_text(record[field])) for field, label in present)
    if all(isinstance(value, dict) for _, value in values):
        return "Not available", rows
    return "See Meetings Settings", rows


def json_rows(text, *, max_rows=512, max_depth=32):
    """Readable (path, value) rows for bounded JSON text, keeping order and logical nesting; None when not JSON or
    over the structure limits. A {Key, Value} object is shown as one 'path › Key' row."""
    if not isinstance(text, str) or len(text) > MAX_ADVANCED_RULE:
        return None
    try:
        root = json.loads(text, object_pairs_hook=_unique_pairs)
    except (ValueError, TypeError, PurviewValidationError):
        return None
    rows = []

    def key_value(node):
        return (isinstance(node, dict) and isinstance(node.get("Key"), str) and "Value" in node
                and not isinstance(node["Value"], (dict, list)))

    def scalar(node):
        return "Not set" if node is None else "True" if node is True else "False" if node is False else str(node)

    def walk(node, path, depth):
        if depth > max_depth or len(rows) >= max_rows:
            raise ValueError("Structure limit.")
        where = " › ".join(path)
        if key_value(node):
            rows.append((" › ".join((*path, node["Key"])), scalar(node["Value"])))
            for key, item in node.items():
                if key not in {"Key", "Value"} and item not in (None, [], {}):
                    walk(item, [*path, node["Key"], key], depth + 1)
        elif isinstance(node, dict):
            if not node:
                rows.append((where or "Value", "None"))
            for key, item in node.items():
                walk(item, [*path, key], depth + 1)
        elif isinstance(node, list):
            if not node:
                rows.append((where or "Value", "None"))
            # Settings lists of {Key, Value} pairs are named by key; other lists keep their position.
            plain = bool(path) and path[-1].casefold() == "settings" and all(key_value(item) for item in node)
            for number, item in enumerate(node, 1):
                walk(item, path if plain else [*path[:-1], f"{path[-1]} {number}"] if path else [f"Entry {number}"],
                     depth + 1)
        else:
            rows.append((where or "Value", scalar(node)))

    try:
        walk(root, [], 0)
    except (ValueError, RecursionError):
        return None
    return tuple(rows)


def label_conditions(record):
    """Get-Label Conditions (auto-labeling for files and email): returned structure without claiming the mode."""
    value = record.get("Conditions", MISSING)
    if value is MISSING:
        return "Not available", ()
    if value is None:
        return "Not set", ()
    if isinstance(value, dict):
        return "Not available", ()
    if not value:
        return "None", ()
    rows = []
    for number, entry in enumerate(value, 1):
        parsed = json_rows(entry)
        prefix = f"Condition set {number} › " if len(value) > 1 else ""
        if parsed is None:
            # Not interpreted: the source text is kept in ordered parts, never shortened.
            parts = [entry[start:start + 2000] for start in range(0, max(1, len(entry)), 2000)]
            rows.extend((f"{prefix}Condition text (part {index} of {len(parts)})", part)
                        for index, part in enumerate(parts, 1))
            continue
        rows.extend((prefix + path, shown if len(shown) <= 2048 else f"Over display limit ({len(shown)} characters)")
                    for path, shown in parsed)
    interpreted = all(json_rows(entry) is not None for entry in value)
    return ("See Auto-labeling Conditions" if interpreted else
            "See Auto-labeling Conditions (shown as stored)"), tuple(rows)


def label_setting_rows(record, index):
    """Label Settings keys with a documented meaning: Color (AdvancedSettings) and DefaultContentLabel (Set-Label:
    the label applied to meetings created in a labeled Teams channel). It is not a publishing-policy default label."""
    settings = record.get("Settings")
    if not isinstance(settings, list):
        return ()
    found = {}
    for entry in settings:
        pair = parse_bracket_setting(entry)
        if pair and pair[0] in {"color", "defaultcontentlabel"}:
            found.setdefault(pair[0], []).append(pair[1])
    rows = []
    for key, label in (("color", "Label color"),
                       ("defaultcontentlabel", "Default label for meetings in labeled Teams channels")):
        if key not in found:
            continue
        values = found[key]
        if len(values) > 1:
            rows.append((label, "Ambiguous duplicate setting"))
        elif not values[0]:
            rows.append((label, "None"))
        else:
            match = resolve_label(values[0], index) if key == "defaultcontentlabel" else None
            rows.append((label, f"{label_display(match)} ({values[0]})" if match else values[0]))
    return tuple(rows)


def administrative_units(record):
    """PolicyRBACScopes: the administrative units assigned to the policy (object IDs, not resolved to names)."""
    value = record.get("PolicyRBACScopes", MISSING)
    if value is MISSING:
        return "Not available", ()
    if value is None:
        return "Not set", ()
    if isinstance(value, dict):
        return "Not available", ()
    if not value:
        return "No administrative units assigned", ()
    return f"{len(value)} administrative unit{'s' if len(value) != 1 else ''} assigned", tuple(value)


def label_index(snapshot):
    """Collected labels by GUID and by unique source Name (the label Identity), never by display name."""
    source = next((item for item in snapshot.results if item.category_id == "purview:sensitivity-labels"), None)
    by_guid, by_name = {}, {}
    if source is None or source.status not in {"captured", "partial"}:
        return None
    for record in source.records:
        identifier = _relationship_guid(record.get("Guid"))
        if identifier:
            by_guid[identifier] = record
        by_name.setdefault(record["Name"].casefold(), []).append(record)
    return by_guid, {key: records[0] for key, records in by_name.items() if len(records) == 1}


def resolve_label(reference, index):
    """Return the collected label for a GUID or exact unique Name reference, or None."""
    if index is None or not isinstance(reference, str):
        return None
    by_guid, by_name = index
    identifier = _relationship_guid(reference)
    return by_guid.get(identifier) if identifier else by_name.get(reference.strip().casefold())


def label_display(record):
    shown = record.get("DisplayName")
    return shown if isinstance(shown, str) and shown.strip() else record["Name"]


def publishing_defaults(entries, index):
    """Default-label rows from documented setting keys. Microsoft (Set-LabelPolicy) documents that removing an advanced
    setting removes its key, so a key absent from the returned settings is Not set; without settings, Not available."""
    values = {}
    if isinstance(entries, list):
        for entry in entries:
            pair = parse_bracket_setting(entry)
            if pair and pair[0] in DEFAULT_LABEL_KEYS:
                values[pair[0]] = "Ambiguous" if pair[0] in values else pair[1]
    rows = []
    for label, key in DEFAULT_LABEL_SETTINGS:
        value = values.get(key)
        if value is None and isinstance(entries, list):
            shown = "Not set"
        elif value is None or value == "Ambiguous":
            shown = "Not available"
        elif value == "" or value.casefold() == "none":
            shown = "None"
        else:
            match = resolve_label(value, index)
            shown = label_display(match) if match else value
        rows.append((label, shown))
    return tuple(rows)


def line_breaks(value):
    """Display form of multi-line source text: CRLF and CR become LF; the stored value is unchanged."""
    return value.replace("\r\n", "\n").replace("\r", "\n") if isinstance(value, str) else value


def readable_recipients(values):
    return "\n".join(RECIPIENT_ROLES.get(item.casefold(), item) for item in values)


UNSUPPORTED = object()  # an entry value whose shape the worker marked unsupported


def _valid_text_value(value):
    return isinstance(value, str) and SAFE_MULTILINE.fullmatch(value) is not None and not SECRET.search(value)


def _valid_value(value):
    """Projected enumeration, number or settings text: text, Boolean, 32-bit integer or a list of text."""
    if value is None or type(value) is bool:
        return True
    if type(value) is int:
        return -2_147_483_648 <= value <= 2_147_483_647
    if isinstance(value, list):
        return len(value) <= 64 and all(_valid_text_value(item) for item in value)
    return _valid_text_value(value)


def entry_list(value):
    """Hashtable entries as ordered (key, value) pairs; None when the projected shape is invalid.

    Accepts the worker's {Entries: [{Key, Value} | {Key, Unsupported}]} form and the earlier two-key RestrictAccess
    {Setting, Value} projection."""
    if not isinstance(value, list) or len(value) > 128:
        return None
    entries = []
    for entry in value:
        if isinstance(entry, dict) and set(entry) == {"Setting", "Value"}:
            if (not entry["Setting"] or not all(isinstance(part, str) and len(part) <= 256 and SAFE_TEXT.fullmatch(part)
                                                and not SECRET.search(part) for part in entry.values())):
                return None
            entries.append((("setting", entry["Setting"]), ("value", entry["Value"])))
            continue
        if (not isinstance(entry, dict) or set(entry) != {"Entries"} or not isinstance(entry["Entries"], list)
                or len(entry["Entries"]) > 32):
            return None
        pairs, seen = [], set()
        for pair in entry["Entries"]:
            if (not isinstance(pair, dict) or not isinstance(pair.get("Key"), str) or not ENTRY_KEY.fullmatch(pair["Key"])
                    or pair["Key"].casefold() in seen):
                return None
            seen.add(pair["Key"].casefold())
            if set(pair) == {"Key", "Unsupported"} and pair["Unsupported"] is True:
                pairs.append((pair["Key"], UNSUPPORTED))
            elif set(pair) == {"Key", "Value"} and _valid_value(pair["Value"]):
                pairs.append((pair["Key"], pair["Value"]))
            else:
                return None
        entries.append(tuple(pairs))
    return tuple(entries)


# Endpoint DLP activities whose documented names (Microsoft Learn, "Learn about Endpoint data loss prevention")
# describe the same activity as the EndpointDlpRestrictions Setting token. Other tokens are shown as returned.
ENDPOINT_ACTIVITIES = {
    "cloudegress": "Upload to a restricted cloud service domain or access from an unallowed browser",
    "copypaste": "Copy to clipboard",
    "removablemedia": "Copy to USB removable device",
    "networkshare": "Copy to a network share",
    "unallowedapps": "Access by restricted apps",
    "print": "Print",
    "pastetobrowser": "Paste to supported browsers",
    "unallowedbluetoothtransferapps": "Copy or move using unallowed Bluetooth app",
    "remotedesktopservices": "Copy or move using RDP",
}
# RestrictAccess settings: ExcludeContentProcessing is documented for Microsoft 365 Copilot (content with the rule's
# sensitivity labels is not processed). The upload and download settings are shown by their literal names.
RESTRICT_ACTIVITIES = {"excludecontentprocessing": "Copilot content processing", "uploadtext": "Upload text",
                       "uploadfile": "Upload file", "downloadtext": "Download text", "downloadfile": "Download file"}
# New-DlpComplianceRule documented values.
BLOCK_ACCESS_SCOPES = {"All": "Everyone except the owner and the last modifier", "PerUser": "External users",
                       "PerAnonymousUser": "People using an \"Anyone with the link\" link"}
NOTIFY_USER_TYPES = {"notset": "Not set", "email": "Email", "policytip": "Policy tip",
                     "email,policytip": "Email and policy tip"}
TIP_DISPLAY = {"tip": "Policy tip at the top of the message", "dialog": "Policy tip and pop-up dialog (Exchange)"}
OVERRIDE_OPTIONS = {"falsepositive": "Report a false positive",
                    "withacknowledgement": "Override with acknowledgement (Exchange)",
                    "withoutjustification": "Override without justification",
                    "withjustification": "Override with business justification"}
# AlertProperties keys are not documented; they are shown by their literal names with the returned values.
ALERT_PROPERTY_NAMES = {"aggregationtype": "Aggregation type", "threshold": "Threshold", "timewindow": "Time window",
                        "alertby": "Alert by"}
ACTION_FIELDS = ("BlockAccess", "RestrictAccess", "EndpointDlpRestrictions", "RestrictWebGrounding",
                 "EnforcePortalAccess", "EncryptRMSTemplate")
# EnforcePortalAccess is documented only as a setting of the ApplyBrandingTemplate action (Microsoft Purview Message
# Encryption), with no default value or workload scope stated. ApplyBrandingTemplate is not collected, so the
# returned value is kept as a property and never presented as a configured or enforced action.
RETURNED_PROPERTY = "Related setting (not an action)"
PORTAL_PROPERTY = "Encrypted message portal"
PORTAL_NOTE = "Applies only together with a custom branding template for encrypted messages"


def dlp_action_items(rule):
    """Every collected action property as (action type, activity, source setting, configured value, details,
    configured). Configured means the property sets an action; it does not mean the action is enforced."""
    items = []
    block = rule.get("BlockAccess", MISSING)
    if block is not MISSING:
        scope = rule.get("BlockAccessScope")
        detail = f"Scope: {BLOCK_ACCESS_SCOPES.get(scope, scope)}" if isinstance(scope, str) and scope else ""
        items.append(("Block access", "Block access to matched content", "BlockAccess",
                      "Yes" if block is True else "No" if block is False else "Not available", detail, block is True))
    for field, kind, names in (("RestrictAccess", "Restrict access", RESTRICT_ACTIVITIES),
                               ("EndpointDlpRestrictions", "Endpoint restriction", ENDPOINT_ACTIVITIES)):
        value = rule.get(field, MISSING)
        if value is MISSING:
            continue
        if value is None or value == []:
            items.append((kind, "None", field, "None", "", False))
            continue
        entries = entry_list(value)
        if entries is None:
            items.append((kind, "Not available", field, "Not available", "", False))
            continue
        for pairs in entries:
            lookup = {key.casefold(): item for key, item in pairs}
            setting, action = lookup.get("setting", MISSING), lookup.get("value", MISSING)
            if isinstance(setting, str) and setting:
                activity, source = names.get(setting.casefold(), setting), setting
            else:
                # Entries without a setting key are kept with every returned key; no setting name is inferred.
                activity = "Entry without a setting" if setting is MISSING else "Entry with an unrecognized setting"
                source = "Not available" if setting is MISSING else source_value_text(setting)
            details = "; ".join(f"{key}: {source_value_text(item)}" for key, item in pairs
                                if key.casefold() not in {"setting", "value"})
            items.append((kind, activity, source, source_value_text(action) if action is not MISSING
                          else "Not available", details, True))
    grounding = rule.get("RestrictWebGrounding", MISSING)
    if grounding is not MISSING:
        items.append(("Web grounding", "Web grounding", "RestrictWebGrounding",
                      "Blocked" if grounding is True else "Not blocked" if grounding is False else "Not available",
                      "", grounding is True))
    portal = rule.get("EnforcePortalAccess", MISSING)
    if portal is not MISSING:
        items.append((RETURNED_PROPERTY, PORTAL_PROPERTY, "EnforcePortalAccess", portal_value_text(portal),
                      PORTAL_NOTE, False))
    template = rule.get("EncryptRMSTemplate", MISSING)
    if template is not MISSING:
        configured = isinstance(template, str) and bool(template)
        items.append(("Encryption", "Apply RMS template", "EncryptRMSTemplate",
                      template if configured else "None" if template in (None, "") else "Not available",
                      "", configured))
    return tuple(items)


def portal_value_text(value):
    """The returned EnforcePortalAccess value as returned; True is not read as an enforced requirement."""
    return ("True" if value is True else "False" if value is False
            else "None" if value is None else "Not available")


def dlp_returned_property_rows(rule):
    """(property, returned value) rows for returned rule properties that are not presented as actions."""
    if "EnforcePortalAccess" not in rule:
        return ()
    return ((PORTAL_PROPERTY, portal_value_text(rule["EnforcePortalAccess"])),)


def dlp_rule_actions(rule):
    """(setting, configuration) rows for every collected action property, including unset ones."""
    rows = []
    for kind, activity, source, configured, details, _ in dlp_action_items(rule):
        if activity in {"None", "Not available"}:
            rows.append((kind, activity))
            continue
        label = activity if kind in {"Block access", "Web grounding", RETURNED_PROPERTY, "Encryption"} \
            else f"{kind}: {activity}"
        rows.append((label, configured + (f"\n{details}" if details else "")))
    if "BlockAccess" not in rule:
        rows.insert(0, ("Block access to matched content", "Not available"))
    return tuple(rows)


def dlp_configured_actions(rule):
    """(activity, configured action) for the actions a rule sets; unset properties are excluded."""
    return tuple((activity, configured) for kind, activity, _, configured, _, active in dlp_action_items(rule)
                 if active)


def dlp_action_summary(rule):
    """Concise summary derived from the collected actions; BlockAccess False alone never means no restriction."""
    items = dlp_action_items(rule)
    parts = []
    for kind, label in (("Block access", "Block access"), ("Restrict access", "Restrict access"),
                        ("Endpoint restriction", "Endpoint restrictions"), ("Web grounding", "Web grounding blocked"),
                        ("Encryption", "Encryption template")):
        active = [item for item in items if item[0] == kind and item[5]]
        if not active:
            continue
        if kind in {"Restrict access", "Endpoint restriction"}:
            tally = Counter(item[3] for item in active)
            parts.append(f"{label}: {len(active)} ({', '.join(f'{value} {count}' for value, count in sorted(tally.items()))})")
        elif kind == "Encryption":
            parts.append(f"{label}: {active[0][3]}")
        else:
            parts.append(label + (f" ({active[0][4].removeprefix('Scope: ')})" if active[0][4] else ""))
    if parts:
        return "\n".join(parts)
    if not items or any(item[3] in {"Not available"} for item in items):
        return "Not available"
    missing = [field for field in ACTION_FIELDS if field not in rule]
    if not missing:
        return "None of the reported actions is configured"
    # Older snapshots projected only some action properties: the rest is not collected, never None.
    return "\n".join([f"{item[1] if item[0] == RETURNED_PROPERTY else item[0]}: {item[3]}" for item in items]
                     + ["Other action settings: Not available"])


def rule_mode_text(rule):
    """The rule's own Mode and Disabled values; enforcement also depends on the parent policy."""
    mode, disabled = rule.get("Mode", MISSING), rule.get("Disabled", MISSING)
    shown = (mode if isinstance(mode, str) and mode else "Not available" if mode is MISSING else "Not available")
    if disabled is True:
        shown += "\nRule disabled"
    elif disabled is False:
        shown += "\nRule enabled"
    return shown


def _choice(value, names, separator=","):
    if not isinstance(value, str):
        return source_value_text(value)
    key = value.replace(" ", "").casefold()
    if key in names:
        return names[key]
    return ", ".join(names.get(part.strip().casefold(), part.strip()) for part in value.split(separator))


def dlp_notification_rows(rule):
    rows = []
    notify = rule.get("NotifyUser", MISSING)
    rows.append(("Notify users", readable_recipients(notify) if isinstance(notify, list) and notify
                 else "None" if notify in ([], None) else "Not available"))
    for field, label, names in (("NotifyUserType", "Notification type", NOTIFY_USER_TYPES),
                                ("NotifyPolicyTipDisplayOption", "Policy tip display", TIP_DISPLAY)):
        value = rule.get(field, MISSING)
        if value is not MISSING:
            rows.append((label, "None" if value in (None, "") else "Not available" if isinstance(value, dict)
                         else _choice(value, names)))
    tip = rule.get("NotifyPolicyTipCustomText", MISSING)
    rows.append(("Policy tip text", line_breaks(tip) if isinstance(tip, str) and tip else "None" if tip in ("", None)
                 else "Not available"))
    override = rule.get("NotifyAllowOverride", MISSING)
    if override is not MISSING:
        values = override if isinstance(override, list) else [override] if isinstance(override, str) else None
        rows.append(("User overrides", "None" if override in (None, "", []) else "Not available"
                     if values is None else "\n".join(_choice(value, OVERRIDE_OPTIONS) for value in values)))
    requirements = rule.get("NotifyOverrideRequirements", MISSING)
    if requirements is not MISSING:
        # Not documented: shown as returned.
        rows.append(("Override requirements", "None" if requirements in (None, "", []) else
                     "Not available" if isinstance(requirements, dict) else source_value_text(requirements)))
    return tuple(rows)


def dlp_alert_rows(rule):
    """Incident report recipients, severity, the Boolean form of GenerateAlert, alert recipients and alert properties
    stay separate rows; recipients never establish that an alert is enabled."""
    rows = []
    report = rule.get("GenerateIncidentReport", MISSING)
    rows.append(("Incident report recipients", readable_recipients(report) if isinstance(report, list) and report
                 else "None" if report in ([], None) else "Not available"))
    severity = rule.get("ReportSeverityLevel", MISSING)
    if severity is not MISSING:
        rows.append(("Severity level", "None" if severity in (None, "") else "Not available"
                     if isinstance(severity, dict) else source_value_text(severity)))
    alert = rule.get("GenerateAlert", MISSING)
    if isinstance(alert, list):
        flags = {item.casefold() for item in alert if item.casefold() in {"true", "false"}}
        recipients = [item for item in alert if item.casefold() not in {"true", "false"}]
        if flags:
            rows.append(("Generate alert", "True" if flags == {"true"} else "False" if flags == {"false"}
                         else "Not available"))
        if recipients:
            rows.append(("Alert recipients", readable_recipients(recipients)))
        if not alert:
            rows.append(("Generate alert", "None"))
    else:
        rows.append(("Generate alert", "None" if alert is None else "Not available"))
    properties = rule.get("AlertProperties", MISSING)
    if properties is not MISSING:
        entries = entry_list(properties) if isinstance(properties, list) else None
        if properties in (None, []):
            rows.append(("Alert properties", "None"))
        elif entries is None:
            rows.append(("Alert properties", "Not available"))
        else:
            for pairs in entries:
                rows.extend((f"Alert property: {ALERT_PROPERTY_NAMES.get(key.casefold(), key)}",
                             source_value_text(value)) for key, value in pairs)
    return tuple(rows)


def readable_condition_path(path):
    """Word-friendly path: '/1/Groups/1/Labels/1/Name' -> 'Group 1 › Label 1 › Name'. The workbook keeps the source path."""
    parts = []
    for segment in (path or "").strip("/").split("/"):
        if not segment:
            continue
        if segment.isdigit():
            if parts:
                parts[-1] = f"{parts[-1]} {segment}"
            continue
        term = CONDITION_TERMS.get(segment.casefold())
        parts.append(term or re.sub(r"(?<=[a-z])(?=[A-Z])", " ", segment).capitalize())
    return " › ".join(parts)


def _valid_field(key, value):
    if isinstance(value, dict):
        return value == {"invalidType": True} or key in OVER_LIMIT_FIELDS and value == {"overLimit": True}
    if value is None:
        return True
    if key in VALUE_FIELDS:
        return _valid_value(value)
    if key in ENTRY_FIELDS:
        return entry_list(value) is not None
    if key in NAME_LIST_FIELDS:
        return (isinstance(value, list) and len(value) <= 2_000
                and all(isinstance(item, str) and item and SAFE_TEXT.fullmatch(item) and not SECRET.search(item)
                        for item in value))
    if key == "Conditions":
        return (isinstance(value, list) and len(value) <= 16
                and all(isinstance(item, str) and SAFE_ADVANCED_RULE.fullmatch(item) and not SECRET.search(item)
                        for item in value))
    if key in TEXT_FIELDS:
        allowed = (SAFE_ADVANCED_RULE if key in OVER_LIMIT_FIELDS else SAFE_MULTILINE if key in MULTILINE_FIELDS
                   else SAFE_TEXT)
        if not isinstance(value, str) or not allowed.fullmatch(value) or SECRET.search(value):
            return False
        return key not in {"Guid", "Policy"} or _guid(value) is not None
    if key in INTEGER_FIELDS:
        return type(value) is int and -2_147_483_648 <= value <= 2_147_483_647
    if key in BOOLEAN_FIELDS:
        return type(value) is bool
    if key in DATE_FIELDS:
        if not isinstance(value, str) or not SOURCE_DATE.fullmatch(value):
            return False
        try:
            datetime.fromisoformat(value.replace("Z", "+00:00"))
            return True
        except ValueError:
            return False
    if key in LIST_FIELDS:
        allowed = SAFE_MULTILINE if key == "Settings" else SAFE_TEXT
        return (isinstance(value, list) and len(value) <= 2_000
                and all(isinstance(entry, str) and allowed.fullmatch(entry)
                        and not SECRET.search(entry) for entry in value))
    if key in OBJECT_LIST_FIELDS:
        return (isinstance(value, list) and len(value) <= 2_000
                and all(isinstance(entry, dict) and set(entry) == {"Name", "Type"}
                        and isinstance(entry["Name"], str) and SAFE_TEXT.fullmatch(entry["Name"])
                        and not SECRET.search(entry["Name"])
                        and type(entry["Type"]) is int and -2_147_483_648 <= entry["Type"] <= 2_147_483_647
                        for entry in value))
    return False


def _guid(value):
    try:
        return str(uuid.UUID(value)) if isinstance(value, str) else None
    except ValueError:
        return None


def _relationship_guid(value):
    identifier = _guid(value)
    return identifier if identifier and uuid.UUID(identifier).int else None


def parse_documented_advanced_rule(value):
    """Decode Microsoft's documented JSON condition tree without evaluating its contents."""
    if not isinstance(value, str) or len(value) > MAX_ADVANCED_RULE or not value.lstrip().startswith("{"):
        return None
    try:
        root = json.loads(value, object_pairs_hook=_unique_pairs)
    except (ValueError, TypeError, PurviewValidationError):
        return None
    if (not isinstance(root, dict) or set(root) != {"Version", "Condition"}
            or not isinstance(root["Version"], str) or len(root["Version"]) > 16):
        return None
    rows = []
    budget = [0]

    def bounded(value, depth):
        budget[0] += 1
        if budget[0] > MAX_CONDITION_NODES or depth > MAX_CONDITION_DEPTH:
            raise ValueError("Advanced rule structure exceeds limit.")
        if isinstance(value, dict):
            if len(value) > 64 or any(not isinstance(key, str) or not SAFE_NAME.fullmatch(key)
                                       for key in value):
                raise ValueError("Invalid advanced rule value keys.")
            for item in value.values():
                bounded(item, depth + 1)
        elif isinstance(value, list):
            if len(value) > 128:
                raise ValueError("Advanced rule list exceeds limit.")
            for item in value:
                bounded(item, depth + 1)
        elif isinstance(value, str):
            if not SAFE_ADVANCED_RULE.fullmatch(value) or SECRET.search(value):
                raise ValueError("Invalid advanced rule text.")
        elif value is not None and type(value) not in {bool, int, float}:
            raise ValueError("Invalid advanced rule value.")

    def visit(node, depth):
        budget[0] += 1
        if budget[0] > MAX_CONDITION_NODES or depth > MAX_CONDITION_DEPTH or not isinstance(node, dict):
            raise ValueError("Invalid advanced rule condition.")
        if set(node) == {"Operator", "SubConditions"}:
            operator, children = node["Operator"], node["SubConditions"]
            if (not isinstance(operator, str) or operator.casefold() not in {"and", "or", "not"}
                    or not isinstance(children, list) or not 1 <= len(children) <= 32
                    or operator.casefold() == "not" and len(children) != 1):
                raise ValueError("Invalid advanced rule operator.")
            rows.append((depth, operator.upper(), ""))
            for child in children:
                visit(child, depth + 1)
        elif set(node) == {"ConditionName", "Value"}:
            name, condition_value = node["ConditionName"], node["Value"]
            if not isinstance(name, str) or not re.fullmatch(r"[A-Za-z][A-Za-z0-9]{0,79}", name):
                raise ValueError("Invalid advanced rule condition name.")
            bounded(condition_value, depth + 1)
            rendered = json.dumps(condition_value, ensure_ascii=False, separators=(",", ":"))
            if len(rendered) > MAX_ADVANCED_RULE:
                raise ValueError("Advanced rule value exceeds limit.")
            rows.append((depth, name, rendered))
        else:
            raise ValueError("Unsupported advanced rule condition.")

    try:
        visit(root["Condition"], 0)
    except (TypeError, ValueError):
        return None
    return tuple(rows)


def readable_condition_rows(parsed, *, part_size=None):
    """Expand verified condition values into bounded, wrapped source paths.

    Word (part_size None) shows values up to 512 characters and states the length of a longer value; the workbook
    passes part_size so a longer value is kept in ordered parts and never shortened."""
    rows = []

    def readable_name(name):
        return CONDITION_NAMES.get(name) or re.sub(r"(?<=[a-z])(?=[A-Z])", " ", name).capitalize()

    def walk(node, path, label, depth, condition):
        if len(rows) >= MAX_CONDITION_NODES or depth > MAX_CONDITION_DEPTH:
            raise ValueError("Condition display limit.")
        if isinstance(node, dict):
            for key, item in node.items():
                walk(item, f"{path}/{key}", label, depth + 1, condition)
        elif isinstance(node, list):
            if not node:
                rows.append((label, path or "Value", "None"))
            for index, item in enumerate(node):
                walk(item, f"{path}/{index + 1}", label, depth + 1, condition)
        else:
            value = "Not set" if node is None else str(node)
            if condition == "SharedByIRMUserRisk" and value.casefold() in IRM_RISK_LEVELS:
                value = f"{IRM_RISK_LEVELS[value.casefold()]} ({value})"
            if condition in {"AccessScope", "FromScope"}:
                value = SCOPE_VALUES.get(value, value)
            if len(value) <= 512:
                rows.append((label, path or "Value", value))
            elif part_size is None:
                rows.append((label, path or "Value", f"Over display limit ({len(value)} characters)"))
            else:
                parts = [value[start:start + part_size] for start in range(0, len(value), part_size)]
                rows.extend((label, f"{path or 'Value'} (part {index} of {len(parts)})", part)
                            for index, part in enumerate(parts, 1))

    try:
        for depth, name, value in parsed:
            if name in {"AND", "OR", "NOT"}:
                rows.append(("  " * depth + name, "", ""))
            else:
                walk(json.loads(value), "", "  " * depth + readable_name(name), 0, name)
    except (ValueError, TypeError):
        return (("Condition details", "", "Over supported display limit"),)
    return tuple(rows)


DLP_LOCATIONS = (("Exchange", "ExchangeLocation", "ExchangeLocationException"),
                 ("SharePoint", "SharePointLocation", "SharePointLocationException"),
                 ("OneDrive", "OneDriveLocation", "OneDriveLocationException"),
                 ("Teams", "TeamsLocation", "TeamsLocationException"),
                 ("Endpoint devices", "EndpointDlpLocation", "EndpointDlpLocationException"),
                 ("Power BI", "PowerBIDlpLocation", "PowerBIDlpLocationException"))


def location_names(value):
    """Names of a location list: {Name, Type} objects or the identifier/name list form."""
    return [item["Name"] if isinstance(item, dict) else item for item in value]


def location_value(record, field, *, exclusion):
    """Included or excluded location: an empty list is Not included (or None for an exclusion) as Microsoft documents
    an omitted location; a property the source did not return stays distinct."""
    value = record.get(field, MISSING)
    if field == "PowerBIDlpLocationException" and (value is MISSING or not value):
        # Microsoft documents these exclusions only for a policy that includes all workspaces.
        included = record.get("PowerBIDlpLocation")
        if isinstance(included, list) and "all" not in {name.casefold() for name in location_names(included)}:
            return "Not applicable"
    if isinstance(value, list):
        if value:
            return "\n".join(location_names(value))
        return "None" if exclusion else "Not included"
    if value is MISSING:
        return "Not available"
    return "Not set" if value is None else "Not available"


# New-DlpCompliancePolicy: lists that limit an included location, and the lists that hold its exclusions when they are
# not in the location's own exception property (which Microsoft does not document for Exchange and says not to use for
# OneDrive).
LOCATION_LIMITS = {"ExchangeLocation": (("Only members of", "ExchangeSenderMemberOf"),),
                   "OneDriveLocation": (("Only accounts", "OneDriveSharedBy"),
                                        ("Only members of", "OneDriveSharedByMemberOf"))}
LOCATION_EXCLUSIONS = {"ExchangeLocation": (("Members of", "ExchangeSenderMemberOfException"),),
                       "OneDriveLocation": (("Accounts", "ExceptIfOneDriveSharedBy"),
                                            ("Members of", "ExceptIfOneDriveSharedByMemberOf"))}


def dlp_location(record, included, excluded):
    """(Included, Excluded) of one DLP location. Excluded is Not applicable for a location that is not included, None
    only when every list that can hold its exclusions was returned empty, the values when there are any, and Not
    available when a list was not returned or could not be read."""
    adaptive = included.removesuffix("Location") + "AdaptiveScopes"
    base, value = location_value(record, included, exclusion=False), record.get(included)
    limits, replaces = [], []
    for label, field in (*LOCATION_LIMITS.get(included, ()), ("Adaptive scopes", adaptive)):
        names = record.get(field)
        if isinstance(names, dict):
            limits.append(f"{label}: Not available")
        elif names:
            limits.append(f"{label}: {', '.join(names)}")
            # All with a limit is not All; a location covered only by adaptive scopes has an empty location list.
            replaces.append("All")
            if field == adaptive:
                replaces.append("Not included")
    if limits and base not in replaces:
        limits.insert(0, base)
    shown = "\n".join(limits) or base

    documented = LOCATION_EXCLUSIONS.get(included)
    if not documented:
        exclusions = location_value(record, excluded, exclusion=True)
        others = ()
    else:
        states = [(label, record.get(field, MISSING)) for label, field in documented]
        parts = [f"{label}: {', '.join(names)}" for label, names in states if isinstance(names, list) and names]
        unread = any(names is MISSING or isinstance(names, dict) for _, names in states)
        if parts:
            exclusions = "\n".join([*parts, *(["Other exclusions: Not available"] if unread else [])])
        else:
            exclusions = "Not available" if unread else "Not set" if any(
                names is None for _, names in states) else "None"
        others = (("Other", excluded),)
    for label, field in (*others, ("Adaptive scopes", f"{adaptive}Exception")):
        names = record.get(field, MISSING)
        if names is MISSING or names is None:
            # Exclusions by adaptive scopes matter only for a policy that uses such scopes; None is never assumed there.
            names = ("Not available" if names is MISSING else "Not set") if label == "Adaptive scopes" and record.get(adaptive) else None
        if names:
            text = (names if isinstance(names, str) else "Not available" if isinstance(names, dict)
                    else ", ".join(location_names(names)))
            exclusions = (f"{label}: {text}" if exclusions in {"None", "Not set"}
                          else f"{exclusions}\n{label}: {text}")
    if value == [] and not limits and exclusions in {"None", "Not set", "Not available"}:
        exclusions = "Not applicable"
    return shown, exclusions


def structured_locations(record):
    """(summary, rows) for the Locations JSON string; the rows keep its order and nesting."""
    value = record.get("Locations", MISSING)
    if value is MISSING:
        return "Not available", ()
    if value is None:
        return "Not set", ()
    if value == {"overLimit": True}:
        return "Over the collection size limit", ()
    if isinstance(value, dict):
        return "Not available", ()
    if value == "":
        return "None", ()
    rows = json_rows(value, max_rows=4000)
    if rows is None:
        return "Not interpreted", ()
    try:
        root = json.loads(value)
    except ValueError:
        root = None
    if root == []:
        return "None", ()
    count = len(root) if isinstance(root, list) else 1
    workloads = sorted({shown for path, shown in rows if path.rsplit(" › ", 1)[-1].casefold() == "workload"})
    return (f"{count} entr{'ies' if count != 1 else 'y'}"
            + (f" (workloads: {', '.join(workloads)})" if workloads else "")), rows


def policy_enforcement(record):
    """(text, enforcing) from the policy Mode, Enabled, IsSimulationPolicy and DistributionStatus. Enforce on a rule
    never establishes enforcement, and a Pending distribution does not establish successful deployment."""
    mode, enabled = record.get("Mode"), record.get("Enabled", MISSING)
    simulation, status = record.get("IsSimulationPolicy", MISSING), record.get("DistributionStatus")
    if not isinstance(mode, str) or mode not in MODE_ENFORCEMENT:
        return "Not available", False
    if mode != "Enable":
        return MODE_ENFORCEMENT[mode], False
    if enabled is False:
        return "Not enforced: the policy is turned off", False
    if enabled is not True:
        return "Not available", False
    if simulation is True:
        return "Not confirmed: the policy is turned on but is marked as a simulation policy", False
    distribution = status if isinstance(status, str) and status else "not available"
    if distribution == "Success":
        return "Configured to enforce rule actions; distribution status: Success", True
    return f"Configured to enforce rule actions; deployment not confirmed (distribution status: {distribution})", True


def rule_state_summary(record, rules):
    """Rule modes of a policy's rules beside the policy's own enforcement."""
    if not rules or not any("Mode" in rule or "Disabled" in rule for rule in rules):
        return None
    modes = Counter(rule.get("Mode") if isinstance(rule.get("Mode"), str) else
                    "Not available" if "Mode" not in rule else "Not available" for rule in rules)
    disabled = sum(rule.get("Disabled") is True for rule in rules)
    shown = (f"{len(rules)} rule{'s' if len(rules) != 1 else ''}; rule mode: "
             + ", ".join(f"{mode} ({count})" for mode, count in sorted(modes.items()))
             + (f"; {disabled} disabled" if disabled else ""))
    enforcing = policy_enforcement(record)[1]
    return shown + ("\nRule actions apply when conditions match, subject to the distribution status above"
                    if enforcing else "\nRule actions are not enforced while the policy is not enforcing, whatever "
                    "the rule mode")


def advanced_rule_status(rule):
    """Status for an AdvancedRule that has no interpretable text."""
    if "AdvancedRule" not in rule:
        return "Not available"
    value = rule["AdvancedRule"]
    if value is None:
        return "None"
    if value == {"overLimit": True}:
        return "Over the collection size limit"
    return "Not available"


def advanced_rule_gap(value):
    """Why an AdvancedRule string was not interpreted: structure limits on valid JSON, or not the documented form."""
    try:
        json.loads(value)
    except ValueError:
        return "Not interpreted: unexpected form"
    return "Not interpreted: too complex"


CELL_PART = 8_000  # well below the 32,767-character Excel cell limit and the workbook builder's 16,000 bound


def cell_parts(text):
    """Ordered parts of a long cell value; nothing is shortened."""
    text = str(text)
    return [text[start:start + CELL_PART] for start in range(0, max(1, len(text)), CELL_PART)] or [""]


def dlp_rule_coverage(snapshot):
    """complete (including a verified empty list), partial, or unavailable: what may be said about the DLP rules."""
    rules = next((source for source in snapshot.results if source.category_id == "purview:dlp-rules"), None)
    if rules is None or rules.status not in {"captured", "empty", "partial"}:
        return "unavailable"
    if rules.status == "partial":
        # Before a report group filter: rules were read even when none belongs to a selected policy.
        read = dict(snapshot.source_counts).get("purview:dlp-rules", len(rules.records))
        return "partial" if read else "unavailable"
    # A rule without a usable policy reference cannot be placed, so no policy's list of rules is known to be complete.
    return "partial" if any(_relationship_guid(rule.get("Policy")) is None for rule in rules.records) else "complete"


def dlp_workbook_introduction(snapshot):
    """What the embedded DLP workbook holds; it is called complete only when both sources were read completely."""
    policies = next(source for source in snapshot.results if source.category_id == "purview:dlp-policies")
    coverage = dlp_rule_coverage(snapshot)
    if coverage == "unavailable":
        return ("The embedded Purview_DLP.xlsx workbook contains the "
                + ("available " if policies.status == "partial" else "")
                + "DLP policy inventory, with a worksheet for locations. DLP rule information is not available, so "
                "the rules of these policies, with their conditions, actions, notifications and alerts, are not "
                "included.")
    sheets = "with worksheets for conditions and exceptions, actions, notifications and alerts, and locations."
    if coverage == "complete" and policies.status != "partial":
        return f"The embedded Purview_DLP.xlsx workbook contains the complete DLP policy and rule inventory, {sheets}"
    gaps = " and ".join(name for name, gap in (("DLP policy", policies.status == "partial"),
                                               ("DLP rule", coverage == "partial")) if gap)
    return (f"The embedded Purview_DLP.xlsx workbook contains the available DLP policies and rules, {sheets} "
            f"Some {gaps} information is not available, so the inventory may be incomplete.")


def build_purview_detail_workbook(snapshot):
    """Export selected validated DLP details with explicit policy/rule identifiers."""
    from group_excel_embed import build_multi_sheet_workbook

    sources = {result.category_id: result for result in snapshot.results}
    policies = sources.get("purview:dlp-policies")
    if not policies or not policies.records:
        return None
    rules = sources.get("purview:dlp-rules")

    def value(record, key):
        if key not in record:
            return "Not available"
        item = record[key]
        if item is None:
            return "Not set"
        if isinstance(item, dict):
            return "Not available" if item == {"invalidType": True} else "Over source field limit"
        if isinstance(item, list):
            if not item:
                return "None"
            if key in ENTRY_FIELDS:
                entries = entry_list(item)
                text = "\n".join("; ".join(f"{name}: {source_value_text(part)}" for name, part in pairs) or "Empty entry"
                                 for pairs in entries or ())
            elif key == "EnforcementPlanes":
                text = ", ".join(PLANE_NAMES.get(plane, plane) for plane in item)
            else:
                text = json.dumps(item, ensure_ascii=False, separators=(",", ":"))
            return text if len(text) <= CELL_PART else f"Over cell size ({len(text)} characters); see the Actions worksheet"
        if type(item) is bool:
            return "True" if item else "False"
        return str(item) if item != "" else "None"

    policy_rows, rule_rows, condition_rows = [], [], []
    action_rows, notification_rows, location_rows = [], [], []
    policy_by_id = {}
    for policy in policies.records:
        policy_id = value(policy, "Guid")
        policy_by_id[_relationship_guid(policy.get("Guid"))] = policy
        units, unit_ids = administrative_units(policy)
        policy_rows.append((policy_id, value(policy, "Name"), value(policy, "Priority"), value(policy, "Enabled"),
                            value(policy, "Mode"), value(policy, "IsSimulationPolicy"),
                            value(policy, "DistributionStatus"), policy_enforcement(policy)[0],
                            value(policy, "EnforcementPlanes"),
                            "\n".join(unit_ids) if unit_ids else units, value(policy, "WhenChanged"),
                            value(policy, "CreatedBy"), value(policy, "Comment")))
        for label, included, excluded in DLP_LOCATIONS:
            location_rows.append((policy_id, value(policy, "Name"), label,
                                  *dlp_location(policy, included, excluded), ""))
        summary, structured = structured_locations(policy)
        if structured:
            for path, shown in structured:
                for index, part in enumerate(cell_parts(shown), 1):
                    location_rows.append((policy_id, value(policy, "Name"), "Location details",
                                          "", "", f"{path}: {part}" if index == 1 else
                                          f"{path} (part {index}): {part}"))
        elif isinstance(policy.get("Locations"), str) and policy["Locations"]:
            parts = cell_parts(policy["Locations"])
            location_rows.extend((policy_id, value(policy, "Name"), "Location details", "", "",
                                  f"Part {index} of {len(parts)}: {part}")
                                 for index, part in enumerate(parts, 1))
        elif "Locations" in policy:
            location_rows.append((policy_id, value(policy, "Name"), "Location details", "", "",
                                  summary))
    for rule in rules.records if rules else ():
        policy_id, rule_name = value(rule, "Policy"), value(rule, "Name")
        parent = policy_by_id.get(_relationship_guid(rule.get("Policy")))
        rule_rows.append((policy_id, rule_name, value(rule, "Priority"), value(rule, "Mode"), value(rule, "Disabled"),
                          policy_enforcement(parent)[0] if parent else "Parent policy not available",
                          dlp_action_summary(rule), value(rule, "BlockAccess"), value(rule, "BlockAccessScope"),
                          value(rule, "RestrictAccess"), value(rule, "EndpointDlpRestrictions"),
                          value(rule, "RestrictWebGrounding"), value(rule, "EnforcePortalAccess"),
                          value(rule, "EncryptRMSTemplate"), value(rule, "ReportSeverityLevel"),
                          value(rule, "WhenChanged")))
        parsed = parse_documented_advanced_rule(rule.get("AdvancedRule"))
        readable = readable_condition_rows(parsed, part_size=CELL_PART) if parsed else None
        if readable and readable != (("Condition details", "", "Over supported display limit"),):
            for index, (condition, path, setting) in enumerate(readable, 1):
                condition_rows.append((policy_id, rule_name, str(index), condition, path, setting))
        elif isinstance(rule.get("AdvancedRule"), str):
            raw = rule["AdvancedRule"]
            parts = cell_parts(raw)
            gap = advanced_rule_gap(raw)
            for index, part in enumerate(parts, 1):
                condition_rows.append((policy_id, rule_name, str(index), f"Condition text ({gap.lower()})",
                                       f"Part {index} of {len(parts)}", part))
        else:
            condition_rows.append((policy_id, rule_name, "1", "Advanced rule", "",
                                   advanced_rule_status(rule)))
        for kind, activity, source, configured, details, _ in dlp_action_items(rule):
            for index, part in enumerate(cell_parts(details), 1):
                action_rows.append((policy_id, rule_name, kind, activity, source, configured,
                                    part if index == 1 else f"(continued, part {index}) {part}"))
        if "BlockAccess" not in rule:
            action_rows.append((policy_id, rule_name, "Block access", "Block access to matched content",
                                "BlockAccess", "Not available", ""))
        notification_rows.extend((policy_id, rule_name, label, setting)
                                 for label, setting in (*dlp_notification_rows(rule), *dlp_alert_rows(rule)))
    sheets = (
        ("DLP Policies", ("Policy ID", "Name", "Priority", "Enabled", "Mode", "Simulation policy",
                          "Distribution status", "Enforcement", "Enforcement planes", "Administrative units",
                          "Last modified", "Created by", "Description"), policy_rows),
        ("DLP Rules", ("Policy ID", "Rule", "Priority", "Rule mode", "Rule disabled", "Parent policy enforcement",
                       "Configured actions", "Block access", "Block access scope",
                       "Restrict access", "Endpoint restrictions", "Restrict web grounding",
                       "Enforce portal access", "Encryption template", "Severity level",
                       "Last modified"), rule_rows),
        ("Conditions & Exceptions", ("Policy ID", "Rule", "Sequence", "Condition or operator", "Nested path", "Value"), condition_rows),
        ("Actions", ("Policy ID", "Rule", "Action type", "Activity", "Setting name", "Configured action",
                     "Additional details"), action_rows),
        ("Notifications & Alerts", ("Policy ID", "Rule", "Setting", "Configuration"), notification_rows),
        ("Locations & Scope", ("Policy ID", "Policy", "Location", "Included", "Excluded", "Details"), location_rows),
    )
    coverage = dlp_rule_coverage(snapshot)
    if coverage == "unavailable":
        # Empty rule worksheets would read as "no rules exist".
        sheets = tuple(sheet for sheet in sheets if sheet[0] in {"DLP Policies", "Locations & Scope"})
    if coverage != "complete" or policies.status == "partial":
        states = {"complete": "Available", "partial": "Incomplete", "unavailable": "Not available"}
        sheets += (("Availability", ("Information", "Status"), [
            ("DLP policies", states["partial" if policies.status == "partial" else "complete"]),
            ("DLP rules", states[coverage])]),)
    return build_multi_sheet_workbook(sheets)


def relationship_counts(snapshot: PurviewSnapshot, parent_id: str, child_id: str,
                        parent_field: str, child_field: str) -> dict:
    """Join only explicit source GUIDs; absent, denied, or partial sources stay unverified."""
    sources = {item.category_id: item for item in snapshot.results}
    parent, child = sources.get(parent_id), sources.get(child_id)
    if (not parent or not child or parent.status not in {"captured", "empty"}
            or child.status not in {"captured", "empty"}):
        return {"status": "unverified", "matched": 0, "unmatched": 0}
    parent_ids = {_relationship_guid(record.get(parent_field)) for record in parent.records}
    references = []
    for record in child.records:
        value = record.get(child_field)
        if isinstance(value, list):
            references.extend(_relationship_guid(item) for item in value)
        else:
            references.append(_relationship_guid(value))
    if None in parent_ids or None in references:
        return {"status": "unverified", "matched": 0, "unmatched": 0}
    return {"status": "complete", "matched": sum(ref in parent_ids for ref in references),
            "unmatched": sum(ref not in parent_ids for ref in references)}


def _validate(selected, payload: bytes, *, live=False, verified_tenant_id=None,
              verified_operator_id=None) -> PurviewSnapshot:
    """Validate a bounded source projection; live provenance requires trusted proxy context."""
    if (not isinstance(selected, (tuple, list)) or not selected
            or any(not isinstance(key, str) for key in selected)
            or len(set(selected)) != len(selected) or any(key not in CATEGORIES for key in selected)
            or not isinstance(payload, bytes) or len(payload) > MAX_PAYLOAD_BYTES):
        raise PurviewValidationError("Invalid Purview fixture scope or size.")
    try:
        body = json.loads(payload.decode("utf-8"), object_pairs_hook=_unique_pairs)
    except (ValueError, UnicodeError):
        raise PurviewValidationError("Invalid Purview fixture encoding.") from None
    if (not isinstance(body, dict) or set(body) != {"provenance", "results"}
            or body["provenance"] != ("live" if live else "synthetic") or not isinstance(body["results"], list)
            or len(body["results"]) != len(selected)):
        raise PurviewValidationError("Purview fixtures require synthetic provenance and complete source coverage.")
    accepted = {}
    total = 0
    for item in body["results"]:
        expected = {"categoryId", "command", "capturedAt", "status", "records"}
        if live:
            expected.add("invalidRecords")
        if (not isinstance(item, dict) or set(item) != expected
                or not isinstance(item["categoryId"], str)
                or not isinstance(item["command"], str) or not isinstance(item["status"], str)
                or item["categoryId"] not in selected or item["categoryId"] in accepted
                or item["command"] != CATEGORIES[item["categoryId"]][1]
                or item["status"] not in STATUS_TEXT or not isinstance(item["records"], list)
                or not isinstance(item["capturedAt"], str) or not TIMESTAMP.fullmatch(item["capturedAt"])):
            raise PurviewValidationError("Invalid Purview source definition or status.")
        invalid_count = item["invalidRecords"] if live else 0
        if type(invalid_count) is not int or invalid_count < 0 or invalid_count > MAX_RECORDS:
            raise PurviewValidationError("Invalid Purview source coverage count.")
        try:
            captured = datetime.fromisoformat(item["capturedAt"].replace("Z", "+00:00"))
        except ValueError:
            raise PurviewValidationError("Invalid Purview collection timestamp.") from None
        if captured.utcoffset() != timezone.utc.utcoffset(captured):
            raise PurviewValidationError("Purview collection timestamp must be UTC.")
        records = item["records"]
        total += len(records) + invalid_count
        if total > MAX_RECORDS:
            raise PurviewValidationError("Purview fixture exceeds the record limit.")
        if (item["status"] == "captured" and (not records or invalid_count)
                or invalid_count and item["status"] != "partial"
                or item["status"] not in {"captured", "partial"} and records):
            raise PurviewValidationError("Purview record count conflicts with source status.")
        names = set()
        identifiers = set()
        for record in records:
            if (not isinstance(record, dict) or "Name" not in record
                    or not set(record).issubset(SOURCE_FIELDS[item["categoryId"]])
                    or not isinstance(record["Name"], str) or not SAFE_NAME.fullmatch(record["Name"])
                    or SECRET.search(record["Name"])
                    or any(not _valid_field(key, value) for key, value in record.items() if key != "Name")):
                raise PurviewValidationError("Purview structural fixture contains an unapproved property.")
            name = record["Name"].casefold()
            if name in names:
                raise PurviewValidationError("Duplicate Purview source name.")
            names.add(name)
            identifier = _guid(record.get("Guid"))
            if identifier is not None:
                if identifier in identifiers:
                    raise PurviewValidationError("Duplicate Purview source identifier.")
                identifiers.add(identifier)
        accepted[item["categoryId"]] = PurviewSourceResult(
            item["categoryId"], item["command"], captured, item["status"],
            tuple({key: record[key] for key in SOURCE_FIELDS[item["categoryId"]] if key in record}
                  for record in records), invalid_count)
    return PurviewSnapshot(tuple(accepted[key] for key in selected), verified_tenant_id, verified_operator_id)


def validate_purview_fixture(selected, payload: bytes) -> PurviewSnapshot:
    """Browser-controlled fixtures cannot claim live provenance."""
    return _validate(selected, payload)


def validate_purview_collection(selected, payload: bytes, *, verified_tenant_id: uuid.UUID,
                                verified_operator_id: uuid.UUID) -> PurviewSnapshot:
    """Only call after the authenticated proxy has verified both identities and the IPPS session."""
    if (not isinstance(verified_tenant_id, uuid.UUID) or not verified_tenant_id.int
            or not isinstance(verified_operator_id, uuid.UUID) or not verified_operator_id.int):
        raise PurviewValidationError("Verified Purview identity is required.")
    return _validate(selected, payload, live=True, verified_tenant_id=verified_tenant_id,
                     verified_operator_id=verified_operator_id)


def build_purview_section(snapshot: PurviewSnapshot):
    """Render validated Purview evidence through the shared M365 report."""
    from m365_final_config_agents import (CollectionSource, ReportCategory, ReportParagraph, ReportTable,
                              ServiceSection, add_heading, add_record_introduction, add_status, add_table,
                              add_workbook_heading)

    if not isinstance(snapshot, PurviewSnapshot):
        raise PurviewValidationError("Invalid Purview fixture snapshot.")
    live = snapshot.verified_tenant_id is not None and snapshot.verified_operator_id is not None
    source_name = "Verified delegated Microsoft Purview PowerShell" if live else SOURCE
    categories = []
    selected = {source.category_id for source in snapshot.results}
    original_counts = dict(snapshot.source_counts)
    chosen_groups = dict(snapshot.report_groups)
    shared_groups = chosen_groups.get("shared")
    detail_workbook = build_purview_detail_workbook(snapshot)
    if selected & {"purview:sensitivity-labels", "purview:label-publishing-policies"}:
        categories.append(ReportCategory("purview:information-protection", "Information Protection",
                                         (), structural=True))
    if selected & {"purview:dlp-policies", "purview:dlp-rules"}:
        categories.append(ReportCategory("purview:data-loss-prevention", "Data Loss Prevention",
                                         (), structural=True))
    for source in snapshot.results:
        if source.category_id not in CATEGORIES or source.command != CATEGORIES[source.category_id][1]:
            raise PurviewValidationError("Invalid Purview fixture source.")
        status_text = LIVE_STATUS_TEXT[source.status] if live else STATUS_TEXT[source.status]
        if (not source.records and source.category_id in original_counts
                and original_counts[source.category_id] > 0):
            status_text = ("The delegated source returned records; none matched the selected report groups."
                           if live else "The synthetic source returned records; none matched the selected report groups.")
        invalid_by_field = Counter(key for record in source.records for key, value in record.items()
                                   if value == {"invalidType": True})
        invalid_fields = sum(invalid_by_field.values())
        missing_fields = sum(key not in record for record in source.records
                             for key in SOURCE_FIELDS[source.category_id] if key != "Name")
        null_fields = sum(value is None for record in source.records for value in record.values())
        empty_fields = sum(isinstance(value, list) and not value for record in source.records
                           for value in record.values())
        action_gaps = (sum(parse_label_actions(record.get("LabelActions"))[1]
                           for record in source.records) if source.category_id == "purview:sensitivity-labels" else 0)
        scope_disagreements = (sum(label_scope(record)[1] is not None for record in source.records)
                               if source.category_id == "purview:sensitivity-labels" else 0)
        state_conflicts = (sum(label_state_conflicts(record) for record in source.records)
                           if source.category_id == "purview:sensitivity-labels" else 0)
        settingless_entries = (sum(item[2] == "Not available" for record in source.records
                                   for item in dlp_action_items(record))
                               if source.category_id == "purview:dlp-rules" else 0)
        scope_details = (tuple(sorted({detail for record in source.records
                                       if (detail := label_scope(record)[1]) and len(detail) <= 256}))
                         if source.category_id == "purview:sensitivity-labels" else ())
        unmapped_settings = (sum(1 for record in source.records
                                 for entry in classify_publishing_settings(record.get("Settings"))[1]
                                 if (parse_bracket_setting(entry) or ("",))[0] not in DEFAULT_LABEL_KEYS)
                             if source.category_id == "purview:label-publishing-policies" else 0)
        label_relation = None
        if source.category_id == "purview:label-publishing-policies":
            index = label_index(snapshot)
            references = [reference for record in source.records
                          if isinstance(record.get("Labels"), list) for reference in record["Labels"]]
            resolved = sum(resolve_label(reference, index) is not None for reference in references)
            label_relation = {"status": "evaluated" if index is not None else "not evaluated",
                              "matched": resolved, "unmatched": len(references) - resolved}
        invalid_summary = (" Field counts: " + ", ".join(f"{key}={invalid_by_field[key]}"
                                                     for key in SOURCE_FIELDS[source.category_id]
                                                     if invalid_by_field[key]) + "."
                           if invalid_fields else "")
        result = {"status": "partial" if invalid_fields and source.status == "captured" else source.status,
                  "message": f"{status_text} Records: {len(source.records)}. "
                             f"Invalid records: {source.invalid_records}. "
                             f"Invalid projected fields: {invalid_fields}.{invalid_summary} "
                             f"Missing optional fields: {missing_fields}. Null fields: {null_fields}. "
                             f"Empty returned lists: {empty_fields}. "
                             f"Uninterpreted label action entries or keys (shown as returned): {action_gaps}. "
                             f"Scope discrepancies: {scope_disagreements}. "
                             + (f"Label state conflicts (expanded flag versus label action): {state_conflicts}. "
                                if source.category_id == "purview:sensitivity-labels" else "")
                             + (f"Action entries without a setting key (kept as returned): {settingless_entries}. "
                                if source.category_id == "purview:dlp-rules" else "") +
                             f"Unmapped publishing settings: {unmapped_settings}. "
                             + ("Scope value pairs: " + "; ".join(scope_details) + ". " if scope_details else "") +
                             ("Published label references: not evaluated across selected report groups. "
                              if label_relation and (shared_groups or selected & set(chosen_groups) &
                              {"purview:sensitivity-labels", "purview:label-publishing-policies"}) else
                              "Published label references: not evaluated; Sensitivity Labels were not collected. "
                              if label_relation and label_relation["status"] != "evaluated" else
                              f"Published label references resolved by label GUID or unique label name: "
                              f"{label_relation['matched']}; unresolved: {label_relation['unmatched']}. "
                              if label_relation else "") +
                             f"Collection timestamp: {source.captured_at:%Y-%m-%d %H:%M:%S} UTC."
                             + (f" Full source records: {original_counts[source.category_id]}; "
                                f"selected report records: {len(source.records)}. "
                                f"Excluded by report filter: {original_counts[source.category_id] - len(source.records)}. "
                                f"Group filter applied after validated collection: "
                                f"{', '.join(chosen_groups.get(source.category_id, shared_groups or ()))}."
                                if source.category_id in chosen_groups or
                                (shared_groups and source.category_id in PRESENTATION_GROUPS) else
                                f" Full source records: {original_counts[source.category_id]}; "
                                f"selected associated rules: {len(source.records)}."
                                if source.category_id == "purview:dlp-rules" and
                                ("purview:dlp-policies" in chosen_groups or shared_groups) else "")}
        if source.records:
            result["data"] = list(source.records)
        parent = ("purview:information-protection" if source.category_id in
                  {"purview:sensitivity-labels", "purview:label-publishing-policies"}
                  else "purview:data-loss-prevention")
        if source.category_id == "purview:dlp-rules" and "purview:dlp-policies" in selected:
            policies = next(item for item in snapshot.results if item.category_id == "purview:dlp-policies")
            # Rules belong to their policies. Only when no policy could be read are the rules that were read listed on
            # their own, so they are not lost.
            if not source.records or policies.records or policies.status in {"captured", "empty"}:
                continue
        categories.append(ReportCategory(source.category_id, CATEGORIES[source.category_id][0],
                                         ((source.command, result),), parent=parent, source=CollectionSource(
                                             source_name, "Allowlisted source properties; missing and invalid fields remain distinct. "
                                             + DETAIL_LIMITATIONS[source.category_id])))
    if "purview:dlp-policies" in selected and "purview:dlp-rules" in selected:
        rules = next(source for source in snapshot.results if source.category_id == "purview:dlp-rules")
        rule_status = LIVE_STATUS_TEXT[rules.status] if live else STATUS_TEXT[rules.status]
        rule_relation = relationship_counts(snapshot, "purview:dlp-policies", "purview:dlp-rules", "Guid", "Policy")
        settingless = sum(item[2] == "Not available" for record in rules.records for item in dlp_action_items(record))
        rule_invalid = Counter(key for record in rules.records for key, value in record.items()
                               if value == {"invalidType": True})
        rule_result = {"status": "partial" if rule_invalid and rules.status == "captured" else rules.status,
                       "message": f"{rule_status} Records: {len(rules.records)}. "
                                  f"Invalid records: {rules.invalid_records}. "
                                  + (f"Invalid projected fields: {sum(rule_invalid.values())}. Field counts: "
                                     + ", ".join(f"{key}={count}" for key, count in sorted(rule_invalid.items()))
                                     + ". " if rule_invalid else "")
                                  + f"Action entries without a setting key (kept as returned): {settingless}. "
                                  f"Collection timestamp: {rules.captured_at:%Y-%m-%d %H:%M:%S} UTC. "
                                  f"GUID relationship: {rule_relation['status']}; matched {rule_relation['matched']}, "
                                  f"unmatched {rule_relation['unmatched']}."}
        categories = [replace(category, results=(*category.results, (rules.command, rule_result)))
                      if category.key == "purview:dlp-policies" else category for category in categories]

    def content(blocks, category, depth, table_numbers):
        # Each named label, policy or rule gets a lead-in with its name in bold once its tables are known.
        pending = []
        record_content(blocks, category, depth, table_numbers, pending)
        # Each record's tables end where the next record's heading starts; inserting from the last record keeps the
        # earlier positions valid.
        ends = [start - 1 for start, _ in pending[1:]] + [None]
        for (start, title), end in reversed(list(zip(pending, ends))):
            add_record_introduction(blocks, start, title, end)

    def record_content(blocks, category, depth, table_numbers, pending):
        if category.structural:
            return
        records = [record for command, result in category.results
                   if command == CATEGORIES[category.key][1] for record in result.get("data", ())]
        sources = {source.category_id: source for source in snapshot.results}
        labels = label_index(snapshot)

        parent_heading = next((block.value for block in reversed(blocks)
                               if getattr(block, "level", None) == depth - 1), "")
        number_match = re.match(r"^(\d+(?:\.\d+)*)\s", parent_heading)
        parent_number = number_match.group(1) if number_match else ""

        def detail_heading(index, title, group_index=None):
            suffix = f"{group_index}.{index}" if group_index is not None else str(index)
            number = f"{parent_number}.{suffix}" if parent_number else suffix
            add_heading(blocks, f"{number} {title}", depth + (group_index is not None))
            pending.append((len(blocks), title))

        def display(record, field):
            if field not in record:
                return "Not available"
            value = record[field]
            if value is None:
                return "Not set"
            if isinstance(value, dict):
                return "Over source field limit" if value == {"overLimit": True} else "Not available"
            if isinstance(value, list):
                if not value:
                    return "None"
                if field in OBJECT_LIST_FIELDS:
                    return ", ".join(item["Name"] for item in value)
                return ", ".join(value)
            if field in DATE_FIELDS and isinstance(value, str):
                try:
                    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
                    zone = (" UTC" if parsed.utcoffset() is not None and not parsed.utcoffset()
                            else f" UTC{parsed.strftime('%z')[:3]}:{parsed.strftime('%z')[3:]}"
                            if parsed.utcoffset() is not None else " (timezone not provided)")
                    return parsed.strftime("%d %b %Y, %H:%M:%S") + zone
                except ValueError:
                    return "Not available"
            return str(value)

        def client_text(value, *, switch=False):
            # Precise client statuses; the missing/null/invalid distinction is kept in the data and the internal collection record.
            if value in {"Unrecognized source scope", "Unrecognized source value"}:
                return "Not available"
            if value == "Over source field limit":
                return "Over the collection size limit"
            if switch and value in {"True", "False"}:
                return "On" if value == "True" else "Off"
            return value

        def client_value(record, field, *, switch=False):
            if field in MULTILINE_FIELDS and record.get(field, MISSING) in ("", None):
                return "None"
            shown = client_text(display(record, field), switch=switch)
            # Word starts a new line for each CR and LF, so a source CRLF is shown as one line break.
            return line_breaks(shown) if field in MULTILINE_FIELDS else shown

        def detail_table(record, detail_fields, title):
            add_table(blocks, ReportTable([(label, client_value(record, field,
                                             switch=field in BOOLEAN_FIELDS)) for label, field in detail_fields],
                                          ("Setting", "Configuration status")), title, table_numbers)

        def overview_value(record, column):
            if column == "Name" and category.key == "purview:sensitivity-labels":
                shown = record.get("DisplayName")
                return shown if isinstance(shown, str) and shown.strip() else client_value(record, "Name")
            if column == "Scope" and category.key == "purview:sensitivity-labels":
                scope = label_scope(record)[0]
                return readable_scope(scope) if scope == record.get("ContentType") else client_text(scope)
            if column == "Enabled" and category.key == "purview:dlp-policies":
                return client_value(record, "Enabled", switch=True)
            if column == "Created by":
                return client_value(record, "CreatedBy") if "CreatedBy" in SOURCE_FIELDS[category.key] else "Not available"
            if column == "Last modified":
                return client_value(record, "WhenChanged") if "WhenChanged" in SOURCE_FIELDS[category.key] else "Not available"
            if column == "Priority" and "Priority" not in SOURCE_FIELDS[category.key]:
                return "Not available"
            if column in {"Name", "Priority", "Mode"}:
                if column == "Mode" and category.key == "purview:dlp-policies":
                    value = record.get("Mode")
                    return DLP_MODE_LABELS.get(value, value) if isinstance(value, str) else client_value(record, column)
                return client_value(record, column)
            if column == "Parent Policy":
                policies = sources.get("purview:dlp-policies")
                relation = relationship_counts(snapshot, "purview:dlp-policies", category.key,
                                               "Guid", "Policy")
                if not policies or relation["status"] != "complete":
                    return "Not available"
                policy_id = _relationship_guid(record.get("Policy"))
                return next((policy["Name"] for policy in policies.records
                             if _relationship_guid(policy.get("Guid")) == policy_id), "Unmatched")
            if column == "Status" and category.key == "purview:dlp-rules":
                return rule_mode_text(record)
            return "Not available"

        grouped = grouped_presentation_records(category.key, records) if records and len(records) < 80 \
            and category.key in PRESENTATION_GROUPS else ()
        grouped_items = tuple((group_index, item_index, group_name, record, group_records)
                              for group_index, (group_name, group_records) in enumerate(grouped, 1)
                              for item_index, record in enumerate(group_records, 1))

        def start_group(group_index, group_name, group_records):
            number = f"{parent_number}.{group_index}" if parent_number else str(group_index)
            add_heading(blocks, f"{number} {group_name}", depth)
            columns = OVERVIEW_COLUMNS[category.key]
            add_table(blocks, ReportTable([tuple(overview_value(record, column) for column in columns)
                                           for record in group_records], columns,
                                          OVERVIEW_WIDTHS[category.key], kind="inventory"),
                      f"{group_name} inventory", table_numbers)

        if records:
            blocks.append(ReportParagraph("The following configurations were recorded." if live else
                                          "Below are validated synthetic records; live collection was not used."))
            if grouped:
                add_table(blocks, ReportTable([(name, str(len(items))) for name, items in grouped],
                                              ("Group", "Records"), (75, 25)),
                          f"{category.label} group summary", table_numbers)
            elif category.key == "purview:dlp-policies" and detail_workbook is not None:
                blocks.append(ReportParagraph(f"{len(records)} DLP policies are included in the selected "
                                              "report. Their inventory is in the embedded workbook."))
            else:
                columns = OVERVIEW_COLUMNS[category.key]
                add_table(blocks, ReportTable([tuple(overview_value(record, column) for column in columns)
                                               for record in records], columns,
                                              OVERVIEW_WIDTHS[category.key], kind="inventory"),
                          f"{category.label} inventory", table_numbers)
            if category.key == "purview:dlp-policies" and detail_workbook is not None:
                add_workbook_heading(blocks, "Detailed DLP Inventory", depth + 1)
                blocks.append(ReportParagraph(dlp_workbook_introduction(snapshot)))
                blocks.extend((ReportParagraph("PURVIEW_DLP_WORKBOOK_OBJECT"),
                               ReportParagraph("PURVIEW_DLP_WORKBOOK_LABEL")))
            # Other source inventories of 80+ rows use the shared table embedding.
            # DLP uses its dedicated six-sheet workbook above.
            if len(records) >= 80 and category.key != "purview:dlp-policies":
                partial = sources[category.key].status == "partial"
                blocks.append(ReportParagraph(f"The {'available' if partial else 'complete'} inventory is in the "
                                              "embedded workbook. Because of the number of records, the detailed "
                                              "settings of each record are not included in this document."))
            if len(records) < 80 and category.key == "purview:sensitivity-labels":
                for group_index, index, group_name, record, group_records in grouped_items:
                    if index == 1:
                        start_group(group_index, group_name, group_records)
                    shown = record.get("DisplayName")
                    detail_heading(index, shown if isinstance(shown, str) and shown.strip()
                                   else record["Name"], group_index)
                    scope, _ = label_scope(record)
                    action_rows, _ = parse_label_actions(record.get("LabelActions"))
                    conditions_summary, condition_rows = label_conditions(record)
                    meetings_summary, meeting_rows = meeting_settings(record)
                    main_rows = [
                        ("Name", client_value(record, "Name")),
                        ("Display name", client_value(record, "DisplayName")),
                        ("Description for users", client_value(record, "Tooltip")),
                        ("Scope", readable_scope(scope) if scope == record.get("ContentType") else client_text(scope)),
                        ("Access control", access_control_summary(record, action_rows)),
                        ("Content marking", content_marking_summary(record, action_rows)),
                        ("Auto-labeling for files and emails", conditions_summary),
                        ("Meetings settings", meetings_summary),
                    ]
                    add_table(blocks, ReportTable(main_rows, ("Setting", "Configuration status"), (38, 62)),
                              "Sensitivity label configuration", table_numbers)
                    encryption_rows = label_detail_rows(record, "Encryption", action_rows)
                    marking_rows = [(f"{part}: {label}", value) for part in ("Header", "Footer", "Watermark")
                                    for label, value in label_detail_rows(record, part, action_rows)]
                    sections = (
                        ("Encryption and Access Control", list(encryption_rows)),
                        ("Content Marking", marking_rows),
                        ("Dynamic Watermarking", [(label.removeprefix("Dynamic watermark: "), value)
                                                  for label, value in action_rows
                                                  if label.startswith("Dynamic watermark:")]),
                        ("Group and Site Protection", [(label.replace("Group protection: ", "Group: ")
                                                        .replace("Site protection: ", "Site: "), value)
                                                       for label, value in action_rows
                                                       if label.startswith(("Group protection", "Site protection"))]),
                        ("Teams Channel Protection", [(label.removeprefix("Teams channel protection: "), value)
                                                      for label, value in action_rows
                                                      if label.startswith("Teams channel protection")]),
                        ("Other Label Actions", [(label.removeprefix("Other action "), value)
                                                 for label, value in action_rows
                                                 if label.startswith("Other action ")]),
                        ("Auto-labeling Conditions", list(condition_rows)),
                        ("Meetings Settings", list(meeting_rows)))
                    for heading, selected_rows in sections:
                        if selected_rows:
                            add_heading(blocks, heading, depth + 2)
                            add_table(blocks, ReportTable([(label, client_text(value)) for label, value in selected_rows],
                                                          ("Setting", "Configuration"), (38, 62)),
                                      heading, table_numbers)
                    parent = record.get("ParentId", MISSING)
                    parent_label = resolve_label(parent, labels) if isinstance(parent, str) else None
                    is_parent = record.get("IsParent", MISSING)
                    supplementary = [("Label ID", client_value(record, "Guid")),
                                     ("Immutable ID", client_value(record, "ImmutableId")),
                                     ("Parent label", "None" if parent is None else
                                      label_display(parent_label) if parent_label else client_value(record, "ParentId")),
                                     ("Has sublabels", "Yes" if is_parent is True else "No"
                                      if is_parent is False else client_value(record, "IsParent")),
                                     *label_setting_rows(record, labels),
                                     ("Comment", client_value(record, "Comment")),
                                     ("Created by", client_value(record, "CreatedBy")),
                                     ("Created", client_value(record, "WhenCreated")),
                                     ("Last modified", client_value(record, "WhenChanged")),
                                     ("Last modified by", client_value(record, "LastModifiedBy"))]
                    if "Comment" not in record or record["Comment"] in (None, ""):
                        supplementary = [(label, value) for label, value in supplementary if label != "Comment"]
                    # Older snapshots did not project ImmutableId or IsParent: omit rather than show a gap.
                    supplementary = [(label, value) for label, value in supplementary
                                     if not (label == "Immutable ID" and "ImmutableId" not in record
                                             or label == "Has sublabels" and "IsParent" not in record)]
                    add_heading(blocks, "Administrative Metadata", depth + 2)
                    add_table(blocks, ReportTable(supplementary, ("Setting", "Configuration"), (38, 62)),
                              "Sensitivity label administrative details", table_numbers)
            elif len(records) < 80 and category.key == "purview:label-publishing-policies":
                for group_index, index, group_name, record, group_records in grouped_items:
                    if index == 1:
                        start_group(group_index, group_name, group_records)
                    detail_heading(index, record["Name"], group_index)
                    add_heading(blocks, "Policy Overview", depth + 2)
                    detail_table(record, (("Name", "Name"), ("Priority", "Priority"),
                                          ("Created by", "CreatedBy"),
                                          ("Created", "WhenCreated"),
                                          ("Last modified", "WhenChanged"),
                                          ("Administrative comment", "Comment")),
                                 "Publishing policy overview")
                    add_heading(blocks, "Published Labels", depth + 2)
                    published = record.get("Labels", MISSING)
                    if isinstance(published, list) and published:
                        rows = []
                        for number, reference in enumerate(published, 1):
                            match = resolve_label(reference, labels)
                            identifier = (_guid(match.get("Guid")) if match else None) or _guid(reference)
                            rows.append((str(number), label_display(match) if match else reference, reference,
                                         identifier or "Not available"))
                        add_table(blocks, ReportTable(rows, ("No", "Published label", "Label reference",
                                                             "Label ID"), (8, 30, 28, 34), kind="inventory"),
                                  "Published labels", table_numbers)
                    else:
                        add_status(blocks, "None" if published in ([], None) else "Not available")
                    add_heading(blocks, "Administrative Units", depth + 2)
                    # PolicyRBACScopes: assigned administrative unit object IDs (names are not resolved). An empty
                    # assignment list does not establish organization-wide scope.
                    units, unit_ids = administrative_units(record)
                    if unit_ids:
                        add_table(blocks, ReportTable([(str(number), unit) for number, unit in enumerate(unit_ids, 1)],
                                                      ("No", "Administrative unit ID"), (10, 90), kind="inventory"),
                                  "Assigned administrative units", table_numbers)
                    else:
                        add_status(blocks, units)
                    add_heading(blocks, "Policy Assignments", depth + 2)
                    if "ExchangeLocation" in record or "ExchangeLocationException" in record:
                        def entries(field):
                            value = record.get(field, MISSING)
                            if isinstance(value, list):
                                return "\n".join(item["Name"] for item in value) if value else "None"
                            return "Not available"
                        add_table(blocks, ReportTable([("Exchange mailboxes and groups", entries("ExchangeLocation"),
                                                        entries("ExchangeLocationException"))],
                                                      ("Assignment", "Included", "Excluded"), (32, 34, 34)),
                                  "Policy assignments", table_numbers)
                    else:
                        add_status(blocks, "Not available")
                    setting_states, other_settings = classify_publishing_settings(record.get("Settings"))
                    add_heading(blocks, "Policy Settings", depth + 2)
                    if isinstance(record.get("Settings"), list):
                        add_table(blocks, ReportTable([
                            (label, "On" if setting_states.get(key) is True else
                             "Off" if setting_states.get(key) is False else "Not available")
                            for key, label in (*PUBLISHING_SWITCHES, *PUBLISHING_EXTRA_SWITCHES)
                            if key in setting_states or (key, label) in PUBLISHING_SWITCHES],
                            ("Setting", "Configuration status"), (48, 52)),
                            "Publishing policy settings", table_numbers)
                    else:
                        add_status(blocks, "Not available")
                    add_heading(blocks, "Default Settings", depth + 2)
                    add_table(blocks, ReportTable(list(publishing_defaults(record.get("Settings"), labels)),
                                                  ("Setting", "Configuration status"), (48, 52)),
                              "Default label settings", table_numbers)
                    additional = []
                    for entry in other_settings:
                        pair = parse_bracket_setting(entry)
                        if pair and pair[0] in DEFAULT_LABEL_KEYS:
                            continue
                        additional.append((pair[0], pair[1] or "None") if pair else ("Other entry", entry))
                    if additional:
                        add_heading(blocks, "Additional Policy Settings", depth + 2)
                        add_table(blocks, ReportTable(additional, ("Setting", "Value"), (40, 60)),
                                  "Additional publishing policy settings", table_numbers)
            elif len(records) < 80 and category.key == "purview:dlp-policies":
                rules = sources.get("purview:dlp-rules")
                rule_coverage = dlp_rule_coverage(snapshot)
                for group_index, index, group_name, record, group_records in grouped_items:
                    if index == 1:
                        start_group(group_index, group_name, group_records)
                    detail_heading(index, record["Name"], group_index)
                    add_heading(blocks, "Policy Overview", depth + 2)
                    overview_rows = [(label, client_value(record, field)) for label, field in (
                        ("Name", "Name"), ("Priority", "Priority"), ("Policy ID", "Guid"), ("Description", "Comment"),
                        ("Created by", "CreatedBy"), ("Last modified", "WhenChanged"))]
                    if "PolicyRBACScopes" in record:
                        units, unit_ids = administrative_units(record)
                        overview_rows.append(("Administrative units", "\n".join(unit_ids) if unit_ids else units))
                    if "EnforcementPlanes" in record:
                        planes = record["EnforcementPlanes"]
                        overview_rows.append(("Enforcement planes", ", ".join(PLANE_NAMES.get(plane, plane) for plane in planes)
                                              if isinstance(planes, list)
                                              and planes else "None" if planes in (None, [], "")
                                              else source_value_text(planes) if not isinstance(planes, dict)
                                              else "Not available"))
                    add_table(blocks, ReportTable(overview_rows, ("Setting", "Configuration status")),
                              "DLP policy overview", table_numbers)
                    if any(field in record for _, included, excluded in DLP_LOCATIONS
                           for field in (included, excluded) if field):
                        add_heading(blocks, "Location & Scope", depth + 2)
                        add_table(blocks, ReportTable([
                            (label, *dlp_location(record, included, excluded))
                            for label, included, excluded in DLP_LOCATIONS
                            if label != "Power BI" or included in record],
                            ("Location", "Included", "Excluded"), (28, 36, 36)), "DLP policy locations", table_numbers)
                        if "Locations" in record:
                            structured, structured_rows = structured_locations(record)
                            add_table(blocks, ReportTable([("Location details", structured + (
                                "; details are in the Locations & Scope worksheet of Purview_DLP.xlsx"
                                if detail_workbook and structured_rows
                                else ""))], ("Setting", "Configuration")), "DLP location details", table_numbers)
                    policy_id = _relationship_guid(record.get("Guid"))
                    matched = ([rule for rule in rules.records if _relationship_guid(rule.get("Policy")) == policy_id]
                               if rules and policy_id is not None else [])
                    if matched or rule_coverage == "complete" and policy_id is not None:
                        if matched:
                            add_heading(blocks, "Summary of DLP Rules", depth + 2)
                            add_table(blocks, ReportTable([(rule["Name"], client_value(rule, "Priority"),
                                                            rule_mode_text(rule), dlp_action_summary(rule),
                                                            client_value(rule, "WhenChanged"))
                                                           for rule in matched],
                                                          ("Rule", "Priority", "Rule mode", "Configured actions",
                                                           "Last modified"), (24, 10, 16, 30, 20)),
                                      "Associated DLP rules", table_numbers)
                            if rule_coverage != "complete":
                                blocks.append(ReportParagraph("Some DLP rule information is not available, so this "
                                                              "list may be incomplete."))
                            condition_rows, action_rows, notification_rows, incident_rows = [], [], [], []
                            property_rows = []
                            for rule in matched:
                                parsed_rule = parse_documented_advanced_rule(rule.get("AdvancedRule"))
                                if parsed_rule:
                                    condition_rows.extend((rule["Name"], name.strip(), readable_condition_path(path),
                                                           client_text(value))
                                                          for name, path, value in readable_condition_rows(parsed_rule))
                                elif isinstance(rule.get("AdvancedRule"), str):
                                    gap = advanced_rule_gap(rule["AdvancedRule"])
                                    condition_rows.append((rule["Name"], "Advanced condition", "",
                                                           f"{gap}; the complete text is in Purview_DLP.xlsx"
                                                           if detail_workbook else gap))
                                elif "AdvancedRule" in rule:
                                    condition_rows.append((rule["Name"], "Advanced condition", "",
                                                           advanced_rule_status(rule)))
                                configured = dlp_configured_actions(rule)
                                action_rows.extend((rule["Name"], activity, value) for activity, value in configured)
                                if not configured:
                                    action_rows.append((rule["Name"], "Configured actions", dlp_action_summary(rule)))
                                property_rows.extend((rule["Name"], label, value)
                                                     for label, value in dlp_returned_property_rows(rule))
                                notification_rows.extend((rule["Name"], label, value)
                                                         for label, value in dlp_notification_rows(rule))
                                incident_rows.extend((rule["Name"], label, value)
                                                     for label, value in dlp_alert_rows(rule))
                            if condition_rows:
                                add_heading(blocks, "Conditions & Exceptions", depth + 2)
                                if len(condition_rows) > 8 and detail_workbook:
                                    blocks.append(ReportParagraph(
                                        f"See the Conditions & Exceptions worksheet in Purview_DLP.xlsx for the "
                                        f"detailed rule conditions ({len(condition_rows)} entries)."))
                                else:
                                    add_table(blocks, ReportTable(condition_rows, ("Rule", "Condition", "Setting",
                                                                                   "Configuration"),
                                                                  (22, 26, 24, 28)), "DLP rule conditions", table_numbers)
                            if action_rows:
                                add_heading(blocks, "Actions", depth + 2)
                                blocks.append(ReportParagraph(
                                    "Configured actions take effect only when the policy enforces them; see "
                                    "Policy Mode."))
                                if len(action_rows) > 24 and detail_workbook:
                                    blocks.append(ReportParagraph(
                                        f"{len(action_rows)} configured actions across {len(matched)} rules are "
                                        "summarized in the rule summary above; the complete detail is in the "
                                        "Actions worksheet of Purview_DLP.xlsx."))
                                else:
                                    add_table(blocks, ReportTable(action_rows, ("Rule", "Activity",
                                                                                "Configured action"), (28, 44, 28)),
                                              "DLP rule actions", table_numbers)
                            if property_rows:
                                add_heading(blocks, "Additional Rule Properties", depth + 2)
                                blocks.append(ReportParagraph(
                                    f"{PORTAL_PROPERTY}: {PORTAL_NOTE[0].lower()}{PORTAL_NOTE[1:]}. It is not a configured action."))
                                if len(property_rows) > 24 and detail_workbook:
                                    blocks.append(ReportParagraph(
                                        f"{len(property_rows)} values are listed in the Actions worksheet "
                                        "of Purview_DLP.xlsx."))
                                else:
                                    add_table(blocks, ReportTable(property_rows, ("Rule", "Property",
                                                                                  "Value"), (28, 44, 28)),
                                              "DLP additional rule properties", table_numbers)
                            for heading, rows, caption in (
                                ("User Notifications", notification_rows, "DLP rule notifications"),
                                ("Incident Reports & Alerts", incident_rows, "DLP rule reports and alerts")):
                                if rows:
                                    add_heading(blocks, heading, depth + 2)
                                    add_table(blocks, ReportTable(rows, ("Rule", "Setting", "Configuration"),
                                                                  (28, 32, 40)), caption, table_numbers)
                        else:
                            add_status(blocks, "No DLP rules found for this policy")
                    else:
                        add_status(blocks, "DLP rule information is not available")
                    add_heading(blocks, "Policy Mode", depth + 2)
                    mode_rows = [("Policy mode", overview_value(record, "Mode")),
                                 ("Enabled", client_value(record, "Enabled", switch=True))]
                    if "IsSimulationPolicy" in record:
                        simulated = record["IsSimulationPolicy"]
                        mode_rows.append(("Simulation policy", "Yes" if simulated is True else "No" if simulated is False
                                          else client_value(record, "IsSimulationPolicy")))
                    mode_rows += [("Distribution status", client_value(record, "DistributionStatus")),
                                  ("Enforcement", policy_enforcement(record)[0])]
                    state = rule_state_summary(record, matched)
                    if state:
                        mode_rows.append(("Rules", state))
                    add_table(blocks, ReportTable(mode_rows, ("Setting", "Configuration"), (38, 62)),
                              "DLP policy mode", table_numbers)
            elif len(records) < 80 and category.key == "purview:dlp-rules":
                for index, record in enumerate(records, 1):
                    detail_heading(index, record["Name"])
                    detail_table(record, (("Name", "Name"), ("Parent policy GUID", "Policy"),
                                          ("Priority", "Priority")), "DLP rule verified configuration")
        elif (category.key in chosen_groups or shared_groups and category.key in PRESENTATION_GROUPS) \
                and original_counts.get(category.key, 0):
            shared_titles = {"general": "General", "m4d": "M4D", "demo": "Demo", "mdv": "MDV",
                             "copilot-workshop": "Copilot Workshop", "data-ai": "Data AI",
                             "other-tagged": "Other Tagged"}
            selected_names = ", ".join(shared_titles.get(identifier, identifier.replace("-", " ").title())
                                       for identifier in chosen_groups.get(category.key, shared_groups or ()))
            count = original_counts[category.key]
            blocks.append(ReportParagraph(f"No {category.label} matched the selected {selected_names} "
                                          f"group{'s' if ',' in selected_names else ''}. "
                                          f"{count} record{'s were' if count != 1 else ' was'} found "
                                          "in the tenant."))

    return ServiceSection("purview", "Microsoft Purview", tuple(categories),
                          CollectionSource(source_name, "Four verified delegated read commands." if live
                                           else "Synthetic structural fixture; no tenant was queried."),
                          add_content=content,
                          embedded_workbooks=(("Purview_DLP.xlsx", "PURVIEW_DLP_WORKBOOK_OBJECT",
                                               "PURVIEW_DLP_WORKBOOK_LABEL", detail_workbook),)
                          if detail_workbook is not None else ())


def build_purview_fixture_section(snapshot: PurviewSnapshot):
    """Retain the established offline fixture entry point."""
    return build_purview_section(snapshot)
