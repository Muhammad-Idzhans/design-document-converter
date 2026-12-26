"""Defender for Office 365 source contract and initial delegated-collector validation."""

import json
import re
from dataclasses import dataclass
from datetime import datetime, timezone
from uuid import UUID


SERVICE_ID = "defender"
MAX_RECORDS = 2_000
MAX_PAYLOAD_BYTES = 7 * 1024 * 1024
MAX_VALUES = 60_000
SOURCE = "Synthetic Microsoft Defender for Office 365 fixture"
LIVE_SOURCE = "Delegated Exchange Online PowerShell"
INITIAL_COMMANDS = {
    "defender:anti-spam": ("Get-HostedContentFilterPolicy", "Get-HostedContentFilterRule"),
    "defender:dkim": ("Get-DkimSigningConfig",),
    "defender:connection-filter": ("Get-HostedConnectionFilterPolicy",),
    "defender:outbound-anti-spam": ("Get-HostedOutboundSpamFilterPolicy", "Get-HostedOutboundSpamFilterRule"),
    "defender:anti-phishing": ("Get-AntiPhishPolicy", "Get-AntiPhishRule"),
    "defender:anti-malware": ("Get-MalwareFilterPolicy", "Get-MalwareFilterRule"),
    "defender:safe-attachments": ("Get-SafeAttachmentPolicy", "Get-SafeAttachmentRule"),
    "defender:safe-links": ("Get-SafeLinksPolicy", "Get-SafeLinksRule"),
    "defender:tenant-allow-block-list": (
        "Get-TenantAllowBlockListItems:Sender", "Get-TenantAllowBlockListItems:Url",
        "Get-TenantAllowBlockListItems:FileHash", "Get-TenantAllowBlockListItems:IP"),
}
# Client-facing labels of the live categories (also used for a section that is Not available in combined generation).
LIVE_CATEGORY_LABELS = {"defender:anti-spam": "Inbound Anti-Spam",
                        "defender:connection-filter": "Connection Filtering",
                        "defender:outbound-anti-spam": "Outbound Anti-Spam",
                        "defender:anti-phishing": "Anti-Phishing",
                        "defender:anti-malware": "Anti-Malware",
                        "defender:safe-attachments": "Safe Attachments",
                        "defender:safe-links": "Safe Links",
                        "defender:tenant-allow-block-list": "Tenant Allow/Block List",
                        "defender:dkim": "DKIM Configuration"}
RECIPIENT_LIMIT_FIELDS = frozenset({"RecipientLimitExternalPerHour", "RecipientLimitInternalPerHour", "RecipientLimitPerDay"})
# Order follows the rows in the human-written inbound policy summary where the
# existing, allowlisted PowerShell property has an established equivalent.
INBOUND_REFERENCE_FIELDS = (
    ("BulkSpamAction", "Bulk email spam action"),
    ("BulkThreshold", "Bulk email threshold"),
    ("MarkAsSpamEmptyMessages", "Empty messages"),
    ("MarkAsSpamJavaScriptInHtml", "JavaScript or VBScript in HTML"),
    ("MarkAsSpamObjectTagsInHtml", "Object tags in HTML"),
    ("MarkAsSpamFramesInHtml", "Frame or iframe tags in HTML"),
    ("MarkAsSpamFormTagsInHtml", "Form tags in HTML"),
    ("MarkAsSpamWebBugsInHtml", "Web bugs in HTML"),
    ("MarkAsSpamSpfRecordHardFail", "SPF record: hard fail"),
    ("MarkAsSpamFromAddressAuthFail", "Conditional Sender ID filtering: hard fail"),
)
CONNECTION_REFERENCE_FIELDS = (
    ("IPAllowList", "IP Allow List"),
    ("IPBlockList", "IP Block List"),
    ("EnableSafeList", "Safe list"),
)
OUTBOUND_REFERENCE_FIELDS = (
    ("AutoForwardingMode", "Automatic external forwarding mode"),
    ("RecipientLimitExternalPerHour", "External recipients per hour"),
    ("RecipientLimitInternalPerHour", "Internal recipients per hour"),
    ("RecipientLimitPerDay", "Recipients per day"),
    ("ActionWhenThresholdReached", "Action when recipient limit is reached"),
    ("BccSuspiciousOutboundMail", "Bcc suspicious outbound email"),
    ("BccSuspiciousOutboundAdditionalRecipients", "Additional Bcc recipients"),
    ("NotifyOutboundSpam", "Notify about suspicious outbound email"),
    ("NotifyOutboundSpamRecipients", "Notification recipients"),
)
PHISHING_REFERENCE_FIELDS = (
    ("PhishThresholdLevel", "Phishing threshold"),
    ("EnableTargetedUserProtection", "User impersonation protection"),
    ("EnableOrganizationDomainsProtection", "Owned-domain impersonation protection"),
    ("EnableTargetedDomainsProtection", "Specified-domain impersonation protection"),
    ("EnableMailboxIntelligence", "Mailbox intelligence"),
    ("EnableMailboxIntelligenceProtection", "Mailbox intelligence impersonation protection"),
    ("EnableSpoofIntelligence", "Spoof intelligence"),
    ("TargetedUserProtectionAction", "User impersonation action"),
    ("TargetedDomainProtectionAction", "Domain impersonation action"),
    ("MailboxIntelligenceProtectionAction", "Mailbox intelligence action"),
    ("AuthenticationFailAction", "Spoof authentication failure action"),
    ("HonorDmarcPolicy", "Honor sender DMARC policy"),
    ("DmarcQuarantineAction", "DMARC quarantine action"),
    ("DmarcRejectAction", "DMARC reject action"),
    ("EnableFirstContactSafetyTips", "First contact safety tip"),
    ("EnableSimilarUsersSafetyTips", "User impersonation safety tip"),
    ("EnableSimilarDomainsSafetyTips", "Domain impersonation safety tip"),
    ("EnableUnusualCharactersSafetyTips", "Unusual characters safety tip"),
    ("EnableUnauthenticatedSender", "Unauthenticated sender indicator"),
    ("EnableViaTag", "Via tag"),
)
MALWARE_REFERENCE_FIELDS = (
    ("EnableFileFilter", "Enable the common attachments filter"),
    ("FileTypeAction", "Action when listed file types are found"),
    ("ZapEnabled", "Enable zero-hour auto purge for malware"),
    ("EnableInternalSenderAdminNotifications", "Notify an admin about undelivered messages from internal senders"),
    ("EnableExternalSenderAdminNotifications", "Notify an admin about undelivered messages from external senders"),
    ("CustomNotifications", "Customize notifications"),
    ("QuarantineTag", "Quarantine policy"),
)
ATTACHMENT_REFERENCE_FIELDS = (
    ("Enable", "Safe Attachments protection"),
    ("Action", "Action for detected attachments"),
    ("Redirect", "Redirect detected attachments"),
    ("RedirectAddress", "Redirect recipient"),
    ("QuarantineTag", "Quarantine policy"),
)
LINKS_REFERENCE_FIELDS = (
    ("EnableSafeLinksForEmail", "Safe Links for email"),
    ("EnableSafeLinksForTeams", "Safe Links for Teams"),
    ("EnableSafeLinksForOffice", "Safe Links for Office applications"),
    ("ScanUrls", "URL scanning"),
    ("DeliverMessageAfterScan", "Wait for URL scanning before delivery"),
    ("EnableForInternalSenders", "Protection for internal messages"),
    ("TrackClicks", "Track user clicks"),
    ("AllowClickThrough", "Allow click-through"),
    ("DisableUrlRewrite", "Disable URL rewriting"),
    ("DoNotRewriteUrls", "URLs excluded from rewriting"),
    ("EnableOrganizationBranding", "Organization branding"),
)
STATUS_SWITCH_FIELDS = frozenset({
    "EnableSafeList", "BccSuspiciousOutboundMail", "NotifyOutboundSpam",
    "EnableFileFilter", "ZapEnabled", "EnableInternalSenderAdminNotifications",
    "EnableExternalSenderAdminNotifications", "CustomNotifications", "Enable", "Redirect",
    "EnableSafeLinksForEmail", "EnableSafeLinksForTeams", "EnableSafeLinksForOffice",
    "ScanUrls", "DeliverMessageAfterScan", "EnableForInternalSenders", "TrackUserClicks",
    "TrackClicks", "AllowClickThrough", "DisableUrlRewrite",
    "EnableOrganizationBranding",
}) | frozenset(field for field, _ in PHISHING_REFERENCE_FIELDS if field.startswith("Enable") or field == "HonorDmarcPolicy")


def configuration_status(field, value):
    """Format only actual Boolean switch values in primary status tables."""
    if field in STATUS_SWITCH_FIELDS and type(value) is bool:
        return "On" if value else "Off"
    if isinstance(value, list) and value:
        return "See additional details"
    return defender_display(field, value)


def inbound_status(field, value):
    """Present only documented inbound action and ASF codes in readable form."""
    if field == "BulkSpamAction" and isinstance(value, str):
        labels = {"MoveToJmf": "Move message to Junk Email folder",
                  "Quarantine": "Quarantine message"}
        if value in labels:
            # Only documented codes are replaced; any other value is shown exactly as collected.
            return labels[value]
    if field.startswith("MarkAsSpam") and isinstance(value, bool):
        return "On" if value else "Off"
    return defender_display(field, value)


def defender_display(field, value):
    """Explain verified source values without changing the collected record."""
    from m365_final_config_agents import observed_value

    if value == [] or value == "":
        return "None"
    meanings = {
        "MoveToJmf": "Move message to Junk Email folder",
        "NoAction": "No additional action",
        "BlockUserForToday": "Block sender from sending until the following day",
    }
    if isinstance(value, str) and value in meanings and (field.endswith("Action")
            or field.startswith("MarkAsSpam") or field == "ActionWhenThresholdReached"):
        return meanings[value]
    return observed_value(value)


def relationship_coverage(item):
    """Describe exact custom-rule joins without inferring preset effectiveness."""
    if item.issue == "unmatched_rule":
        return "The policy of this rule was not found"
    if item.issue == "rule_source_incomplete":
        return "Rule information is not available"
    if item.issue == "policy_source_incomplete":
        return "Policy information is not available"
    if item.rules:
        return "Applied by custom rule"
    kind = item.policy.get("Kind")
    return ("Default policy" if item.policy.get("IsDefault") is True or kind == "default" else
            "Applied by preset security policy" if kind == "preset" else
            "Built-in protection" if kind == "built_in" else "No custom rule")


def relationship_rows(relationships):
    """(policy, rules, relationship) rows; a source that was not read completely never reads as no rule or no policy."""
    return [(item.policy["Name"] if item.policy else
             next(rule[RULE_POLICY_FIELDS[command][1]] for rule in item.rules for command in RULE_POLICY_FIELDS
                  if RULE_POLICY_FIELDS[command][0] == item.policy_command),
             ", ".join(rule["Name"] for rule in item.rules) or
             ("Not available" if item.issue == "rule_source_incomplete" else "No custom rule"),
             relationship_coverage(item)) for item in relationships]


def policy_class(policy):
    """The classification Microsoft documents for the returned properties: IsDefault, preset type and built-in protection."""
    from m365_final_config_agents import NOT_RETURNED

    kind = policy.get("Kind")
    if policy.get("IsDefault") is True:
        return "Default"
    if kind == "preset":
        preset = policy.get("RecommendedPolicyType")
        return f"{preset} preset" if preset in ("Standard", "Strict") else "Preset"
    if kind:
        return {"built_in": "Built-in protection"}.get(kind, str(kind).capitalize())
    return "Non-default" if policy.get("IsDefault") is False else NOT_RETURNED


def rule_enabled(rule):
    """True or False from Enabled, or from State, where Exchange Online reports the same setting as text."""
    from m365_final_config_agents import NOT_RETURNED, observed_value

    if rule.get("Enabled") is None and rule.get("State") in ("Enabled", "Disabled"):
        return str(rule["State"] == "Enabled")
    return observed_value(rule["Enabled"]) if "Enabled" in rule else NOT_RETURNED


def inbound_policy_enabled(policy, relationships):
    """The default anti-spam policy is always enabled and a custom policy is enabled or disabled by its rule (Microsoft
    Learn, Configure anti-spam policies); any other missing value stays Not available."""
    from m365_final_config_agents import NOT_RETURNED, observed_value

    if policy.get("IsDefault") is True:
        return "True"
    if policy.get("Enabled") is not None:
        return observed_value(policy["Enabled"])
    states = {rule_enabled(rule) for item in relationships if item.policy is policy for rule in item.rules}
    return states.pop() if len(states) == 1 else NOT_RETURNED


def display_record_fields(record):
    return {field: defender_display(field, value) if value == [] or not isinstance(value, (dict, list))
            else value for field, value in record.items()}
TAB_LIST_TYPES = ("Sender", "Url", "FileHash", "IP")
INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
SECRET = re.compile(
    r"\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+"
    r"|-----BEGIN [A-Z ]*PRIVATE KEY-----"
    r"|\b(?:password|passwd|pwd|client[_ -]?secret|account[_ -]?key|"
    r"(?:access|refresh|id|auth)[_ -]?token)\s*[:=]\s*\S", re.IGNORECASE,
)
SENSITIVE_KEY = re.compile(r"(?:password|passwd|pwd|secret|credential|privatekey|access[_-]?token|refresh[_-]?token|id[_-]?token)", re.IGNORECASE)

# A source is an individual read, so a denied rule read does not erase policies.
# Preset/built-in rules are retained as independent source records; they are not
# assumed to have the same one-policy/one-rule shape as custom policy families.
CATEGORIES = {
    "defender:anti-spam": ("Anti-Spam", (
        "Get-HostedContentFilterPolicy", "Get-HostedContentFilterRule",
        "Get-HostedConnectionFilterPolicy", "Get-HostedOutboundSpamFilterPolicy",
        "Get-HostedOutboundSpamFilterRule", "Get-EOPProtectionPolicyRule")),
    "defender:anti-phishing": ("Anti-Phishing", (
        "Get-AntiPhishPolicy", "Get-AntiPhishRule", "Get-EOPProtectionPolicyRule")),
    "defender:anti-malware": ("Anti-Malware", (
        "Get-MalwareFilterPolicy", "Get-MalwareFilterRule", "Get-EOPProtectionPolicyRule")),
    "defender:safe-attachments": ("Safe Attachments", (
        "Get-SafeAttachmentPolicy", "Get-SafeAttachmentRule", "Get-ATPBuiltInProtectionRule",
        "Get-ATPProtectionPolicyRule")),
    "defender:safe-links": ("Safe Links", (
        "Get-SafeLinksPolicy", "Get-SafeLinksRule", "Get-ATPBuiltInProtectionRule",
        "Get-ATPProtectionPolicyRule")),
    "defender:tenant-allow-block-list": ("Tenant Allow/Block List", (
        "Get-TenantAllowBlockListItems:Sender", "Get-TenantAllowBlockListItems:Url",
        "Get-TenantAllowBlockListItems:FileHash", "Get-TenantAllowBlockListItems:IP",
        "Get-TenantAllowBlockListSpoofItems")),
    "defender:dkim": ("DKIM Configuration", ("Get-DkimSigningConfig",)),
}
PREPARED_CATEGORIES = {
    "defender:connection-filter": ("Connection Filtering", INITIAL_COMMANDS["defender:connection-filter"]),
    "defender:outbound-anti-spam": ("Outbound Anti-Spam", INITIAL_COMMANDS["defender:outbound-anti-spam"]),
}
AVAILABLE_CATEGORIES = CATEGORIES | PREPARED_CATEGORIES

# The named policy-reference property on each custom rule is the only automatic
# join key. A policy name is preserved independently of the rule name.
RULE_POLICY_FIELDS = {
    "Get-HostedContentFilterRule": ("Get-HostedContentFilterPolicy", "HostedContentFilterPolicy"),
    "Get-HostedOutboundSpamFilterRule": ("Get-HostedOutboundSpamFilterPolicy", "HostedOutboundSpamFilterPolicy"),
    "Get-AntiPhishRule": ("Get-AntiPhishPolicy", "AntiPhishPolicy"),
    "Get-MalwareFilterRule": ("Get-MalwareFilterPolicy", "MalwareFilterPolicy"),
    "Get-SafeAttachmentRule": ("Get-SafeAttachmentPolicy", "SafeAttachmentPolicy"),
    "Get-SafeLinksRule": ("Get-SafeLinksPolicy", "SafeLinksPolicy"),
}
POLICY_COMMANDS = frozenset({
    "Get-HostedContentFilterPolicy", "Get-HostedConnectionFilterPolicy",
    "Get-HostedOutboundSpamFilterPolicy", "Get-AntiPhishPolicy",
    "Get-MalwareFilterPolicy", "Get-SafeAttachmentPolicy", "Get-SafeLinksPolicy",
})
SPECIAL_COMMANDS = frozenset({
    "Get-EOPProtectionPolicyRule", "Get-ATPBuiltInProtectionRule",
    "Get-ATPProtectionPolicyRule",
    "Get-TenantAllowBlockListSpoofItems", "Get-DkimSigningConfig",
})

# These are a deliberately small first allowlist, not a claim that every
# returned PowerShell property or licensed feature has been live verified.
SETTINGS = {
    "Get-HostedContentFilterPolicy": frozenset({
        "BulkThreshold", "BulkSpamAction", "SpamAction", "HighConfidenceSpamAction",
        "PhishSpamAction", "HighConfidencePhishAction", "EnableRegionBlockList",
        "RegionBlockList", "EnableLanguageBlockList", "LanguageBlockList",
        "MarkAsSpamEmptyMessages", "MarkAsSpamJavaScriptInHtml",
        "MarkAsSpamFramesInHtml", "MarkAsSpamObjectTagsInHtml",
        "MarkAsSpamFormTagsInHtml", "MarkAsSpamWebBugsInHtml",
        "MarkAsSpamSpfRecordHardFail", "MarkAsSpamFromAddressAuthFail",
    }),
    "Get-HostedConnectionFilterPolicy": frozenset({
        "IPAllowList", "IPBlockList", "EnableSafeList",
    }),
    "Get-HostedOutboundSpamFilterPolicy": frozenset({
        "AutoForwardingMode",
        "RecipientLimitExternalPerHour", "RecipientLimitInternalPerHour",
        "RecipientLimitPerDay", "ActionWhenThresholdReached",
        "BccSuspiciousOutboundMail", "BccSuspiciousOutboundAdditionalRecipients",
        "NotifyOutboundSpam", "NotifyOutboundSpamRecipients",
    }),
    "Get-AntiPhishPolicy": frozenset({
        "PhishThresholdLevel", "EnableSpoofIntelligence", "EnableTargetedUserProtection",
        "TargetedUsersToProtect", "EnableTargetedDomainsProtection",
        "TargetedDomainsToProtect", "EnableMailboxIntelligence",
        "EnableMailboxIntelligenceProtection", "AuthenticationFailAction",
        "MailboxIntelligenceProtectionAction", "EnableFirstContactSafetyTips",
        "EnableUnauthenticatedSender", "EnableViaTag", "EnableOrganizationDomainsProtection",
        "ExcludedSenders", "ExcludedDomains", "TargetedUserProtectionAction",
        "TargetedDomainProtectionAction", "HonorDmarcPolicy", "DmarcQuarantineAction",
        "DmarcRejectAction", "SpoofQuarantineTag", "TargetedUserQuarantineTag",
        "TargetedDomainQuarantineTag", "MailboxIntelligenceQuarantineTag",
        "EnableSimilarUsersSafetyTips", "EnableSimilarDomainsSafetyTips",
        "EnableUnusualCharactersSafetyTips",
    }),
    "Get-MalwareFilterPolicy": frozenset({
        "EnableFileFilter", "FileTypes", "ZapEnabled", "EnableInternalSenderAdminNotifications",
        "EnableExternalSenderAdminNotifications", "CustomNotifications",
        "QuarantineTag", "AdminDisplayName", "AdminEmailAddress", "FileTypeAction",
        "InternalSenderAdminAddress", "ExternalSenderAdminAddress",
    }),
    "Get-SafeAttachmentPolicy": frozenset({
        "Enable", "Action", "Redirect", "RedirectAddress", "QuarantineTag",
    }),
    "Get-SafeLinksPolicy": frozenset({
        "EnableSafeLinksForEmail", "EnableSafeLinksForTeams", "EnableSafeLinksForOffice",
        "TrackClicks", "TrackUserClicks", "AllowClickThrough", "ScanUrls",
        "DeliverMessageAfterScan", "EnableForInternalSenders", "DisableUrlRewrite",
        "DoNotRewriteUrls", "EnableOrganizationBranding", "QuarantineTag",
    }),
}
RULE_FIELDS = frozenset({
    "SentTo", "SentToMemberOf", "RecipientDomainIs", "ExceptIfSentTo",
    "ExceptIfSentToMemberOf", "ExceptIfRecipientDomainIs", "Comments",
})
OUTBOUND_RULE_FIELDS = frozenset({
    "From", "FromMemberOf", "SenderDomainIs", "ExceptIfFrom",
    "ExceptIfFromMemberOf", "ExceptIfSenderDomainIs", "Comments", "State",
})
PRESET_FIELDS = frozenset({
    "SentTo", "SentToMemberOf", "RecipientDomainIs", "ExceptIfSentTo",
    "ExceptIfSentToMemberOf", "ExceptIfRecipientDomainIs", "State", "Priority",
})
LIST_FIELDS = frozenset({
    "Value", "ListType", "Action", "ExpirationDate", "CreatedDateTime", "LastModifiedDateTime",
})
SPOOF_FIELDS = frozenset({"SpoofedUser", "SendingInfrastructure", "SpoofType", "Action"})
DKIM_FIELDS = frozenset({"Name", "Enabled", "Status", "Selector1CNAME", "Selector2CNAME"})
STATUSES = frozenset({
    "captured", "partial", "empty", "permission_denied", "unsupported",
    "unavailable", "retrieval_failed",
})
ERROR_CODES = {
    "partial": "incomplete_result", "permission_denied": "access_denied",
    "unsupported": "unsupported_scope", "unavailable": "source_unavailable",
    "retrieval_failed": "source_failed",
}
LIMITATIONS = {
    "result_truncated": ("partial", "The fixture source stopped before full enumeration."),
    "read_denied": ("permission_denied", "Access denied: the selected operator cannot read this source."),
    "feature_unlicensed": ("unsupported", "The licensed feature is not available for this source."),
    "cmdlet_unavailable": ("unavailable", "This source command is unavailable in the session."),
    "command_failed": ("retrieval_failed", "The source command failed without usable records."),
}


class DefenderValidationError(ValueError):
    """A safe error that does not include fixture values or raw command output."""


@dataclass(frozen=True)
class DefenderSourceResult:
    category_id: str
    command: str
    source: str
    captured_at: datetime
    status: str
    records: tuple[dict, ...]
    error_code: str | None
    coverage: str
    limitation_code: str | None = None


@dataclass(frozen=True)
class PolicyRelationship:
    category_id: str
    policy_command: str
    policy: dict | None
    rules: tuple[dict, ...]
    issue: str | None = None


@dataclass(frozen=True)
class DefenderSnapshot:
    service_id: str
    verified_tenant_id: UUID | None
    results: tuple[DefenderSourceResult, ...]
    relationships: tuple[PolicyRelationship, ...]
    verified_operator_id: UUID | None = None


def _unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise DefenderValidationError("Duplicate JSON property in Defender results.")
        result[key] = value
    return result


def _timestamp(value):
    if not isinstance(value, str) or len(value) > 40 or "T" not in value:
        raise DefenderValidationError("Defender results require a time-zoned collection timestamp.")
    try:
        parsed = datetime.fromisoformat(value)
        if parsed.utcoffset() is not None:
            return parsed.astimezone(timezone.utc)
    except (ValueError, OverflowError):
        pass
    raise DefenderValidationError("Defender results require a time-zoned collection timestamp.")


def _check_value(value, budget, depth=0, numeric_max=2_147_483_647):
    if isinstance(value, dict) and value.get("invalidType") is True:
        raise DefenderValidationError("Unsupported Defender configuration property type.")
    budget[0] -= 1
    if budget[0] < 0 or depth > 8:
        raise DefenderValidationError("Defender configuration exceeds the supported nesting or value limit.")
    if value is None or type(value) in (bool, int) and (type(value) is bool or 0 <= value <= numeric_max):
        return
    if isinstance(value, str) and len(value) <= 16_000 and not INVALID_XML.search(value) and not SECRET.search(value):
        return
    if isinstance(value, list):
        for item in value:
            _check_value(item, budget, depth + 1, numeric_max)
        return
    if isinstance(value, dict) and len(value) <= 100:
        for key, item in value.items():
            if not isinstance(key, str) or len(key) > 128 or INVALID_XML.search(key) or SECRET.search(key) or SENSITIVE_KEY.search(key):
                raise DefenderValidationError("Invalid Defender configuration property name.")
            _check_value(item, budget, depth + 1,
                         4_294_967_295 if key in RECIPIENT_LIMIT_FIELDS else 2_147_483_647)
        return
    raise DefenderValidationError("Invalid Defender configuration value.")


def _allowed_fields(command):
    if command in SETTINGS:
        fields = {"Name", "Kind", "Enabled", "Priority", "RecommendedPolicyType", "settings"}
        if command in ("Get-HostedContentFilterPolicy", "Get-HostedConnectionFilterPolicy",
                       "Get-HostedOutboundSpamFilterPolicy", "Get-AntiPhishPolicy", "Get-MalwareFilterPolicy",
                       "Get-SafeAttachmentPolicy", "Get-SafeLinksPolicy"):
            fields.add("IsDefault")
        return SETTINGS[command] | fields
    if command in RULE_POLICY_FIELDS:
        rule_fields = OUTBOUND_RULE_FIELDS if command == "Get-HostedOutboundSpamFilterRule" else RULE_FIELDS
        return rule_fields | {"Name", "Kind", "Enabled", "State", "Priority", RULE_POLICY_FIELDS[command][1]}
    if command.startswith("Get-TenantAllowBlockListItems:"):
        return LIST_FIELDS
    if command in SPECIAL_COMMANDS:
        if command == "Get-TenantAllowBlockListSpoofItems":
            return SPOOF_FIELDS
        if command == "Get-DkimSigningConfig":
            return DKIM_FIELDS
        return PRESET_FIELDS | {"Name", "Kind", "Enabled"}
    raise DefenderValidationError("Unsupported Defender source.")


def _validate_record(command, record, budget):
    if not isinstance(record, dict) or not isinstance(record.get("id"), str):
        raise DefenderValidationError("Invalid Defender record identity.")
    identifier = record["id"]
    if not 0 < len(identifier) <= 256 or INVALID_XML.search(identifier) or SECRET.search(identifier):
        raise DefenderValidationError("Invalid Defender record identity.")
    if not record.keys() <= _allowed_fields(command) | {"id"} or len(record) < 2:
        raise DefenderValidationError("Defender record contains unapproved or missing configuration fields.")
    if command in POLICY_COMMANDS | set(RULE_POLICY_FIELDS) | {"Get-EOPProtectionPolicyRule", "Get-ATPBuiltInProtectionRule", "Get-ATPProtectionPolicyRule"}:
        if not isinstance(record.get("Name"), str) or not record["Name"].strip():
            raise DefenderValidationError("Defender policy or rule requires a name.")
    if "Kind" in record and record["Kind"] not in ("default", "custom", "built_in", "preset"):
        raise DefenderValidationError("Invalid Defender policy kind.")
    if "IsDefault" in record and record["IsDefault"] is not None and type(record["IsDefault"]) is not bool:
        raise DefenderValidationError("Invalid Defender default-policy indicator.")
    if record.get("IsDefault") is True and "Kind" in record and record["Kind"] != "default":
        raise DefenderValidationError("Conflicting Defender policy classification.")
    if "Enabled" in record and record["Enabled"] is not None and type(record["Enabled"]) is not bool:
        raise DefenderValidationError("Invalid Defender enabled state.")
    if "Priority" in record and record["Priority"] is not None and (type(record["Priority"]) is not int or record["Priority"] < 0):
        raise DefenderValidationError("Invalid Defender rule priority.")
    if command == "Get-HostedConnectionFilterPolicy":
        for field in ("IPAllowList", "IPBlockList"):
            value = record.get(field)
            if value is not None and (not isinstance(value, list) or any(not isinstance(item, str) for item in value)):
                raise DefenderValidationError("Invalid Defender connection-filter IP list.")
        if "EnableSafeList" in record and record["EnableSafeList"] is not None and type(record["EnableSafeList"]) is not bool:
            raise DefenderValidationError("Invalid Defender safe-list indicator.")
    if command == "Get-HostedOutboundSpamFilterPolicy":
        if "AutoForwardingMode" in record and record["AutoForwardingMode"] is not None and not isinstance(record["AutoForwardingMode"], str):
            raise DefenderValidationError("Invalid Defender outbound forwarding mode.")
        for field in RECIPIENT_LIMIT_FIELDS:
            value = record.get(field)
            if value is not None and (type(value) is not int or not 0 <= value <= 4_294_967_295):
                raise DefenderValidationError("Invalid Defender outbound recipient limit.")
        for field in ("BccSuspiciousOutboundAdditionalRecipients", "NotifyOutboundSpamRecipients"):
            value = record.get(field)
            if value is not None and (not isinstance(value, list) or any(not isinstance(item, str) for item in value)):
                raise DefenderValidationError("Invalid Defender outbound notification recipients.")
    if command in ("Get-SafeAttachmentPolicy", "Get-SafeLinksPolicy"):
        boolean_fields = ({"Enable", "Redirect"} if command == "Get-SafeAttachmentPolicy" else
                          {"EnableSafeLinksForEmail", "EnableSafeLinksForTeams", "EnableSafeLinksForOffice",
                           "TrackClicks", "TrackUserClicks", "AllowClickThrough", "ScanUrls",
                           "DeliverMessageAfterScan", "EnableForInternalSenders", "DisableUrlRewrite",
                           "EnableOrganizationBranding"})
        for field in boolean_fields & record.keys():
            if record[field] is not None and type(record[field]) is not bool:
                raise DefenderValidationError("Invalid Defender protection switch.")
        if command == "Get-SafeLinksPolicy" and "DoNotRewriteUrls" in record and record["DoNotRewriteUrls"] is not None and (
                not isinstance(record["DoNotRewriteUrls"], list)
                or any(not isinstance(value, str) for value in record["DoNotRewriteUrls"])):
            raise DefenderValidationError("Invalid Defender URL exclusion list.")
        for field in ({"Action", "RedirectAddress", "QuarantineTag"} if command == "Get-SafeAttachmentPolicy" else {"QuarantineTag"}):
            if field in record and record[field] is not None and not isinstance(record[field], str):
                raise DefenderValidationError("Invalid Defender policy text or action.")
    if command in ("Get-HostedOutboundSpamFilterRule", "Get-AntiPhishRule", "Get-MalwareFilterRule"):
        if "State" in record and record["State"] is not None and not isinstance(record["State"], str):
            raise DefenderValidationError("Invalid Defender outbound rule state.")
        rule_fields = OUTBOUND_RULE_FIELDS if command == "Get-HostedOutboundSpamFilterRule" else RULE_FIELDS
        for field in rule_fields - {"State", "Comments"}:
            value = record.get(field)
            if value is not None and not (isinstance(value, str) or
                                          isinstance(value, list) and all(isinstance(item, str) for item in value)):
                raise DefenderValidationError("Invalid Defender outbound rule assignment.")
    if command in RULE_POLICY_FIELDS:
        ref = record.get(RULE_POLICY_FIELDS[command][1])
        if not isinstance(ref, str) or not ref.strip():
            raise DefenderValidationError("Defender rule requires its policy reference.")
    if command in ("Get-AntiPhishPolicy", "Get-MalwareFilterPolicy"):
        boolean_fields = ({"EnableSpoofIntelligence", "EnableTargetedUserProtection", "EnableTargetedDomainsProtection",
                           "EnableOrganizationDomainsProtection", "EnableMailboxIntelligence", "EnableMailboxIntelligenceProtection",
                           "EnableFirstContactSafetyTips", "EnableUnauthenticatedSender", "EnableViaTag",
                           "EnableSimilarUsersSafetyTips", "EnableSimilarDomainsSafetyTips", "EnableUnusualCharactersSafetyTips",
                           "HonorDmarcPolicy"} if command == "Get-AntiPhishPolicy" else
                          {"EnableFileFilter", "ZapEnabled", "EnableInternalSenderAdminNotifications",
                           "EnableExternalSenderAdminNotifications", "CustomNotifications"})
        for field in boolean_fields & record.keys():
            if record[field] is not None and type(record[field]) is not bool:
                raise DefenderValidationError("Invalid Defender policy Boolean.")
        list_fields = ({"TargetedUsersToProtect", "TargetedDomainsToProtect", "ExcludedSenders", "ExcludedDomains"}
                       if command == "Get-AntiPhishPolicy" else {"FileTypes"})
        for field in list_fields & record.keys():
            if record[field] is not None and (not isinstance(record[field], list) or
                                               any(not isinstance(item, str) for item in record[field])):
                raise DefenderValidationError("Invalid Defender policy list.")
        string_fields = ({"AuthenticationFailAction", "MailboxIntelligenceProtectionAction",
                          "TargetedUserProtectionAction", "TargetedDomainProtectionAction",
                          "DmarcQuarantineAction", "DmarcRejectAction", "SpoofQuarantineTag",
                          "TargetedUserQuarantineTag", "TargetedDomainQuarantineTag",
                          "MailboxIntelligenceQuarantineTag"} if command == "Get-AntiPhishPolicy" else
                         {"FileTypeAction", "InternalSenderAdminAddress", "ExternalSenderAdminAddress", "QuarantineTag"})
        for field in string_fields & record.keys():
            if record[field] is not None and not isinstance(record[field], str):
                raise DefenderValidationError("Invalid Defender policy text or action.")
        if command == "Get-AntiPhishPolicy" and "PhishThresholdLevel" in record and record["PhishThresholdLevel"] is not None and (type(record["PhishThresholdLevel"]) is not int or not 1 <= record["PhishThresholdLevel"] <= 4):
            raise DefenderValidationError("Invalid Defender phishing threshold.")
    if command.startswith("Get-TenantAllowBlockListItems:") and (
            record.get("ListType") != command.rsplit(":", 1)[1]
            or not isinstance(record.get("Value"), str)):
        raise DefenderValidationError("Invalid Tenant Allow/Block List entry.")
    if command.startswith("Get-TenantAllowBlockListItems:"):
        if not record["Value"].strip() or not isinstance(record.get("Action"), str) or record["Action"] not in ("Allow", "Block"):
            raise DefenderValidationError("Invalid Tenant Allow/Block List action or value.")
        for field in ("ExpirationDate", "CreatedDateTime", "LastModifiedDateTime"):
            if field in record and record[field] is not None and not isinstance(record[field], str):
                raise DefenderValidationError("Invalid Tenant Allow/Block List timestamp.")
    if command == "Get-TenantAllowBlockListSpoofItems" and (
            not isinstance(record.get("SpoofedUser"), str)
            or not isinstance(record.get("SendingInfrastructure"), str)
            or record.get("SpoofType") not in ("Internal", "External")):
        raise DefenderValidationError("Invalid spoofed-sender entry.")
    if command == "Get-DkimSigningConfig" and not isinstance(record.get("Name"), str):
        raise DefenderValidationError("Invalid DKIM domain record.")
    if "settings" in record and (command not in SETTINGS or not isinstance(record["settings"], dict)
                                  or not record["settings"].keys() <= SETTINGS[command]):
        raise DefenderValidationError("Defender nested settings contain unapproved properties.")
    _check_value(record, budget)


def _relationships(results):
    by_source = {(r.category_id, r.command): r for r in results}
    groups = []
    for category_id in AVAILABLE_CATEGORIES:
        if not any(key[0] == category_id for key in by_source):
            continue
        for rule_command, (policy_command, reference_field) in RULE_POLICY_FIELDS.items():
            if rule_command not in AVAILABLE_CATEGORIES[category_id][1]:
                continue
            if (category_id, rule_command) not in by_source or (category_id, policy_command) not in by_source:
                continue
            policies = by_source[(category_id, policy_command)].records
            rules = by_source[(category_id, rule_command)].records
            by_name = {p["Name"].casefold(): p for p in policies}
            if len(by_name) != len(policies):
                raise DefenderValidationError("Duplicate Defender policy name in one source.")
            linked = {p["Name"].casefold(): [] for p in policies}
            for rule in rules:
                key = rule[reference_field].casefold()
                if key in linked:
                    linked[key].append(rule)
                else:
                    issue = "unmatched_rule" if by_source[(category_id, policy_command)].status in ("captured", "empty") else "policy_source_incomplete"
                    groups.append(PolicyRelationship(category_id, policy_command, None, (rule,), issue))
            for key, policy in by_name.items():
                issue = None if linked[key] or policy.get("IsDefault") is True or policy.get("Kind") in ("default", "built_in", "preset") else "unmatched_policy"
                if not linked[key] and by_source[(category_id, rule_command)].status not in ("captured", "empty"):
                    issue = "rule_source_incomplete"
                groups.append(PolicyRelationship(category_id, policy_command, policy, tuple(linked[key]), issue))
    return tuple(groups)


def validate_defender_fixture(selected, payload: bytes, *, verified_tenant_id: UUID | None = None,
                              _initial_collection: bool = False):
    """Validate synthetic source results; live authority cannot be supplied in JSON."""
    if (not isinstance(selected, (list, tuple)) or not selected
            or any(not isinstance(key, str) or key not in AVAILABLE_CATEGORIES for key in selected)
            or len(set(selected)) != len(selected)):
        raise DefenderValidationError("Select valid, distinct Defender category IDs.")
    if verified_tenant_id is not None and not isinstance(verified_tenant_id, UUID):
        raise DefenderValidationError("Verified tenant context must come from a trusted caller.")
    if not isinstance(payload, bytes) or len(payload) > MAX_PAYLOAD_BYTES:
        raise DefenderValidationError("Defender fixture exceeds the 7 MiB payload limit or is not UTF-8 JSON bytes.")
    try:
        body = json.loads(payload.decode("utf-8"), object_pairs_hook=_unique_object)
    except DefenderValidationError:
        raise
    except (ValueError, RecursionError):
        raise DefenderValidationError("Invalid Defender fixture JSON.") from None
    if not isinstance(body, dict) or body.keys() != {"serviceId", "results"} or body["serviceId"] != SERVICE_ID or not isinstance(body["results"], list):
        raise DefenderValidationError("Invalid Defender fixture envelope.")
    selected = tuple(key for key in AVAILABLE_CATEGORIES if key in selected)
    if _initial_collection and (verified_tenant_id is None or any(key not in INITIAL_COMMANDS for key in selected)):
        raise DefenderValidationError("Initial Defender collection requires verified tenant and approved categories.")
    expected = tuple((key, command) for key in selected for command in
                     (INITIAL_COMMANDS[key] if _initial_collection else AVAILABLE_CATEGORIES[key][1]))
    if len(body["results"]) != len(expected):
        raise DefenderValidationError("One source result is required for every selected Defender read.")
    accepted = {}
    count, budget = 0, [MAX_VALUES]
    for result in body["results"]:
        if not isinstance(result, dict) or not {"categoryId", "command", "capturedAt", "status", "records"} <= result.keys() <= {"categoryId", "command", "capturedAt", "status", "records", "errorCode", "limitationCode"}:
            raise DefenderValidationError("Invalid Defender source result.")
        category_id, command = result["categoryId"], result["command"]
        if not isinstance(category_id, str) or not isinstance(command, str):
            raise DefenderValidationError("Unexpected Defender source result.")
        key = (category_id, command)
        if key not in expected or key in accepted:
            raise DefenderValidationError("Unexpected or duplicate Defender source result.")
        status, records = result["status"], result["records"]
        if not isinstance(status, str) or status not in STATUSES or not isinstance(records, list) or (status == "captured" and not records) or (records and status not in ("captured", "partial")):
            raise DefenderValidationError("Defender source status does not match its records.")
        if "errorCode" in result and result["errorCode"] != ERROR_CODES.get(status):
            raise DefenderValidationError("Invalid Defender source error code.")
        limitation = result.get("limitationCode")
        if limitation is not None and (not isinstance(limitation, str) or limitation not in LIMITATIONS or LIMITATIONS[limitation][0] != status):
            raise DefenderValidationError("Invalid Defender source limitation code.")
        count += len(records)
        if count > MAX_RECORDS:
            raise DefenderValidationError("Defender fixture exceeds the 2,000-record export limit.")
        identities = set()
        for record in records:
            _validate_record(key[1], record, budget)
            identity = record["id"].casefold()
            if identity in identities:
                raise DefenderValidationError("Duplicate Defender record in one source.")
            identities.add(identity)
        source_label = "collected" if _initial_collection else "fixture"
        coverage = (f"All {source_label} records were captured." if status == "captured" else
                    "The source returned no records." if status == "empty" else
                    f"Available {source_label} records are included; source coverage is incomplete." if status == "partial" else
                    "The selected operator was denied access to this source." if status == "permission_denied" else
                    "The source or licensed feature is unsupported." if status == "unsupported" else
                    "The source is unavailable in this collection context." if status == "unavailable" else
                    "The source failed without usable records.")
        if limitation is not None:
            coverage = LIMITATIONS[limitation][1]
        accepted[key] = DefenderSourceResult(key[0], key[1], LIVE_SOURCE if _initial_collection else SOURCE, _timestamp(result["capturedAt"]),
                                            status, tuple(records), result.get("errorCode", ERROR_CODES.get(status)),
                                            coverage, limitation)
    ordered = tuple(accepted[key] for key in expected)
    return DefenderSnapshot(SERVICE_ID, verified_tenant_id, ordered, _relationships(ordered))


def validate_initial_defender_collection(selected, payload: bytes, *, verified_tenant_id: UUID,
                                         verified_operator_id: UUID):
    """Validate output from the server-side delegated collector, never browser-supplied JSON."""
    if not isinstance(verified_operator_id, UUID) or not verified_operator_id.int:
        raise DefenderValidationError("Initial Defender collection requires verified operator context.")
    from dataclasses import replace
    return replace(validate_defender_fixture(selected, payload, verified_tenant_id=verified_tenant_id,
                                             _initial_collection=True), verified_operator_id=verified_operator_id)


def build_defender_section(snapshot: DefenderSnapshot):
    """Adapt validated initial Defender sources to the shared M365 renderer."""
    from m365_final_config_agents import (CollectionSource, ReportCategory, ReportParagraph, ReportTable, ServiceSection,
                              NOT_RETURNED, add_configuration, add_heading, add_record_introduction, add_table, observed_value)

    if snapshot.verified_tenant_id is None or snapshot.verified_operator_id is None:
        raise DefenderValidationError("Live Defender reporting requires verified tenant and operator context.")
    labels = LIVE_CATEGORY_LABELS
    categories = []
    selected = {row.category_id for row in snapshot.results}
    if selected & {"defender:anti-spam", "defender:connection-filter", "defender:outbound-anti-spam",
                   "defender:anti-phishing", "defender:anti-malware",
                   "defender:safe-attachments", "defender:safe-links"}:
        categories.append(ReportCategory("defender:policies", "Policies", (), structural=True))
        if selected & {"defender:anti-spam", "defender:connection-filter", "defender:outbound-anti-spam"}:
            categories.append(ReportCategory("defender:anti-spam-context", "Anti-Spam", (),
                                             parent="defender:policies", structural=True))
    for key in ("defender:anti-spam", "defender:connection-filter", "defender:outbound-anti-spam",
                "defender:anti-phishing", "defender:anti-malware", "defender:safe-attachments",
                "defender:safe-links", "defender:tenant-allow-block-list", "defender:dkim"):
        sources = [row for row in snapshot.results if row.category_id == key]
        if not sources:
            continue
        results = []
        for row in sources:
            item = {"status": row.status, "message": f"{row.coverage} Records: {len(row.records)}. "
                    f"{row.command} collection timestamp: {row.captured_at:%Y-%m-%d %H:%M:%S} UTC."}
            if row.records:
                item["data"] = list(row.records)
            results.append((row.command, item))
        missing_notes = []
        if key in ("defender:anti-phishing", "defender:anti-malware", "defender:safe-attachments", "defender:safe-links"):
            policy_command, fields = {
                "defender:anti-phishing": ("Get-AntiPhishPolicy", PHISHING_REFERENCE_FIELDS),
                "defender:anti-malware": ("Get-MalwareFilterPolicy", MALWARE_REFERENCE_FIELDS),
                "defender:safe-attachments": ("Get-SafeAttachmentPolicy", ATTACHMENT_REFERENCE_FIELDS),
                "defender:safe-links": ("Get-SafeLinksPolicy", LINKS_REFERENCE_FIELDS),
            }[key]
            for row in sources:
                if row.command == policy_command and row.records:
                    missing = [(field, sum(field not in record for record in row.records)) for field, _ in fields]
                    missing_notes = [f"{field} ({count}/{len(row.records)})" for field, count in missing if count]
        policy_records = results[0][1].get("data", []) if results else []
        default_only = bool(policy_records) and all(record.get("IsDefault") is True for record in policy_records)
        unverified_type = any(record.get("IsDefault") is False and (
            key in ("defender:safe-attachments", "defender:safe-links")
            or key == "defender:anti-spam" and "Kind" not in record) for record in policy_records)
        headings = {"defender:anti-spam": "Inbound Anti-Spam",
                    "defender:connection-filter": "Connection filter policy" + (" (Default)" if default_only else ""),
                    "defender:outbound-anti-spam": "Anti-Spam outbound policy" + (" (Default)" if default_only else ""),
                    "defender:anti-phishing": "Anti-Phishing",
                    "defender:anti-malware": "Anti-Malware",
                    "defender:safe-attachments": "Safe Attachments",
                    "defender:safe-links": "Safe Links",
                    "defender:tenant-allow-block-list": "Tenant Allow/Block List",
                    "defender:dkim": "Email Authentication Setting (DKIM)"}
        categories.append(ReportCategory(key, labels[key], tuple(results),
            heading=headings[key],
            parent="defender:rules" if key in ("defender:dkim", "defender:tenant-allow-block-list") else "defender:policies",
            source=CollectionSource(
            LIVE_SOURCE, " ".join(f"{row.command}: {row.status}, {len(row.records)} records; "
                                  f"captured {row.captured_at:%Y-%m-%d %H:%M:%S} UTC."
                                  for row in sources) +
            (" " + " ".join(f"{row.command}: {row.coverage}" for row in sources
                            if row.status not in ("captured", "empty"))
             if any(row.status not in ("captured", "empty") for row in sources) else "") +
            (" Fields not returned in one or more policy records: " + ", ".join(missing_notes) +
             ". Absence does not mean disabled." if missing_notes else "") +
            (" Reference settings outside this phase's approved collection scope include URL patterns, "
             "remote image links, numeric-IP URLs, redirects, embedded HTML tags, sensitive words, "
             "backscatter, and test-mode details." if key == "defender:anti-spam" else "") +
            (" Built-in protection preset settings are outside these policy/rule source reads."
             if key in ("defender:safe-attachments", "defender:safe-links") else "") +
            (" Spoofed-sender and Teams-domain lists are outside the four selected list-type reads."
             if key == "defender:tenant-allow-block-list" else "") +
            (" Non-default classification: IsDefault was returned as False. This source does not establish whether "
             "such a policy is custom or preset." if unverified_type else ""))))
    if selected & {"defender:dkim", "defender:tenant-allow-block-list"}:
        categories.insert(next((index for index, category in enumerate(categories)
                                if category.key in ("defender:dkim", "defender:tenant-allow-block-list")), len(categories)),
                          ReportCategory("defender:rules", "Rules", (), structural=True))

    def content(blocks, category, depth, table_numbers):
        def summary_status(field, value):
            return configuration_status(field, value)
        if category.key == "defender:anti-spam-context":
            blocks.append(ReportParagraph("This section groups the selected Anti-Spam policy settings."))
            return
        if category.structural:
            return
        if category.key == "defender:anti-spam":
            policies = next((result.get("data", []) for label, result in category.results
                             if label == "Get-HostedContentFilterPolicy"), [])
            rules = next((result.get("data", []) for label, result in category.results
                          if label == "Get-HostedContentFilterRule"), [])
            if policies:
                rows = []
                for policy in policies:
                    rows.append((policy["Name"], policy_class(policy),
                                 inbound_policy_enabled(policy, snapshot.relationships)))
                add_table(blocks, ReportTable(rows, ("Policy", "Classification", "Enabled"), (45, 35, 20), "inventory"),
                          "Inbound Anti-Spam policy inventory", table_numbers)
            if rules:
                rows = [(rule["Name"], rule["HostedContentFilterPolicy"],
                         observed_value(rule["Priority"]) if "Priority" in rule else NOT_RETURNED,
                         rule_enabled(rule))
                        for rule in rules]
                add_table(blocks, ReportTable(rows, ("Rule", "Associated policy", "Priority", "Enabled"),
                                              (35, 35, 15, 15), "inventory"), "Inbound Anti-Spam rule inventory", table_numbers)
        elif category.key == "defender:outbound-anti-spam":
            policies = next((result.get("data", []) for label, result in category.results
                             if label == "Get-HostedOutboundSpamFilterPolicy"), [])
            rules = next((result.get("data", []) for label, result in category.results
                          if label == "Get-HostedOutboundSpamFilterRule"), [])
            if policies:
                add_table(blocks, ReportTable([
                    (policy["Name"], "Default" if policy.get("IsDefault") is True else
                     "Custom" if policy.get("IsDefault") is False else NOT_RETURNED)
                    for policy in policies], ("Policy", "Classification"), (65, 35), "inventory"),
                    "Outbound Anti-Spam policy inventory", table_numbers)
                if any(policy.get("IsDefault") is True and policy.get("Enabled") is False for policy in policies):
                    blocks.append(ReportParagraph("The default outbound spam policy is always enabled."))
            if rules:
                add_table(blocks, ReportTable([
                    (rule["Name"], rule["HostedOutboundSpamFilterPolicy"],
                     observed_value(rule["Priority"]) if "Priority" in rule else NOT_RETURNED,
                     rule_enabled(rule))
                    for rule in rules], ("Rule", "Associated policy", "Priority", "Enabled"),
                    (35, 35, 15, 15), "inventory"), "Outbound Anti-Spam rule inventory", table_numbers)
        elif category.key in ("defender:anti-phishing", "defender:anti-malware", "defender:safe-attachments", "defender:safe-links"):
            policy_command = INITIAL_COMMANDS[category.key][0]
            rule_command = INITIAL_COMMANDS[category.key][1]
            policies = next((result.get("data", []) for label, result in category.results if label == policy_command), [])
            rules = next((result.get("data", []) for label, result in category.results if label == rule_command), [])
            if policies:
                add_table(blocks, ReportTable([
                    (policy["Name"], "Custom" if policy.get("IsDefault") is False and "Kind" not in policy
                     and category.key in ("defender:anti-phishing", "defender:anti-malware") else policy_class(policy))
                    for policy in policies], ("Policy", "Classification"), (65, 35), "inventory"),
                    f"{category.label} policy inventory", table_numbers)
            if rules:
                reference = RULE_POLICY_FIELDS[rule_command][1]
                add_table(blocks, ReportTable([
                    (rule["Name"], rule[reference],
                     observed_value(rule["Priority"]) if "Priority" in rule else NOT_RETURNED,
                     observed_value(rule["State"]) if "State" in rule else
                     observed_value(rule["Enabled"]) if "Enabled" in rule else NOT_RETURNED)
                    for rule in rules], ("Rule", "Associated policy", "Priority", "State"),
                    (35, 35, 15, 15), "inventory"), f"{category.label} rule inventory", table_numbers)
        elif category.key == "defender:tenant-allow-block-list":
            for command, result in category.results:
                records = result.get("data", [])
                if records:
                    add_table(blocks, ReportTable([
                        (str(index), f"{command.rsplit(':', 1)[1]} {record['Action'].lower()} entry", record["Value"])
                        for index, record in enumerate(records, 1)],
                        ("No", "Description", "Configuration Status"), (8, 52, 40), "inventory"),
                        f"Tenant Allow/Block List {command.rsplit(':', 1)[1]} entries", table_numbers)
        elif category.key == "defender:dkim":
            domains = [record for _, result in category.results for record in result.get("data", [])]
            if domains:
                rows = [(record["Name"],
                         observed_value(record["Enabled"]) if "Enabled" in record else NOT_RETURNED,
                         observed_value(record["Status"]) if "Status" in record else NOT_RETURNED)
                        for record in domains]
                add_table(blocks, ReportTable(rows, ("Domain", "Enabled", "Status"), (50, 20, 30), "inventory"),
                          "DKIM domain inventory", table_numbers)
        for command, result in category.results:
            for index, record in enumerate(result.get("data", []), 1):
                name = (f"{record['Action']} {command.rsplit(':', 1)[1]} entry {index}"
                        if command.startswith("Get-TenantAllowBlockListItems:") else
                        record.get("Name") or record["id"])
                add_heading(blocks, str(name), depth)
                start = len(blocks)
                if command == "Get-HostedContentFilterPolicy":
                    summary = [(str(index), label, inbound_status(field, record[field]))
                               for index, (field, label) in enumerate(
                                   ((field, label) for field, label in INBOUND_REFERENCE_FIELDS if field in record), 1)]
                    if summary:
                        add_table(blocks, ReportTable(summary, ("No", "Description", "Configuration Status"),
                                                      (8, 52, 40)),
                                  f"Inbound Anti-Spam — {name} configuration", table_numbers)
                    remaining = {key: value for key, value in record.items()
                                 if key not in {"id", "Name", "Kind", "IsDefault", "Enabled", "RecommendedPolicyType"}
                                 and key not in dict(INBOUND_REFERENCE_FIELDS)}
                    if remaining:
                        add_configuration(blocks, display_record_fields(remaining), depth + 1, category.label,
                                          table_numbers, f"{name} — additional settings")
                elif command in ("Get-HostedConnectionFilterPolicy", "Get-HostedOutboundSpamFilterPolicy",
                                 "Get-AntiPhishPolicy", "Get-MalwareFilterPolicy",
                                 "Get-SafeAttachmentPolicy", "Get-SafeLinksPolicy"):
                    fields = (CONNECTION_REFERENCE_FIELDS if command == "Get-HostedConnectionFilterPolicy" else
                              OUTBOUND_REFERENCE_FIELDS if command == "Get-HostedOutboundSpamFilterPolicy" else
                              PHISHING_REFERENCE_FIELDS if command == "Get-AntiPhishPolicy" else
                              MALWARE_REFERENCE_FIELDS if command == "Get-MalwareFilterPolicy" else
                              ATTACHMENT_REFERENCE_FIELDS if command == "Get-SafeAttachmentPolicy" else LINKS_REFERENCE_FIELDS)
                    summary = []
                    for index, (field, label) in enumerate(fields, 1):
                        observed_field = field
                        if field == "TrackClicks" and field not in record and "TrackUserClicks" in record:
                            observed_field, label = "TrackUserClicks", "Track user clicks"
                        summary.append((str(index), label, summary_status(observed_field, record[observed_field])
                                        if observed_field in record else NOT_RETURNED))
                    if summary:
                        add_table(blocks, ReportTable(summary, ("No", "Description", "Configuration Status"),
                                                      (8, 52, 40), keep_last_rows=3
                                                      if category.key == "defender:safe-links" else 0),
                                  f"{category.label} — {name} configuration", table_numbers)
                    remaining = {key: value for key, value in record.items()
                                 if key not in {"id", "Name", "Kind", "IsDefault", "RecommendedPolicyType"}
                                 # Always enabled, as stated above; the raw value would contradict that.
                                 and not (command == "Get-HostedOutboundSpamFilterPolicy" and key == "Enabled"
                                          and value is False and record.get("IsDefault") is True)
                                 and (key not in dict(fields) or isinstance(value, list) and bool(value))
                                 and not (category.key == "defender:safe-links" and key == "TrackUserClicks"
                                          and "TrackClicks" not in record)}
                    if category.key == "defender:anti-malware" and isinstance(remaining.get("FileTypes"), list):
                        extensions = remaining.pop("FileTypes")
                        if extensions:
                            add_table(blocks, ReportTable(
                                [(f"File extensions ({len(extensions)})", ", ".join(extensions))],
                                ("File types", "Extensions"), (30, 70)),
                                      f"{name} — blocked file extensions ({len(extensions)})", table_numbers)
                        else:
                            remaining["FileTypes"] = "None"
                    if remaining:
                        add_configuration(blocks, display_record_fields(remaining), depth + 1, category.label,
                                          table_numbers, f"{name} — additional settings")
                else:
                    add_configuration(blocks, display_record_fields(
                        {key: value for key, value in record.items() if key != "id"}),
                                      depth + 1, category.label, table_numbers, str(name))
                # The policy, rule or entry name is bold in its lead-in, as named entities are in the Azure document.
                add_record_introduction(blocks, start, str(name))
        if category.key == "defender:anti-spam":
            relationships = [item for item in snapshot.relationships if item.category_id == category.key]
            if relationships:
                add_table(blocks, ReportTable(relationship_rows(relationships), ("Policy", "Rules", "Relationship"),
                                              (38, 38, 24)),
                          "Inbound Anti-Spam policy-to-rule relationships", table_numbers)
        if category.key in ("defender:outbound-anti-spam", "defender:anti-phishing", "defender:anti-malware",
                            "defender:safe-attachments", "defender:safe-links"):
            relationships = [item for item in snapshot.relationships if item.category_id == category.key]
            if relationships:
                add_table(blocks, ReportTable(relationship_rows(relationships), ("Policy", "Rules", "Relationship"),
                                              (38, 38, 24)),
                          f"{category.label} policy-to-rule relationships", table_numbers)

    return ServiceSection("defender", "Microsoft Defender for Office 365", tuple(categories),
                          CollectionSource(LIVE_SOURCE, "Delegated read-only Exchange Online PowerShell collection."),
                          add_content=content, heading="Microsoft Defender (Email Security)")
