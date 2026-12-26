"""Microsoft Teams policy validator and report adapter. Validates supplied responses only; no tenant I/O."""

import json
import re
from dataclasses import dataclass
from datetime import datetime, timezone
from uuid import UUID

from m365_final_config_agents import CollectionSource, ReportCategory, ReportParagraph, ReportTable, ServiceSection


MAX_POLICIES = 200
MAX_RESPONSE_BYTES = 7 * 1024 * 1024
MAX_REPORT_RECORDS = 100
STATUS = {"captured", "empty", "partial", "permission_denied", "unsupported", "retrieval_failed"}
CATEGORIES = {
    "teams:guest-access": "Guest Access",
    "teams:external-access": "External Access",
    "teams:messaging-policies": "Messaging Policies",
    "teams:messaging-settings": "Messaging Settings",
    "teams:meeting-policies": "Meeting Policies",
}
SOURCES = {
    "teams:guest-access": ("Get-CsTeamsGuestMessagingConfiguration", "Get-CsTeamsGuestMeetingConfiguration",
                           "Get-CsTeamsGuestCallingConfiguration"),
    "teams:external-access": ("Get-CsTenantFederationConfiguration", "Get-CsExternalAccessPolicy"),
    "teams:messaging-policies": ("Get-CsTeamsMessagingPolicy",),
    "teams:messaging-settings": ("Get-CsTeamsMessagingConfiguration",),
    "teams:meeting-policies": ("Get-CsTeamsMeetingPolicy",),
}
POLICY_SOURCES = {"Get-CsExternalAccessPolicy", "Get-CsTeamsMessagingPolicy", "Get-CsTeamsMeetingPolicy"}
FIELDS = {
    "Get-CsTeamsGuestMessagingConfiguration": {
        "AllowUserChat": bool, "AllowGiphy": bool, "GiphyRatingType": str,
        "AllowMemes": bool, "AllowStickers": bool, "AllowUserEditMessage": bool,
        "AllowUserDeleteMessage": bool,
    },
    "Get-CsTeamsGuestMeetingConfiguration": {
        "AllowIPVideo": bool, "AllowMeetNow": bool, "ScreenSharingMode": str,
        "AllowTranscription": bool, "LiveCaptionsEnabledType": str,
    },
    "Get-CsTeamsGuestCallingConfiguration": {"AllowPrivateCalling": bool},
    "Get-CsTenantFederationConfiguration": {
        "AllowFederatedUsers": bool, "AllowTeamsConsumer": bool,
        "AllowTeamsConsumerInbound": bool, "AllowedDomains": list, "BlockedDomains": list,
    },
    "Get-CsExternalAccessPolicy": {
        "Identity": str, "EnableFederationAccess": bool,
        "EnableTeamsConsumerAccess": bool, "EnableTeamsConsumerInbound": bool,
        "CommunicationWithExternalOrgs": str,
    },
    "Get-CsTeamsMessagingPolicy": {
        "Identity": str, "AllowUserChat": bool, "AllowGiphy": bool,
        "GiphyRatingType": str, "AllowMemes": bool, "AllowStickers": bool,
        "AllowUserEditMessage": bool, "AllowUserDeleteMessage": bool,
        "AllowUserDeleteChat": bool,
    },
    "Get-CsTeamsMessagingConfiguration": {
        "CustomEmojis": bool, "EnableInOrganizationChatControl": bool,
        "EnableVideoMessageCaptions": bool, "FileTypeCheck": str,
        "UrlReputationCheck": str,
    },
    "Get-CsTeamsMeetingPolicy": {
        "Identity": str, "AllowMeetNow": bool,
        "AllowChannelMeetingScheduling": bool, "AllowPrivateMeetingScheduling": bool,
        "AllowAnonymousUsersToJoinMeeting": bool, "AutoAdmittedUsers": str,
        "AllowIPVideo": bool, "ScreenSharingMode": str,
        "AllowCloudRecording": bool, "AllowTranscription": bool,
        "MeetingChatEnabledType": str, "AllowExternalNonTrustedMeetingChat": bool,
        "QnAEngagementMode": str, "AllowMeetingReactions": bool,
        "AllowWatermarkForCameraVideo": bool, "AllowWatermarkForScreenSharing": bool,
    },
}
# Meeting engagement and content protection (2026-12-25), typed as the MicrosoftTeams 8.1.0 TeamsMeetingPolicy model. A
# value of another type is left out and shown as Not available, so it never fails the whole category.
OPTIONAL_FIELDS = frozenset({"MeetingChatEnabledType", "AllowExternalNonTrustedMeetingChat", "QnAEngagementMode",
                             "AllowMeetingReactions", "AllowWatermarkForCameraVideo", "AllowWatermarkForScreenSharing"})
# Allowed: this text, or the list of domains. Blocked: the list of domains.
ALL_DOMAINS = "AllowAllKnownDomains"
DOMAIN_FIELDS = ("AllowedDomains", "BlockedDomains")
MAX_DOMAINS_IN_CELL = 10
LABELS = {
    "Identity": "Policy identity", "AllowUserChat": "Allow chat", "AllowGiphy": "Allow Giphy",
    "GiphyRatingType": "Giphy content rating", "AllowMemes": "Allow memes",
    "AllowStickers": "Allow stickers", "AllowUserEditMessage": "Allow editing own messages",
    "AllowUserDeleteMessage": "Allow deleting own messages", "AllowUserDeleteChat": "Allow deleting chats",
    "AllowIPVideo": "Allow video", "AllowMeetNow": "Allow Meet now",
    "ScreenSharingMode": "Screen sharing mode", "AllowTranscription": "Allow transcription",
    "LiveCaptionsEnabledType": "Live captions mode", "AllowPrivateCalling": "Allow private calling",
    "AllowFederatedUsers": "Allow federated users", "AllowTeamsConsumer": "Allow Teams consumer access",
    "AllowTeamsConsumerInbound": "Allow inbound Teams consumer access",
    "AllowedDomains": "Allowed external domains", "BlockedDomains": "Blocked external domains",
    "EnableFederationAccess": "Enable federation access",
    "EnableTeamsConsumerAccess": "Enable Teams consumer access",
    "EnableTeamsConsumerInbound": "Enable inbound Teams consumer access",
    "CommunicationWithExternalOrgs": "External organization communication mode",
    "CustomEmojis": "Allow custom emojis", "EnableInOrganizationChatControl": "Internal chat controls",
    "EnableVideoMessageCaptions": "Video message captions", "FileTypeCheck": "File type check",
    "UrlReputationCheck": "URL reputation check",
    "AllowChannelMeetingScheduling": "Allow channel meeting scheduling",
    "AllowPrivateMeetingScheduling": "Allow private meeting scheduling",
    "AllowAnonymousUsersToJoinMeeting": "Allow anonymous users to join",
    "AutoAdmittedUsers": "Lobby bypass setting", "AllowCloudRecording": "Allow cloud recording",
    "MeetingChatEnabledType": "Meeting chat", "AllowExternalNonTrustedMeetingChat": "External meeting chat",
    "QnAEngagementMode": "Q&A", "AllowMeetingReactions": "Reactions",
    "AllowWatermarkForCameraVideo": "Watermark videos", "AllowWatermarkForScreenSharing": "Watermark shared content",
}
# Teams admin center names of the documented values; any other value is shown as returned.
VALUE_NAMES = {
    "MeetingChatEnabledType": {
        "Enabled": "On for everyone", "EnabledExceptAnonymous": "On for everyone but anonymous users", "Disabled": "Off",
        "EnabledInMeetingOnlyForAll": "In-meeting only for everyone",
        "EnabledInMeetingOnlyForAllExceptAnonymous": "In-meeting only for everyone but anonymous users"},
    "AutoAdmittedUsers": {
        "EveryoneInSameAndFederatedCompany": "People in my org, trusted orgs, and guests",
        "EveryoneInCompany": "People in my org and guests", "EveryoneInCompanyExcludingGuests": "People in my org",
        "InvitedUsers": "People who were invited", "OrganizerOnly": "Only organizers and co-organizers"},
    "LiveCaptionsEnabledType": {"DisabledUserOverride": "Off, users can turn it on", "Disabled": "Off"},
    "ScreenSharingMode": {"EntireScreen": "Entire screen", "SingleApplication": "Single application"},
    "GiphyRatingType": {"NoRestriction": "No restriction"},
}
# MicrosoftTeams 8.1.0 types CommunicationWithExternalOrgs as a nullable .NET enum. Windows PowerShell 5.1
# ConvertTo-Json writes enums as integers, so a collector must project the enum name; integers and any
# other names are rejected rather than mapped or flattened.
ENUMS = {
    "CommunicationWithExternalOrgs": {
        "OrganizationDefault": "Organization default",
        "AllowAllExternalDomains": "Allow all external domains",
        "AllowSpecificExternalDomains": "Allow specific external domains",
        "BlockSpecificExternalDomains": "Block specific external domains",
        "BlockAllExternalDomains": "Block all external domains",
    },
}
# Client-facing wording (presentation guideline, 2026-12-13): no collection terms or Appendix A references before
# Appendix A; the technical explanations are in the collection source text, which Appendix A prints.
LIVE_INTRODUCTIONS = {
    "teams:guest-access": "The following tables describe the guest messaging, meeting and calling settings.",
    "teams:external-access": ("The following tables describe the federation settings and the external access policies, "
                              "including the Global policy and any custom policies."),
    "teams:messaging-policies": ("The following table lists the messaging policies, including the Global policy and any "
                                 "custom policies. Each policy is then described with its settings."),
    "teams:messaging-settings": "The following table describes the organization-wide messaging settings.",
    "teams:meeting-policies": ("The following table lists the meeting policies, including the Global policy and any "
                               "custom policies. Each policy is then described with its settings by area."),
}
SERVICE_FALLBACK_INTRODUCTION = "Below are the Microsoft Teams configurations for {client}."
NOT_AVAILABLE = "Not available"
NOT_SET = "Not set"
UNAVAILABLE_DETAILS = "Configuration details are not available in this report."
# Appendix A only: the technical limitations behind the client-facing wording.
APPENDIX_LIMITATIONS = (
    "Policy assignments and effective policy resolution are not collected. "
    "In the main document, Not available means the property was not returned, Not set means an "
    "explicit null value, and an unavailable source is described as not available in this report."
)
AUTHENTICATION = {"interactive", "dedicated"}
INVENTORY_FIELDS = {
    "Get-CsExternalAccessPolicy": ("EnableFederationAccess", "EnableTeamsConsumerAccess"),
    "Get-CsTeamsMessagingPolicy": ("AllowUserChat", "AllowUserEditMessage", "AllowUserDeleteMessage"),
    "Get-CsTeamsMeetingPolicy": ("AllowAnonymousUsersToJoinMeeting", "AutoAdmittedUsers", "AllowCloudRecording"),
}
MEETING_GROUPS = (
    ("Meeting Scheduling", ("AllowMeetNow", "AllowChannelMeetingScheduling", "AllowPrivateMeetingScheduling")),
    ("Meeting Join and Lobby", ("AllowAnonymousUsersToJoinMeeting", "AutoAdmittedUsers")),
    ("Meeting Engagement", ("MeetingChatEnabledType", "AllowExternalNonTrustedMeetingChat", "QnAEngagementMode",
                            "AllowMeetingReactions")),
    ("Content Sharing", ("ScreenSharingMode",)),
    ("Content Protection", ("AllowWatermarkForCameraVideo", "AllowWatermarkForScreenSharing")),
    ("Recording and Transcription", ("AllowCloudRecording", "AllowTranscription")),
    ("Audio and Video", ("AllowIPVideo",)),
)


class TeamsValidationError(ValueError):
    """Fixed text only; response values must not enter exception messages."""


@dataclass(frozen=True)
class TeamsSource:
    category: str
    command: str
    status: str
    captured_at: datetime
    records: tuple[dict, ...]
    limitation: str = ""


def _record(value, command):
    if not isinstance(value, dict):
        raise TeamsValidationError("Invalid Teams source record.")
    result = {}
    for key, expected in FIELDS[command].items():
        if key not in value:
            continue
        item = value[key]
        if expected is list:
            # Another shape is left out and shown as Not available. An entry without a name matches no domain.
            if item is None or key == "AllowedDomains" and item == ALL_DOMAINS:
                result[key] = item
            elif (isinstance(item, list) and len(item) <= 4000
                  and all(isinstance(name, str) and len(name) <= 256 and name.isprintable() for name in item)):
                result[key] = tuple(name for name in item if name.strip())
            continue
        if item is not None and (type(item) is not expected or
                                 (isinstance(item, str) and (len(item) > 2048 or any(ord(c) < 32 for c in item)))):
            if key in OPTIONAL_FIELDS:
                continue
            raise TeamsValidationError("Invalid Teams property type or size.")
        if item is not None and key in ENUMS and item not in ENUMS[key]:
            raise TeamsValidationError("Unsupported Teams enumeration value.")
        result[key] = item
    if command in POLICY_SOURCES:
        identity = result.get("Identity")
        if not isinstance(identity, str) or not identity.strip() or len(identity) > 128:
            raise TeamsValidationError("Invalid Teams policy identity.")
    return result


@dataclass(frozen=True)
class TeamsSnapshot:
    verified_tenant_id: UUID
    verified_operator_id: UUID
    sources: tuple[TeamsSource, ...]
    # "application": the main app registration's delegated tokens (no marker); "dedicated": delegated tokens from the
    # dedicated Teams app registration; "interactive": the native interactive sign-in fallback.
    authentication: str = "application"


def validate_live_teams_collection(selected, payload, *, tenant_id: UUID):
    """Validate the authenticated proxy's fixed PowerShell worker output; perform no network I/O."""
    keys = {"verifiedTenantId", "verifiedOperatorId", "capturedAt", "responses"}
    # The proxy marks the dedicated Teams app registration or the native interactive sign-in; without the marker the
    # collection used the main app registration's delegated tokens. Any other marker value or type fails closed.
    marked = isinstance(payload, dict) and "authentication" in payload
    if (not isinstance(payload, dict) or set(payload) != (keys | {"authentication"} if marked else keys)
            or (marked and (not isinstance(payload["authentication"], str) or payload["authentication"] not in AUTHENTICATION))
            or len(json.dumps(payload, ensure_ascii=False).encode("utf-8")) > MAX_RESPONSE_BYTES):
        raise TeamsValidationError("Invalid delegated Teams collection.")
    try:
        tenant = UUID(payload["verifiedTenantId"])
        operator = UUID(payload["verifiedOperatorId"])
        captured = datetime.fromisoformat(payload["capturedAt"].replace("Z", "+00:00"))
    except (ValueError, TypeError, AttributeError):
        raise TeamsValidationError("Invalid Teams collection provenance.") from None
    if tenant != tenant_id or not tenant.int or not operator.int or captured.tzinfo is None:
        raise TeamsValidationError("Teams collection identity mismatch.")
    if (not isinstance(selected, (list, tuple)) or not selected or len(set(selected)) != len(selected)
            or any(category not in CATEGORIES for category in selected)):
        raise TeamsValidationError("Invalid Teams selection.")
    responses = payload["responses"]
    expected = {f"{category}:{command}" for category in selected for command in SOURCES[category]}
    # The worker returns every source of each selected category, and nothing else.
    if not isinstance(responses, dict) or set(responses) != expected:
        raise TeamsValidationError("Unapproved or missing Teams response source.")
    return TeamsSnapshot(tenant, operator, collect_mocked_teams(tuple(selected), responses, captured_at=captured),
                         payload["authentication"] if marked else "application")


def collect_mocked_teams(selected, responses, *, captured_at=None):
    """Validate already supplied PowerShell-shaped fixtures; never starts PowerShell."""
    if (not isinstance(selected, (tuple, list)) or not selected or len(set(selected)) != len(selected)
            or any(key not in CATEGORIES for key in selected)):
        raise TeamsValidationError("Invalid Teams category selection.")
    if not isinstance(responses, dict):
        raise TeamsValidationError("Invalid mocked Teams responses.")
    stamp = captured_at or datetime.now(timezone.utc)
    if not isinstance(stamp, datetime) or stamp.tzinfo is None:
        raise TeamsValidationError("Collection timestamp needs a timezone.")
    sources = []
    for category in selected:
        for command in SOURCES[category]:
            response = responses.get(f"{category}:{command}")
            if response is None:
                sources.append(TeamsSource(category, command, "retrieval_failed", stamp, (),
                                           "Mocked source response unavailable."))
                continue
            if not isinstance(response, dict) or len(str(response).encode("utf-8")) > MAX_RESPONSE_BYTES:
                raise TeamsValidationError("Invalid or oversized Teams response.")
            status, values = response.get("status"), response.get("records")
            limit = MAX_POLICIES if command in POLICY_SOURCES else 1
            if status not in STATUS or not isinstance(values, list) or len(values) > limit:
                raise TeamsValidationError("Invalid Teams source status or record count.")
            records = tuple(_record(item, command) for item in values)
            if command in POLICY_SOURCES:
                identities = [record["Identity"].casefold() for record in records]
                if len(identities) != len(set(identities)):
                    raise TeamsValidationError("Duplicate Teams policy identity.")
            if ((status == "captured" and not records) or (status == "empty" and records)
                    or (status in ("permission_denied", "unsupported", "retrieval_failed") and records)):
                raise TeamsValidationError("Teams status conflicts with record count.")
            if response.get("truncated") is True:
                status = "partial" if records else "retrieval_failed"
            limitation = "Policy inventory incomplete." if status == "partial" else ""
            sources.append(TeamsSource(category, command, status, stamp, records, limitation))
    return tuple(sources)


def build_teams_section(sources, *, verified_snapshot=None):
    if not sources or any(not isinstance(row, TeamsSource) for row in sources):
        raise TeamsValidationError("Invalid Teams fixture sources.")
    live = verified_snapshot is not None
    if live and (not isinstance(verified_snapshot, TeamsSnapshot) or tuple(sources) != verified_snapshot.sources):
        raise TeamsValidationError("Teams sources lack verified provenance.")
    if sum(len(row.records) for row in sources) > MAX_REPORT_RECORDS:
        raise TeamsValidationError("Teams report record limit exceeded.")
    categories = []
    for category in dict.fromkeys(row.category for row in sources):
        if category not in CATEGORIES:
            raise TeamsValidationError("Invalid Teams fixture category.")
        matching = [row for row in sources if row.category == category]
        if len(matching) != len(SOURCES[category]) or {row.command for row in matching} != set(SOURCES[category]):
            raise TeamsValidationError("Incomplete Teams fixture source set.")
        results = tuple((row.command, {"status": row.status, "count": len(row.records),
                                       "data": [dict(record) for record in row.records],
                                       "message": (f"{len(row.records)} {'' if live else 'synthetic '}record{'' if len(row.records) == 1 else 's'}; "
                                                   f"{'captured' if live else 'fixture timestamp'} "
                                                   f"{row.captured_at.astimezone(timezone.utc):%Y-%m-%d %H:%M:%S} UTC. "
                                                   f"{row.limitation}")}) for row in matching)
        categories.append(ReportCategory(category, CATEGORIES[category], results,
                                          introduction=LIVE_INTRODUCTIONS[category] if live else
                                          "Synthetic Microsoft Teams policy fixture; live collection is disabled."))
    if live:
        # Appendix A names the authentication actually used and keeps the technical limitations.
        source = {
            "interactive": CollectionSource(
                "Interactive Microsoft Teams PowerShell sign-in (read-only Get-Cs* commands)",
                "Fixed read-only commands run in a Microsoft Teams PowerShell session that the selected operator signed "
                "in to interactively; no application-issued token was used. Before collection, the signed-in account "
                "and tenant reported by Microsoft Teams PowerShell matched the approved operator and tenant, and the "
                "Microsoft Teams service confirmed the tenant. " + APPENDIX_LIMITATIONS),
            "dedicated": CollectionSource(
                "Delegated Microsoft Teams PowerShell, dedicated Teams app registration (read-only Get-Cs* commands)",
                "Fixed read-only commands run with the selected operator's delegated tokens issued to a dedicated "
                "Microsoft Teams app registration, acquired silently from the existing Microsoft sign-in session "
                "without an additional sign-in. Before collection, Microsoft Graph confirmed the tenant and the "
                "operator, and the Microsoft Teams service confirmed the tenant. " + APPENDIX_LIMITATIONS),
        }.get(verified_snapshot.authentication) or CollectionSource(
            "Delegated Microsoft Teams PowerShell (read-only Get-Cs* commands)",
            "Fixed read-only commands run with the selected operator's application-issued delegated tokens. "
            + APPENDIX_LIMITATIONS)
        return ServiceSection("teams", "Microsoft Teams", tuple(categories), source,
                              add_content=_content, fallback_introduction=SERVICE_FALLBACK_INTRODUCTION,
                              category_availability=False)
    return ServiceSection("teams", "Microsoft Teams", tuple(categories),
                          CollectionSource("Synthetic Microsoft Teams PowerShell fixture",
                                           "No tenant connection or PowerShell command was run. " + APPENDIX_LIMITATIONS),
                          add_content=_content, category_availability=False,
                          introduction="Offline configuration fixtures only; no tenant data was queried.")


def _content(blocks, category, depth, table_numbers):
    from m365_final_config_agents import add_heading, add_table, observed_value, record_introduction

    def shown(record, key):
        # Client-facing: missing is Not available, an explicit null is Not set, an explicit empty value is None.
        if key not in record:
            return NOT_AVAILABLE
        value = record[key]
        if value is None:
            return NOT_SET
        if value == "":
            return "None"
        if key in ENUMS:
            return ENUMS[key][value]
        if value == ALL_DOMAINS:
            return "All external domains" + (" except the blocked domains" if record.get("BlockedDomains") else "")
        if isinstance(value, tuple):
            return ("None" if not value else "\n".join(value) if len(value) <= MAX_DOMAINS_IN_CELL
                    else f"{len(value)} domains, listed below")
        return VALUE_NAMES.get(key, {}).get(value) or observed_value(value)

    def table(record, command, title, keys=None):
        keys = keys or tuple(FIELDS[command])
        rows = [(LABELS[key], shown(record, key)) for key in keys]
        add_table(blocks, ReportTable(rows, headers=("Configuration", "Value")), title, table_numbers)

    def name(record):
        # Microsoft Learn (Grant-CsExternalAccessPolicy): the policy name is the identity without its "Tag:" scope.
        return re.sub(r"^tag:(?=.)", "", record["Identity"], flags=re.IGNORECASE)

    def policy_inventory(records, command, title):
        # Inventory first: every returned policy, Global or custom.
        keys = INVENTORY_FIELDS[command]
        rows = [(name(record), "Organization default" if record["Identity"].casefold() == "global" else "Custom",
                 *(shown(record, key) for key in keys))
                for record in records]
        widths = (30, 16, *([54 // len(keys)] * len(keys)))
        add_table(blocks, ReportTable(rows, headers=("Policy name", "Scope", *(LABELS[key] for key in keys)),
                                      widths=widths, kind="inventory", keep_rows_whole=True), title, table_numbers)

    def source(command):
        # Client-facing status only; the exact source status and record count are listed in Appendix A.
        result = dict(category.results)[command]
        if not result["data"]:
            blocks.append(ReportParagraph(UNAVAILABLE_DETAILS if result["status"] != "empty" else
                                          "No policies are defined." if command in POLICY_SOURCES else
                                          "No settings are defined."))
        elif result["status"] == "partial":
            blocks.append(ReportParagraph("This list may be incomplete."))
        return result["data"]

    if category.key == "teams:guest-access":
        for command, heading in zip(SOURCES[category.key], ("Guest Messaging", "Guest Meetings", "Guest Calling")):
            add_heading(blocks, heading, 3)
            for record in source(command):
                table(record, command, heading + " settings")
        blocks.append(ReportParagraph(
            "These settings apply to guests in Microsoft Teams. Guest invitations and SharePoint guest access are "
            "configured separately in Microsoft Entra ID and SharePoint."
        ))
    elif category.key == "teams:external-access":
        add_heading(blocks, "Organization Settings", 3)
        tenant_command, policy_command = SOURCES[category.key]
        for record in source(tenant_command):
            table(record, tenant_command, "Federation organization settings")
            for key in DOMAIN_FIELDS:
                if isinstance(record.get(key), tuple) and len(record[key]) > MAX_DOMAINS_IN_CELL:
                    add_table(blocks, ReportTable([(name,) for name in record[key]], headers=("Domain",), kind="inventory"),
                              LABELS[key], table_numbers)
            if isinstance(record.get("AllowedDomains"), tuple) and record.get("BlockedDomains"):
                blocks.append(ReportParagraph("The blocked domains have no effect while only specific domains are allowed."))
        add_heading(blocks, "Policies", 3)
        records = source(policy_command)
        if records:
            policy_inventory(records, policy_command, "External access policy inventory")
        for record in records:
            add_heading(blocks, name(record), 4)
            # Presentation only (owner request 2026-12-16): the policy name in bold, as in the Azure document.
            blocks.append(record_introduction(name(record)))
            table(record, policy_command, "External access policy")
        blocks.append(ReportParagraph(
            "Effective external access also depends on the policy assigned to each user, which is not included in this "
            "report."
        ))
    elif category.key == "teams:messaging-policies":
        command = SOURCES[category.key][0]
        records = source(command)
        if records:
            policy_inventory(records, command, "Messaging policy inventory")
        for record in records:
            add_heading(blocks, name(record), 3)
            blocks.append(record_introduction(name(record)))
            table(record, command, "Messaging policy")
    elif category.key == "teams:messaging-settings":
        command = SOURCES[category.key][0]
        for record in source(command):
            table(record, command, "Organization messaging settings")
    else:
        command = SOURCES[category.key][0]
        records = source(command)
        if records:
            policy_inventory(records, command, "Meeting policy inventory")
        for record in records:
            add_heading(blocks, name(record), 3)
            blocks.append(record_introduction(name(record), tables=len(MEETING_GROUPS)))
            for heading, keys in MEETING_GROUPS:
                add_heading(blocks, heading, 4)
                if OPTIONAL_FIELDS.issuperset(keys) and not any(key in record for key in keys):
                    blocks.append(ReportParagraph(UNAVAILABLE_DETAILS))  # collected by an earlier frontend
                else:
                    table(record, command, heading + " settings", keys)
