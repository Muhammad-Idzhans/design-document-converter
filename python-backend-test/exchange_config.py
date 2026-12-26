"""Normalize and validate Exchange Online results for the shared Microsoft 365 renderer."""

import json
import re
from collections import Counter
from collections.abc import Sequence
from dataclasses import dataclass, replace
from datetime import datetime, timedelta, timezone
from uuid import UUID

from m365_final_config_agents import (
    INVALID_XML, NOT_RETURNED, CollectionSource, ReportCategory, ReportParagraph, ReportTable, ServiceSection,
    add_category_results, add_configuration, add_heading, add_record_introduction, add_table, add_workbook_heading,
    category_number, observed_value,
)


MAX_RECORDS = 2_000
MAX_PAYLOAD_BYTES = 7 * 1024 * 1024
MAX_PROPERTY_VALUES = 60_000
SERVICE_ID = "exchange"
SYNTHETIC_SOURCE = "Synthetic Exchange Online PowerShell fixture"
SYNTHETIC_ALERT_SOURCE = "Synthetic Security & Compliance PowerShell fixture"
LIVE_MAIL_FLOW_SOURCE = "Delegated Exchange Online PowerShell"
MAIL_FLOW = "exchange:mail-flow"
MAILBOXES = "exchange:mailboxes"
GROUPS = "exchange:groups"
ALERT_POLICIES = "exchange:alert-policies"
GROUP_COMMANDS = ("Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup")
SECRET_TEXT = re.compile(
    r"\bBearer\s+\S+|\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+"
    r"|-----BEGIN [A-Z ]*PRIVATE KEY-----"
    r"|\b(?:password|passwd|pwd|client[_ -]?secret|account[_ -]?key|"
    r"(?:access|refresh|id|auth)[_ -]?token)\s*[:=]\s*\S", re.IGNORECASE,
)
RECORD_ID = re.compile(r"[A-Za-z0-9][A-Za-z0-9_.:@-]{0,255}")

# Insertion order defines the report order.
CATEGORIES = {
    MAIL_FLOW: ("Mail Flow Settings", ("Get-TransportConfig", "Get-OrganizationConfig")),
    MAILBOXES: ("All Mailboxes", ("Get-EXOMailbox",)),
    GROUPS: ("Groups", GROUP_COMMANDS),
    ALERT_POLICIES: ("Alert Policies", ("Get-ProtectionAlert",)),
}

MAILBOX_FIELDS = {
    "DisplayName": "displayName",
    "PrimarySmtpAddress": "primarySmtpAddress",
    "RecipientTypeDetails": "recipientTypeDetails",
    "ArchiveStatus": "archiveStatus",
}

MAIL_FLOW_FIELDS = {
    "Get-TransportConfig": {
        "SmtpClientAuthenticationDisabled": ("smtpClientAuthenticationDisabled",),
        "AllowLegacyTLSClients": ("allowLegacyTlsClients",),
        "ReplyAllStormProtectionEnabled": ("replyAllStormProtection", "enabled"),
        "ReplyAllStormDetectionMinimumRecipients": ("replyAllStormProtection", "minimumRecipients"),
        "ReplyAllStormDetectionMinimumReplies": ("replyAllStormProtection", "minimumReplies"),
        "ReplyAllStormBlockDurationHours": ("replyAllStormProtection", "blockDurationHours"),
    },
    "Get-OrganizationConfig": {
        "DisablePlusAddressInRecipients": ("disablePlusAddressInRecipients",),
        "SendFromAliasEnabled": ("sendFromAliasEnabled",),
        "MessageRecallEnabled": ("messageRecall", "enabled"),
        "RecallReadMessagesEnabled": ("messageRecall", "recallReadMessagesEnabled"),
        "MessageRecallAlertRecipientsEnabled": ("messageRecall", "alertRecipientsEnabled"),
        "MessageRecallAlertRecipientsReadMessagesOnlyEnabled": ("messageRecall", "alertRecipientsReadMessagesOnlyEnabled"),
        "MessageRecallMaxRecallableAge": ("messageRecall", "maximumRecallableAge"),
    },
}
INVARIANT_TIMESPAN = re.compile(
    r"(?:(?P<days>[0-9]{1,8})\.)?(?P<clock>(?:[01][0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9])"
    r"(?:\.(?P<fraction>[0-9]{1,7}))?"
)
UTC_MAILBOX_TIMESTAMP = re.compile(r"[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9]{2}:[0-9]{2}:[0-9]{2}(?:\.[0-9]{1,7})?(?:Z|\+00:00)")
RECIPIENT_PROPERTIES = {
    "displayName": str, "alias": str, "primarySmtpAddress": str,
    "recipientTypeDetails": str, "emailAddresses": (str,),
}
GROUP_PROPERTIES = {
    "groupId": str, "description": str, "isDirSynced": bool, "groupType": str,
    "groupDomain": str, "createdAt": str,
}
PROPERTIES = {
    "Get-TransportConfig": {
        "smtpClientAuthenticationDisabled": bool, "allowLegacyTlsClients": bool,
        "replyAllStormProtection": {
            "enabled": bool, "minimumRecipients": int, "minimumReplies": int, "blockDurationHours": int,
        },
    },
    "Get-OrganizationConfig": {
        "disablePlusAddressInRecipients": bool, "sendFromAliasEnabled": bool,
        "messageRecall": {
            "enabled": bool, "recallReadMessagesEnabled": bool, "alertRecipientsEnabled": bool,
            "alertRecipientsReadMessagesOnlyEnabled": bool, "maximumRecallableAge": str,
        },
    },
    "Get-EXOMailbox": {
        **RECIPIENT_PROPERTIES, "userPrincipalName": str, "archiveStatus": str, "lastModifiedTime": str,
    },
    "Get-DistributionGroup": {
        **RECIPIENT_PROPERTIES, **GROUP_PROPERTIES, "moderationEnabled": bool,
        "requireSenderAuthenticationEnabled": bool,
    },
    "Get-UnifiedGroup": {
        **RECIPIENT_PROPERTIES, **GROUP_PROPERTIES, "accessType": str,
        "resourceProvisioningOptions": (str,), "isMembershipDynamic": bool, "invalidProperties": (str,),
        "requireSenderAuthenticationEnabled": bool,
    },
    "Get-DynamicDistributionGroup": {**RECIPIENT_PROPERTIES, **GROUP_PROPERTIES},
    "Get-ProtectionAlert": {
        "name": str, "description": str, "disabled": bool, "severity": str, "category": str,
        "policyType": str, "lastModifiedTime": str, "comment": str,
        "threatType": str, "condition": str, "operations": (str,),
        "aggregationType": str, "threshold": int, "timeWindowMinutes": int,
        "notification": {"enabled": bool, "recipients": (str,)},
    },
}
# Error text comes from fixed status mappings. Raw command errors and fixture
# identity or source labels are never accepted by the validator.
COVERAGE = {
    "captured": (None, "The fixture contains the complete result for this command."),
    "empty": (None, "The command completed in the fixture and returned no records."),
    "partial": ("incomplete_result", "The fixture simulates incomplete coverage. Available records are included."),
    "permission_denied": ("access_denied", "The fixture simulates insufficient permission for this command."),
    "unavailable": ("source_unavailable", "The command result is unavailable in this fixture."),
    "unsupported": ("unsupported_scope", "The fixture represents scope that the source does not support."),
    "retrieval_failed": ("source_failed", "The fixture simulates a failed command with no usable records."),
}
FIXTURE_ERRORS = {
    "command_timeout": ("retrieval_failed", "The fixture simulates a command timeout with no usable records."),
    "session_expired": ("unavailable", "The fixture simulates an expired session. This command returned no records."),
}
LIVE_COVERAGE = {
    "captured": "All expected settings were returned by this command.",
    "empty": "The command returned no settings object.",
    "partial": "Available settings are included.",
    "permission_denied": "The selected operator lacks access to this command.",
    "unavailable": "The command or its settings are unavailable in the current session.",
    "unsupported": "This command is unsupported in the current collection context.",
    "retrieval_failed": "The command did not yield usable settings.",
}


class ExchangeValidationError(ValueError):
    """A safe validation failure whose message does not include submitted values."""


@dataclass(frozen=True)
class ExchangeSourceResult:
    category_id: str
    command: str
    source: str
    captured_at: datetime
    status: str
    records: tuple[dict, ...]
    error_code: str | None
    coverage: str


@dataclass(frozen=True)
class ExchangeSnapshot:
    service_id: str
    verified_tenant_id: UUID | None
    results: tuple[ExchangeSourceResult, ...]
    verified_operator_id: UUID | None = None


@dataclass(frozen=True)
class MailFlowRead:
    """In-process read result from the collector, with original property names."""

    command: str
    captured_at: datetime
    status: str
    properties: dict | None = None


@dataclass(frozen=True)
class VerifiedExchangeOperator:
    """Backend context constructed after verifying the selected delegated session."""

    tenant_id: UUID
    operator_id: UUID


def validate_exchange_selection(selected: Sequence[str]) -> tuple[str, ...]:
    if (not isinstance(selected, (list, tuple)) or not 0 < len(selected) <= len(CATEGORIES)
            or any(not isinstance(key, str) or key not in CATEGORIES for key in selected)
            or len(set(selected)) != len(selected)):
        raise ExchangeValidationError("Select valid, distinct Exchange Online category IDs.")
    return tuple(key for key in CATEGORIES if key in selected)


def _unique_object(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ExchangeValidationError("Duplicate JSON property in Exchange Online results.")
        result[key] = value
    return result


def _timestamp(value):
    if not isinstance(value, str) or len(value) > 40 or "T" not in value:
        raise ExchangeValidationError("Exchange Online results require a timestamp with an explicit time zone.")
    try:
        captured = datetime.fromisoformat(value)
        if captured.utcoffset() is not None:
            return captured.astimezone(timezone.utc)
    except (ValueError, OverflowError):
        pass
    raise ExchangeValidationError("Exchange Online results require a timestamp with an explicit time zone.")


def _safe_text(value, maximum):
    return isinstance(value, str) and len(value) <= maximum and not (
        INVALID_XML.search(value) or SECRET_TEXT.search(value)
    )


def _validate_property(value, schema, budget, label):
    budget[0] -= 1
    if budget[0] < 0:
        raise ExchangeValidationError(f"{label} exceeds the supported configuration value limit.")
    if value is None:
        return  # An explicitly returned null is distinct from an omitted property.
    if isinstance(schema, dict) and isinstance(value, dict):
        if not value.keys() <= schema.keys():
            raise ExchangeValidationError(f"{label} contains a property outside the approved allowlist.")
        for key, child in value.items():
            _validate_property(child, schema[key], budget, label)
        return
    if isinstance(schema, tuple) and isinstance(value, list):
        for child in value:
            _validate_property(child, schema[0], budget, label)
        return
    if ((schema is str and _safe_text(value, 16_000))
            or (schema is bool and type(value) is bool)
            or (schema is int and type(value) is int and 0 <= value <= 2_147_483_647)):
        return
    raise ExchangeValidationError(f"{label} contains an invalid configuration value.")


def validate_exchange_results(
    selected: Sequence[str], payload: bytes, *, verified_tenant_id: UUID | None = None,
) -> ExchangeSnapshot:
    """Accept fixture payloads only. The optional tenant identity is separate trusted caller context."""
    categories = validate_exchange_selection(selected)
    if verified_tenant_id is not None and not isinstance(verified_tenant_id, UUID):
        raise ExchangeValidationError("Verified tenant context must be provided by the trusted caller.")
    if not isinstance(payload, bytes):
        raise ExchangeValidationError("Exchange Online results must be UTF-8 JSON bytes.")
    if len(payload) > MAX_PAYLOAD_BYTES:
        scope = ", ".join(CATEGORIES[key][0] for key in categories)
        raise ExchangeValidationError(f"Exchange Online results for {scope} exceed the 7 MiB payload limit.")
    try:
        body = json.loads(payload.decode("utf-8"), object_pairs_hook=_unique_object)
    except ExchangeValidationError:
        raise
    except (ValueError, RecursionError):
        raise ExchangeValidationError("Invalid Exchange Online result JSON.") from None
    if (not isinstance(body, dict) or body.keys() != {"serviceId", "results"}
            or body["serviceId"] != SERVICE_ID or not isinstance(body["results"], list)):
        raise ExchangeValidationError("Invalid Exchange Online result envelope.")

    expected = tuple((key, command) for key in categories for command in CATEGORIES[key][1])
    if len(body["results"]) != len(expected):
        raise ExchangeValidationError("Report one coverage result for every selected Exchange Online command.")
    results = {}
    record_count = 0
    identities = set()
    budget = [MAX_PROPERTY_VALUES]
    required = {"categoryId", "command", "capturedAt", "status", "records"}
    for result in body["results"]:
        if not isinstance(result, dict) or not required <= result.keys() <= required | {"errorCode"}:
            raise ExchangeValidationError("Invalid Exchange Online command result.")
        category_id, command = result["categoryId"], result["command"]
        key = (category_id, command)
        if not isinstance(category_id, str) or not isinstance(command, str) or key not in expected or key in results:
            raise ExchangeValidationError("Unexpected or duplicate Exchange Online command result.")
        label = f"{CATEGORIES[category_id][0]} ({command})"
        status, records = result["status"], result["records"]
        if not isinstance(status, str) or status not in COVERAGE or not isinstance(records, list):
            raise ExchangeValidationError(f"{label} has invalid collection coverage.")
        if ((status == "captured" and not records) or (records and status not in {"captured", "partial"})):
            raise ExchangeValidationError(f"{label} has records that do not match its collection status.")
        record_count += len(records)
        if record_count > MAX_RECORDS:
            raise ExchangeValidationError(f"{label} exceeds the export limit of 2,000 records across Exchange Online.")
        if category_id == MAIL_FLOW and len(records) > 1:
            raise ExchangeValidationError(f"{label} must contain at most one organization settings record.")
        schema = {"id": str, **PROPERTIES[command]}
        for record in records:
            identifier = record.get("id") if isinstance(record, dict) else None
            if not isinstance(identifier, str) or not RECORD_ID.fullmatch(identifier):
                raise ExchangeValidationError(f"{label} contains an invalid record identity.")
            if len(record) < 2:
                raise ExchangeValidationError(f"{label} contains a record without configuration properties.")
            # Group inventory rows can overlap across commands. Organization
            # settings from different commands describe different fields.
            identity = (category_id, command if category_id == "exchange:mail-flow" else "", identifier.casefold())
            if identity in identities:
                raise ExchangeValidationError(f"{label} contains a duplicate record identity.")
            identities.add(identity)
            _validate_property(record, schema, budget, label)

        error_code, coverage = COVERAGE[status]
        if "errorCode" in result:
            code = result["errorCode"]
            detail = FIXTURE_ERRORS.get(code) if isinstance(code, str) else None
            if detail is None or detail[0] != status:
                raise ExchangeValidationError(f"{label} has invalid collection error information.")
            error_code, coverage = code, detail[1]
        source = SYNTHETIC_ALERT_SOURCE if command == "Get-ProtectionAlert" else SYNTHETIC_SOURCE
        results[key] = ExchangeSourceResult(category_id, command, source, _timestamp(result["capturedAt"]),
                                            status, tuple(records), error_code, coverage)
    return ExchangeSnapshot(SERVICE_ID, verified_tenant_id, tuple(results[key] for key in expected))


def _normalize_duration(value):
    # Keep the seventh fractional digit of .NET's invariant TimeSpan format.
    if isinstance(value, timedelta) and value >= timedelta(0):
        hours, remaining = divmod(value.seconds, 3600)
        minutes, seconds = divmod(remaining, 60)
        value = f"{value.days}.{hours:02d}:{minutes:02d}:{seconds:02d}.{value.microseconds:06d}"
    match = INVARIANT_TIMESPAN.fullmatch(value) if isinstance(value, str) else None
    if not match:
        raise ExchangeValidationError("Invalid Mail Flow recall duration.")
    days = int(match["days"] or 0)
    fraction = (match["fraction"] or "").ljust(7, "0")
    return (f"{days}." if days else "") + match["clock"] + (
        f".{fraction}" if fraction != "0000000" else ""
    )


def _normalize_mail_flow_read(read):
    if (not isinstance(read, MailFlowRead) or not isinstance(read.command, str)
            or read.command not in MAIL_FLOW_FIELDS or not isinstance(read.captured_at, datetime)
            or not isinstance(read.status, str) or read.status not in COVERAGE):
        raise ExchangeValidationError("Invalid Mail Flow command result.")
    result = {
        "categoryId": MAIL_FLOW, "command": read.command, "capturedAt": read.captured_at.isoformat(),
        "status": read.status, "records": [],
    }
    if read.status not in {"captured", "partial"}:
        if read.properties is not None:
            raise ExchangeValidationError("Mail Flow properties do not match the command status.")
        return result, ""
    if not isinstance(read.properties, dict):
        raise ExchangeValidationError("Mail Flow settings require an object with original properties.")

    record = {"id": "transport-config" if read.command == "Get-TransportConfig" else "organization-config"}
    missing = []
    invalid = []
    for name, path in MAIL_FLOW_FIELDS[read.command].items():
        if name not in read.properties:
            missing.append(name)
            continue
        value = read.properties[name]
        schema = PROPERTIES[read.command][path[0]]
        if len(path) == 2:
            schema = schema[path[1]]
        try:
            if name == "MessageRecallMaxRecallableAge" and value is not None:
                value = _normalize_duration(value)
            _validate_property(value, schema, [1], "Mail Flow")
        except ExchangeValidationError:
            invalid.append(name)
            continue
        if len(path) == 2:
            record.setdefault(path[0], {})[path[1]] = value
        else:
            record[path[0]] = value

    if len(record) > 1:
        result["records"] = [record]
        if missing or invalid:
            result["status"] = "partial"
    else:
        result["status"] = "retrieval_failed" if invalid else "unavailable"
    gaps = (f" Missing properties: {', '.join(missing)}." if missing else "")
    gaps += f" Invalid properties: {', '.join(invalid)}." if invalid else ""
    return result, gaps


def normalize_mail_flow_results(
    reads: Sequence[MailFlowRead], *, verified_operator: VerifiedExchangeOperator | None = None,
) -> ExchangeSnapshot:
    """Normalize two in-process collector results before rendering.

    Live context must come from backend verification of the approved operator and
    tenant. This function performs no authentication and must never be called with
    browser-provided reads or identities. JSON validation remains fixture-only.
    """
    if verified_operator is not None and (
        not isinstance(verified_operator, VerifiedExchangeOperator)
        or not isinstance(verified_operator.tenant_id, UUID)
        or not isinstance(verified_operator.operator_id, UUID)
    ):
        raise ExchangeValidationError("Live Mail Flow requires verified delegated operator context.")
    if not isinstance(reads, (list, tuple)) or len(reads) != len(MAIL_FLOW_FIELDS):
        raise ExchangeValidationError("Report one coverage result for every Mail Flow command.")
    normalized = dict()
    gaps = {}
    for read in reads:
        result, detail = _normalize_mail_flow_read(read)
        command = result["command"]
        if command in normalized:
            raise ExchangeValidationError("Unexpected or duplicate Mail Flow command result.")
        normalized[command] = result
        gaps[command] = detail

    payload = json.dumps({"serviceId": SERVICE_ID, "results": list(normalized.values())}).encode("utf-8")
    snapshot = validate_exchange_results([MAIL_FLOW], payload)
    if verified_operator is None:
        return replace(snapshot, results=tuple(
            replace(result, coverage=result.coverage + gaps[result.command]) for result in snapshot.results
        ))
    return replace(
        snapshot, verified_tenant_id=verified_operator.tenant_id,
        verified_operator_id=verified_operator.operator_id,
        results=tuple(replace(
            result, source=LIVE_MAIL_FLOW_SOURCE, coverage=LIVE_COVERAGE[result.status] + gaps[result.command],
        ) for result in snapshot.results),
    )


def normalize_mailbox_result(records, status, captured_at, *, verified_operator: VerifiedExchangeOperator) -> ExchangeSnapshot:
    """Validate the allowlisted mailbox rows from a verified delegated session."""
    if (not isinstance(verified_operator, VerifiedExchangeOperator)
            or not isinstance(verified_operator.tenant_id, UUID) or not isinstance(verified_operator.operator_id, UUID)
            or not isinstance(records, list) or len(records) > MAX_RECORDS):
        raise ExchangeValidationError("Invalid delegated Exchange mailbox result.")
    normalized = []
    seen = set()
    missing = invalid = duplicate = unidentified = omitted = 0
    timestamp_missing = timestamp_invalid = timestamp_null = 0
    expected = {*MAILBOX_FIELDS, "ExternalDirectoryObjectId", "WhenChangedUTC"}
    for position, source in enumerate(records, 1):
        if not isinstance(source, dict) or not source.keys() <= expected:
            raise ExchangeValidationError("All Mailboxes returned a property outside the approved allowlist.")
        row = {}
        for name, field in MAILBOX_FIELDS.items():
            if name not in source:
                missing += 1
            elif source[name] is None or _safe_text(source[name], 16_000):
                row[field] = source[name]
            else:
                invalid += 1
        if "WhenChangedUTC" not in source:
            timestamp_missing += 1
        else:
            timestamp = source["WhenChangedUTC"]
            if timestamp is None:
                row["lastModifiedTime"] = None
                timestamp_null += 1
            elif isinstance(timestamp, str) and UTC_MAILBOX_TIMESTAMP.fullmatch(timestamp):
                try:
                    utc = _timestamp(timestamp)
                    row["lastModifiedTime"] = utc.isoformat(timespec="seconds").removesuffix("+00:00") + "Z"
                except ExchangeValidationError:
                    timestamp_invalid += 1
            else:
                timestamp_invalid += 1
        if not row:
            omitted += 1
            continue
        provider_id = source.get("ExternalDirectoryObjectId")
        smtp = row.get("primarySmtpAddress")
        try:
            identifier = str(UUID(provider_id)) if isinstance(provider_id, str) else None
        except ValueError:
            identifier = None
        if not identifier and isinstance(smtp, str) and "@" in smtp and RECORD_ID.fullmatch(smtp):
            identifier = smtp
        if not identifier:
            unidentified += 1
            identifier = f"mailbox-row-{position}"
        if identifier.casefold() in seen:
            duplicate += 1
            continue
        seen.add(identifier.casefold())
        normalized.append({"id": identifier, **row})

    gaps = []
    if status == "partial":
        gaps.append("The mailbox read stopped before completion.")
    for count, label in ((missing, "missing fields"), (invalid, "invalid fields"), (duplicate, "duplicate rows omitted"),
                         (unidentified, "rows without a stable mailbox identifier"), (omitted, "rows with no usable fields omitted")):
        if count:
            gaps.append(f"{count} {label}.")
    if status in {"captured", "partial"}:
        if timestamp_missing:
            gaps.append(f"Mailbox rows missing WhenChangedUTC: {timestamp_missing}.")
        if timestamp_invalid:
            gaps.append(f"Mailbox rows with invalid WhenChangedUTC: {timestamp_invalid}.")
        status = "partial" if gaps else status
    elif records:
        raise ExchangeValidationError("All Mailboxes records do not match the collection status.")
    command = CATEGORIES[MAILBOXES][1][0]
    snapshot = validate_exchange_results([MAILBOXES], json.dumps({"serviceId": SERVICE_ID, "results": [{
        "categoryId": MAILBOXES, "command": command, "capturedAt": captured_at,
        "status": status, "records": normalized,
    }]}, ensure_ascii=False).encode("utf-8"))
    coverage = {
        "captured": "The command returned the visible mailbox inventory for the operator's Exchange RBAC scope.",
        "empty": "The command returned no mailboxes in the operator's Exchange RBAC scope.",
        "partial": "Available mailbox rows are included.",
    }.get(status, LIVE_COVERAGE[status])
    if timestamp_null:
        gaps.append(f"Mailbox rows with null WhenChangedUTC: {timestamp_null}.")
    return replace(snapshot, verified_tenant_id=verified_operator.tenant_id, verified_operator_id=verified_operator.operator_id,
                   results=(replace(snapshot.results[0], source=LIVE_MAIL_FLOW_SOURCE, coverage=" ".join([coverage, *gaps])),))


GROUP_WIRE_FIELDS = {
    "ExternalDirectoryObjectId": "groupId", "DisplayName": "displayName", "Alias": "alias",
    "PrimarySmtpAddress": "primarySmtpAddress", "EmailAddresses": "emailAddresses",
    "IsDirSynced": "isDirSynced", "WhenCreatedUTC": "createdAt",
}
GROUP_TYPES = {
    "MailUniversalDistributionGroup": "Distribution",
    "MailUniversalSecurityGroup": "Mail-enabled security",
    "RoomList": "Room list",
}
GROUP_COVERAGE = {
    "captured": "The command returned the groups visible to the selected operator.",
    "empty": "The command returned no groups within the selected operator's scope.",
    "partial": "Available group records are included. Collection coverage is incomplete.",
    "permission_denied": "The selected operator lacks access to this command.",
    "unavailable": "This command is unavailable in the delegated Exchange session.",
    "retrieval_failed": "The command did not yield usable group records.",
}


def _group_uuid(value):
    try:
        identifier = UUID(value) if isinstance(value, str) else None
        return str(identifier) if identifier and identifier.int else None
    except ValueError:
        return None


def graph_group_read_path(directory_group_id):
    """Return the fixed, read-only v1.0 projection for a verified directory ID."""
    identifier = _group_uuid(directory_group_id)
    if not identifier:
        raise ExchangeValidationError("Graph group read requires a nonzero directory ID.")
    return (f"/v1.0/groups/{identifier}"
            "?$select=id,groupTypes,isAssignableToRole,securityEnabled")


def project_offline_group_graph_evidence(records, responses, *, verified_operator,
                                         evidence_tenant_id, evidence_operator_id,
                                         communities=None, native_mode_confirmed=False):
    """Project allowlisted Graph fixtures onto Exchange rows; never performs a read.

    This is deliberately not wired to the live export. A future server collector must
    establish delegated token provenance before supplying evidence to this function.
    """
    if (not isinstance(verified_operator, VerifiedExchangeOperator)
            or evidence_tenant_id != verified_operator.tenant_id
            or evidence_operator_id != verified_operator.operator_id
            or not isinstance(records, (list, tuple)) or len(records) > MAX_RECORDS
            or not isinstance(responses, dict) or len(responses) > MAX_RECORDS
            or type(native_mode_confirmed) is not bool):
        raise ExchangeValidationError("Graph fixture identity or size is invalid.")
    ids = [_group_uuid(row.get("groupId")) if isinstance(row, dict) else None for row in records]
    if len([item for item in ids if item]) != len(set(item for item in ids if item)):
        raise ExchangeValidationError("Ambiguous Exchange directory group ID.")
    if any(_group_uuid(key) != key for key in responses):
        raise ExchangeValidationError("Graph fixture contains an invalid group ID.")
    if not set(responses).issubset(set(item for item in ids if item)):
        raise ExchangeValidationError("Graph fixture contains an unmatched group ID.")
    community_ids = set()
    community_complete = False
    if communities is not None:
        if not isinstance(communities, dict) or set(communities) != {"pages", "complete"}:
            raise ExchangeValidationError("Invalid community fixture.")
        pages = communities["pages"]
        if not isinstance(pages, list) or len(pages) > 100 or type(communities["complete"]) is not bool:
            raise ExchangeValidationError("Invalid community pagination.")
        count = 0
        for page in pages:
            if not isinstance(page, list):
                raise ExchangeValidationError("Invalid community page.")
            count += len(page)
            if count > MAX_RECORDS:
                raise ExchangeValidationError("Community fixture exceeds the record limit.")
            for item in page:
                if not isinstance(item, dict) or set(item) != {"groupId"} or not _group_uuid(item["groupId"]):
                    raise ExchangeValidationError("Invalid community group ID.")
                community_ids.add(_group_uuid(item["groupId"]))
        community_complete = communities["complete"] and native_mode_confirmed
    projected = []
    for row, group_id in zip(records, ids):
        if not isinstance(row, dict):
            raise ExchangeValidationError("Invalid Exchange group record.")
        if any(not isinstance(key, str) or key.startswith("graph") for key in row):
            raise ExchangeValidationError("Exchange record contains untrusted enrichment.")
        item = dict(row)
        if group_id and group_id in responses:
            response = responses[group_id]
            if not isinstance(response, dict) or set(response) != {"status", "data"}:
                raise ExchangeValidationError("Invalid Graph fixture response.")
            status, data = response["status"], response["data"]
            if status not in {"captured", "not_found", "permission_denied", "throttled", "timeout", "partial"}:
                raise ExchangeValidationError("Invalid Graph fixture status.")
            if status == "captured":
                if (not isinstance(data, dict) or not set(data) <=
                        {"id", "groupTypes", "isAssignableToRole", "securityEnabled"}
                        or _group_uuid(data.get("id")) != group_id):
                    raise ExchangeValidationError("Graph group ID or property allowlist mismatch.")
                missing_value = object()
                types = data.get("groupTypes", missing_value)
                if types is missing_value:
                    item["graphDynamicMembership"] = "Not returned"
                elif types is None:
                    item["graphDynamicMembership"] = "Null"
                elif (isinstance(types, list) and len(types) <= 32
                      and all(isinstance(value, str) and len(value) <= 128 for value in types)):
                    item["graphDynamicMembership"] = "True" if "DynamicMembership" in types else "False"
                else:
                    item["graphDynamicMembership"] = "Invalid"
                for source, target in (("isAssignableToRole", "graphAssignableToRole"),
                                       ("securityEnabled", "graphSecurityEnabled")):
                    value = data.get(source, missing_value)
                    item[target] = (str(value) if type(value) is bool else "Null" if value is None
                                    else "Not returned" if value is missing_value else "Invalid")
            else:
                if data is not None:
                    raise ExchangeValidationError("Failed Graph read cannot contain group values.")
                marker = "Denied" if status == "permission_denied" else "Partial" if status in {"partial", "throttled", "timeout"} else "Not returned"
                for target in ("graphDynamicMembership", "graphAssignableToRole", "graphSecurityEnabled"):
                    item[target] = marker
        elif group_id:
            for target in ("graphDynamicMembership", "graphAssignableToRole", "graphSecurityEnabled"):
                item[target] = "Not returned"
        if group_id and communities is not None and row.get("groupType") == "Microsoft 365":
            item["graphIsYammerGroup"] = ("True" if group_id in community_ids else
                                          "False" if community_complete else "Unknown")
        projected.append(item)
    return projected


def _group_property(name, value):
    if value is None:
        return None
    if name in {"isDirSynced", "isMembershipDynamic"} and type(value) is bool:
        return value
    if name == "groupId":
        if value == "":
            return value
        identifier = _group_uuid(value)
        if identifier:
            return identifier
    elif name == "createdAt" and isinstance(value, str) and UTC_MAILBOX_TIMESTAMP.fullmatch(value):
        return _timestamp(value).isoformat(timespec="seconds").removesuffix("+00:00") + "Z"
    elif name == "resourceProvisioningOptions" and isinstance(value, list):
        if len(value) <= 32 and all(_safe_text(item, 256) for item in value):
            return value
    elif name == "description" and isinstance(value, list):
        # Get-DistributionGroup returns Description as a multi-valued string property; its lines are kept in order.
        if len(value) <= 64 and all(_safe_text(item, 16_000) for item in value) and len("\n".join(value)) <= 16_000:
            return "\n".join(value)
    elif name not in {"isDirSynced", "isMembershipDynamic", "emailAddresses", "createdAt", "resourceProvisioningOptions"} \
            and _safe_text(value, 16_000):
        return value
    raise ValueError


def normalize_group_results(sources, statuses, *, verified_operator: VerifiedExchangeOperator):
    """Project trusted per-command results into the shared Exchange snapshot."""
    if (not isinstance(verified_operator, VerifiedExchangeOperator)
            or not isinstance(verified_operator.tenant_id, UUID) or not isinstance(verified_operator.operator_id, UUID)
            or not isinstance(sources, dict) or set(sources) != set(GROUP_COMMANDS)
            or not isinstance(statuses, dict) or set(statuses) != set(GROUP_COMMANDS)):
        raise ExchangeValidationError("Groups requires verified delegated coverage for all three commands.")
    results, notes = [], {}
    seen = set()
    total_records = 0
    for command in GROUP_COMMANDS:
        result = sources[command]
        status = statuses[command]
        if (status not in GROUP_COVERAGE or not isinstance(result, dict)
                or set(result) != {"capturedAt", "records"} or not isinstance(result["records"], list)):
            raise ExchangeValidationError("Invalid delegated group collection result.")
        total_records += len(result["records"])
        if total_records > MAX_RECORDS:
            raise ExchangeValidationError("Groups exceeds the export limit of 2,000 records across Exchange Online.")
        if status not in {"captured", "partial"} and result["records"]:
            raise ExchangeValidationError("Group records do not match the collection status.")

        records = []
        missing, invalid = Counter(), Counter()
        duplicate = 0
        fields = GROUP_WIRE_FIELDS
        if command == "Get-UnifiedGroup":
            fields = {**fields, "Notes": "description", "AccessType": "accessType",
                      "ResourceProvisioningOptions": "resourceProvisioningOptions",
                      "IsMembershipDynamic": "isMembershipDynamic"}
        else:
            fields = {**fields, "Description": "description", "RecipientTypeDetails": "recipientTypeDetails"}
        for index, source in enumerate(result["records"], 1):
            allowed = fields.keys() | {"Guid", "Notes"}
            if not isinstance(source, dict) or not source.keys() <= allowed:
                raise ExchangeValidationError("Groups returned a property outside the approved allowlist.")
            row = {}
            aliases_incomplete = False
            for raw, field in fields.items():
                name = "Notes" if raw == "Description" and raw not in source and "Notes" in source else raw
                if name not in source:
                    if command != "Get-DynamicDistributionGroup" or raw not in {"RecipientTypeDetails", "IsDirSynced"}:
                        missing[raw] += 1
                    continue
                if field == "emailAddresses" and isinstance(source[name], list):
                    addresses = [item for item in source[name]
                                 if _safe_text(item, 320) and item.lower().startswith("smtp:") and len(item) > 5]
                    if len(addresses) != len(source[name]):
                        invalid[name] += 1
                        aliases_incomplete = True
                    if addresses or not source[name]:
                        row[field] = addresses
                    continue
                try:
                    row[field] = _group_property(field, source[name])
                except ValueError:
                    invalid[name] += 1
                    if field == "isMembershipDynamic":
                        # Recorded per group so the workbook shows Invalid rather than a missing or inferred value.
                        row.setdefault("invalidProperties", []).append(field)
            if not row:
                continue
            if command != "Get-DistributionGroup":
                row["groupType"] = "Microsoft 365" if command == "Get-UnifiedGroup" else "Dynamic distribution"
            elif "recipientTypeDetails" in row:
                subtype = row.pop("recipientTypeDetails")
                row["groupType"] = GROUP_TYPES.get(subtype, subtype)
            row.pop("recipientTypeDetails", None)
            smtp = row.get("primarySmtpAddress")
            local, _, domain = (smtp or "").rpartition("@")
            valid_smtp = smtp if local and domain and "@" not in local and not any(c.isspace() for c in smtp) else None
            if isinstance(row.get("emailAddresses"), list):
                row["emailAddresses"] = [address for address in row["emailAddresses"]
                                         if not address.startswith("SMTP:") and address[5:].casefold() != (smtp or "").casefold()]
                if aliases_incomplete and not row["emailAddresses"]:
                    # An empty list would claim that no alias exists; with unvalidated entries that is not established.
                    del row["emailAddresses"]
            if valid_smtp:
                row["groupDomain"] = domain
            elif "primarySmtpAddress" in row and smtp in (None, ""):
                row["groupDomain"] = smtp
            exchange_id = _group_uuid(source.get("Guid"))
            identities = {key for key in (row.get("groupId"), exchange_id) if key}
            if not identities and valid_smtp:
                identities.add(valid_smtp.casefold())
            if identities & seen:
                duplicate += 1
                seen.update(identities)
                continue
            seen.update(identities)
            smtp_id = valid_smtp if valid_smtp and RECORD_ID.fullmatch(valid_smtp) else None
            record_id = row.get("groupId") or exchange_id or smtp_id or f"{command}-row-{index}"
            records.append({"id": record_id, **row})
        if status == "captured" and (missing or invalid or duplicate or not records):
            status = "partial"
        detail = GROUP_COVERAGE[status]
        for kind, counts in (("Missing properties", missing), ("Invalid properties", invalid)):
            if counts:
                detail += f" {kind}: " + ", ".join(f"{name} ({count})" for name, count in sorted(counts.items())) + "."
        if duplicate:
            detail += f" Duplicate group records omitted: {duplicate}."
        if command == "Get-UnifiedGroup" and records:
            detail += (" Has Teams is True only where ResourceProvisioningOptions contains Team; other values are Unknown"
                       " because they do not establish False.")
        notes[command] = detail
        results.append({"categoryId": GROUPS, "command": command, "capturedAt": result["capturedAt"],
                        "status": status, "records": records})
    payload = json.dumps({"serviceId": SERVICE_ID, "results": results}, ensure_ascii=False).encode("utf-8")
    snapshot = validate_exchange_results([GROUPS], payload)
    return replace(snapshot, verified_tenant_id=verified_operator.tenant_id, verified_operator_id=verified_operator.operator_id,
                   results=tuple(replace(result, source=LIVE_MAIL_FLOW_SOURCE, coverage=notes[result.command])
                                 for result in snapshot.results))


LIVE_ALERT_SOURCE = "Delegated Security & Compliance PowerShell"
# Get-ProtectionAlert property names observed in the authorized diagnostic, mapped to the existing report contract
# in report order. IsSystemRule supplies the System/Custom type; WhenChangedUTC supplies the last modification.
# Description is not returned by the command, so it is not mapped from Comment or any other property.
ALERT_WIRE_FIELDS = {
    "Name": ("name",), "Category": ("category",), "Severity": ("severity",), "Disabled": ("disabled",),
    "IsSystemRule": ("policyType",), "ThreatType": ("threatType",), "Comment": ("comment",),
    "Filter": ("condition",), "Operation": ("operations",), "AggregationType": ("aggregationType",),
    "Threshold": ("threshold",), "TimeWindow": ("timeWindowMinutes",),
    "NotificationEnabled": ("notification", "enabled"), "NotifyUser": ("notification", "recipients"),
    "WhenChangedUTC": ("lastModifiedTime",),
}
ALERT_EXCLUSIONS = ("otherCategory", "disabled", "unclassified")


def _alert_property(name, value):
    if value is None:
        return None
    if name in {"Disabled", "NotificationEnabled"} and type(value) is bool:
        return value
    if name == "IsSystemRule" and type(value) is bool:
        return "System" if value else "Custom"
    if name in {"Threshold", "TimeWindow"} and type(value) is int and 0 <= value <= 2_147_483_647:
        return value
    if name == "WhenChangedUTC" and isinstance(value, str) and UTC_MAILBOX_TIMESTAMP.fullmatch(value):
        return _timestamp(value).isoformat(timespec="seconds").removesuffix("+00:00") + "Z"
    if name in {"Operation", "NotifyUser"} and isinstance(value, list):
        if len(value) <= 256 and all(_safe_text(item, 1024) for item in value):
            return value
    elif name not in {"Disabled", "NotificationEnabled", "IsSystemRule", "Threshold", "TimeWindow", "WhenChangedUTC"} \
            and _safe_text(value, 16_000):
        return value
    raise ValueError


def normalize_alert_policy_result(source, status, *, verified_operator: VerifiedExchangeOperator) -> ExchangeSnapshot:
    """Validate active MailFlow alert policies from a verified delegated Security & Compliance session.

    The worker filters by Category == MailFlow and Disabled == False before anything leaves the PowerShell process.
    This re-checks both values and fails closed on any other policy.
    """
    if (not isinstance(verified_operator, VerifiedExchangeOperator)
            or not isinstance(verified_operator.tenant_id, UUID) or not isinstance(verified_operator.operator_id, UUID)
            or not isinstance(source, dict) or set(source) != {"capturedAt", "records", "policiesRead", "excluded"}
            or not isinstance(source["records"], list) or len(source["records"]) > MAX_RECORDS
            or not isinstance(source["excluded"], dict) or set(source["excluded"]) != set(ALERT_EXCLUSIONS)
            or any(type(source["excluded"][key]) is not int or source["excluded"][key] < 0 for key in ALERT_EXCLUSIONS)
            or type(source["policiesRead"]) is not int
            or source["policiesRead"] != len(source["records"]) + sum(source["excluded"].values())
            or source["policiesRead"] > MAX_RECORDS or status not in COVERAGE):
        raise ExchangeValidationError("Invalid delegated Alert Policies result.")
    if source["records"] and status not in {"captured", "partial"}:
        raise ExchangeValidationError("Alert Policies records do not match the collection status.")
    records, seen = [], set()
    missing, invalid = Counter(), Counter()
    duplicate = omitted = 0
    for index, policy in enumerate(source["records"], 1):
        if not isinstance(policy, dict) or not policy.keys() <= {*ALERT_WIRE_FIELDS, "Guid"}:
            raise ExchangeValidationError("Alert Policies returned a property outside the approved allowlist.")
        if policy.get("Category") != "MailFlow" or policy.get("Disabled") is not False:
            raise ExchangeValidationError("Alert Policies returned a policy outside the active MailFlow scope.")
        row = {}
        for name, path in ALERT_WIRE_FIELDS.items():
            if name not in policy:
                missing[name] += 1
                continue
            try:
                value = _alert_property(name, policy[name])
            except ValueError:
                invalid[name] += 1
                continue
            if len(path) == 2:
                row.setdefault(path[0], {})[path[1]] = value
            else:
                row[path[0]] = value
        if not row:
            omitted += 1
            continue
        identifier = _group_uuid(policy.get("Guid")) or f"alert-policy-row-{index}"
        if identifier in seen:
            duplicate += 1
            continue
        seen.add(identifier)
        records.append({"id": identifier, **row})

    excluded = source["excluded"]
    gaps = []
    for kind, counts in (("Missing properties", missing), ("Invalid properties", invalid)):
        if counts:
            gaps.append(f"{kind}: " + ", ".join(f"{name} ({count})" for name, count in sorted(counts.items())) + ".")
    if duplicate:
        gaps.append(f"Duplicate alert policies omitted: {duplicate}.")
    if omitted:
        gaps.append(f"Alert policies with no usable properties omitted: {omitted}.")
    if excluded["unclassified"]:
        gaps.append(f"Policies whose Category or Disabled value could not be classified: {excluded['unclassified']}.")
    if status == "captured" and not records:
        status = "empty"
    if status in {"captured", "empty"} and gaps:
        status = "partial"
    read = source["policiesRead"]
    coverage = {
        "captured": f"The command returned {read} alert policies. The report includes the active MailFlow policies only.",
        "empty": f"The command returned {read} alert policies. None is an active MailFlow policy.",
        "partial": f"The command returned {read} alert policies. Available active MailFlow policies are included. "
                   "Collection coverage is incomplete.",
    }.get(status, LIVE_COVERAGE[status])
    if status in {"captured", "empty", "partial"}:
        coverage += (f" Excluded: {excluded['otherCategory']} in other categories, "
                     f"{excluded['disabled']} disabled MailFlow policies.")
    command = CATEGORIES[ALERT_POLICIES][1][0]
    snapshot = validate_exchange_results([ALERT_POLICIES], json.dumps({"serviceId": SERVICE_ID, "results": [{
        "categoryId": ALERT_POLICIES, "command": command, "capturedAt": source["capturedAt"],
        "status": status, "records": records,
    }]}, ensure_ascii=False).encode("utf-8"))
    return replace(snapshot, verified_tenant_id=verified_operator.tenant_id, verified_operator_id=verified_operator.operator_id,
                   results=(replace(snapshot.results[0], source=LIVE_ALERT_SOURCE, coverage=" ".join([coverage, *gaps])),))


def add_group_inventory(blocks, category, table_numbers):
    def cell(record, field):
        if field == "emailAddresses":
            value = record.get(field)
            return ("\n".join(item[5:] for item in value) or "None") if isinstance(value, list) else "Not available"
        if field not in record:
            return "Not applicable" if field == "accessType" and record.get("groupType") != "Microsoft 365" else NOT_RETURNED
        value = record[field]
        return "\n".join(value) if isinstance(value, list) and value else observed_value(value)

    overview, properties = [], []
    for _, result in category.results:
        for record in result.get("data", ()):
            name, email = cell(record, "displayName"), cell(record, "primarySmtpAddress")
            overview.append((name, cell(record, "alias"), email, cell(record, "groupType"),
                             cell(record, "accessType"), cell(record, "groupDomain")))
            reference = "\n".join(value for value in (name, email) if value != NOT_RETURNED) or NOT_RETURNED
            properties.append((reference, cell(record, "groupId"), cell(record, "description"),
                               cell(record, "emailAddresses"), cell(record, "isDirSynced"), cell(record, "createdAt")))
    add_table(blocks, ReportTable(overview, ("Group name", "Group alias", "Group primary email", "Group type",
                                           "Group privacy", "Group domain"), (18, 12, 25, 16, 15, 14)),
              "Groups inventory", table_numbers)
    add_table(blocks, ReportTable(properties, ("Group", "Group ID", "Description", "Group email aliases",
                                             "On-premises sync", "Created on (UTC)"), (18, 19, 18, 18, 13, 14)),
              "Group properties", table_numbers)


# New-ProtectionAlert documents these values. Others (for example CustomAggregation, the operation MailRedirect and the
# recipient TenantAdmins) are not described there and are shown as returned.
ALERT_VALUES = {"category": {"MailFlow": "Mail flow"}, "threatType": {"MailFlow": "Mail flow"},
                "aggregationType": {"SimpleAggregation": "When the activity reaches the threshold in the time window",
                                    "AnomalousAggregation": "When the volume of activity is unusual"}}


def _alert_display(key, value):
    """Client-facing form of one alert policy value; the date format is that of the Purview tables."""
    if key == "lastModifiedTime" and isinstance(value, str):
        try:
            return f"{_timestamp(value).astimezone(timezone.utc):%d %b %Y, %H:%M:%S} UTC"
        except ValueError:
            return value
    return ALERT_VALUES.get(key, {}).get(value, value) if isinstance(value, str) else value


def add_alert_policies(blocks, category, depth, table_numbers):
    policies = [{key: _alert_display(key, value) for key, value in policy.items()}
                for _, result in category.results for policy in result.get("data", ())]
    live = category.source is not None and category.source.name == LIVE_ALERT_SOURCE

    def cell(policy, key):
        return observed_value(policy[key]) if key in policy else NOT_RETURNED

    rows = []
    for policy in policies:
        disabled = policy.get("disabled")
        status = "Disabled" if disabled is True else "Active" if disabled is False else cell(policy, "disabled")
        rows.append((cell(policy, "name"), cell(policy, "severity"), status,
                     cell(policy, "policyType"), cell(policy, "lastModifiedTime")))
    add_table(blocks, ReportTable(rows, ("Alert name", "Severity", "Status", "Type", "Last modified"),
                                 (35, 13, 15, 15, 22)), "Alert policy inventory", table_numbers)
    # Individual policies are numbered subsections of the Alert Policies heading (reference Heading 3), so they appear in
    # the Word TOC. The number comes from the category heading that the shared builder has just added.
    prefix = category_number(blocks, category.heading or category.label)
    for index, policy in enumerate(policies, 1):
        name = policy.get("name") or f"Policy {index}"
        if prefix:
            add_heading(blocks, f"{prefix}.{index} {name}", prefix.count(".") + 2)
        else:
            add_heading(blocks, name, depth)
        # Live policies use the Exchange object GUID as their record identity; it is not a reference setting.
        details = {key: value for key, value in policy.items() if key != "id"} if live else policy
        start = len(blocks)
        add_configuration(blocks, details, depth + 1, category.label, table_numbers, name)
        add_record_introduction(blocks, start, name)


def add_exchange_content(blocks, category, depth, table_numbers):
    if category.key == ALERT_POLICIES:
        add_alert_policies(blocks, category, depth, table_numbers)
        return
    if category.key == MAIL_FLOW:
        for _, result in category.results:
            for record in result.get("data", ()):
                add_configuration(blocks, record, depth, category.label, table_numbers)
        return
    if category.key == GROUPS and category.embedded_workbook:
        blocks.append(ReportParagraph("The available group information is in the embedded workbook."))
        add_workbook_heading(blocks, "Detailed Group Inventory", depth)
        blocks.append(ReportParagraph("GROUPS_WORKBOOK_OBJECT"))
        blocks.append(ReportParagraph("GROUPS_WORKBOOK_LABEL"))
        return
    if category.key == MAILBOXES and category.embedded_workbook:
        # All_Mailboxes.xlsx is mandatory whenever rows exist; there is no Word table and no row threshold.
        add_workbook_heading(blocks, "Detailed Mailbox Inventory", depth)
        blocks.extend((ReportParagraph(MAILBOX_WORKBOOK[1]), ReportParagraph(MAILBOX_WORKBOOK[2])))
        return
    if category.key == GROUPS and category.source.name == LIVE_MAIL_FLOW_SOURCE:
        add_group_inventory(blocks, category, table_numbers)
        return
    if category.key != MAILBOXES or category.source.name != LIVE_MAIL_FLOW_SOURCE:
        add_category_results(blocks, category, depth, table_numbers)
        return
    add_table(blocks, ReportTable(mailbox_rows(category), MAILBOX_COLUMNS, (23, 30, 17, 12, 18)),
              category.label, table_numbers)


MAILBOX_COLUMNS = ("Display name", "Email address", "Recipient type", "Archive status", "Last modified time")
MAILBOX_WORKBOOK = ("All_Mailboxes.xlsx", "EXCHANGE_MAILBOXES_WORKBOOK_OBJECT", "EXCHANGE_MAILBOXES_WORKBOOK_LABEL")


def mailbox_rows(category):
    """Every validated mailbox row with its observed values; missing and null values keep distinct markers."""
    rows = []
    for _, result in category.results:
        for record in result.get("data", []):
            values = tuple(observed_value(record[field]) if field in record else NOT_RETURNED
                           for field in MAILBOX_FIELDS.values())
            rows.append((*values, record.get("lastModifiedTime") or NOT_RETURNED))
    return rows


def build_exchange_section(snapshot: ExchangeSnapshot, *, embed_group_workbook: bool = False) -> ServiceSection:
    """Adapt validated Exchange results without connecting to a tenant."""
    live = snapshot.verified_operator_id is not None
    record_label = "Records" if live else "Fixture records"
    timestamp_label = "collection timestamp" if live else "fixture timestamp"
    categories = []
    category_order = (MAILBOXES, GROUPS, ALERT_POLICIES, MAIL_FLOW) if live else CATEGORIES
    for key in category_order:
        label, _ = CATEGORIES[key]
        sources = [result for result in snapshot.results if result.category_id == key]
        if not sources:
            continue
        results = []
        for result in sources:
            note = f"{result.coverage} {record_label}: {len(result.records)}."
            row = {"status": result.status, "message": note}
            if result.records:
                row["data"] = list(result.records)
            results.append((result.command, row))
        attribution = " ".join(
            f"{result.command} {timestamp_label}: {result.captured_at:%Y-%m-%d %H:%M:%S} UTC."
            for result in sources
        )
        if live and key == ALERT_POLICIES:
            attribution += (
                " The inventory is limited to active alert policies whose Category is MailFlow and whose Disabled value is False."
                " Status shows the Disabled value. Notification Enabled shows NotificationEnabled separately."
                " Type is System when IsSystemRule is True and Custom when it is False."
                " Last modified shows WhenChangedUTC. Condition shows the Filter value. Triggered alerts are outside this scope."
            )
        elif key == ALERT_POLICIES:
            attribution += " The Alert Policies fixture validates report structure only. Live collection is pending approval."
            attribution += " Policy type, last modification, and detailed field availability remain unverified for live collection."
        if live and key == MAILBOXES:
            attribution += " Last modified time shows the mailbox recipient object's WhenChangedUTC value when available."
        if live and key == GROUPS:
            attribution += (
                " The inventory is limited to groups visible to the operator in Exchange Online. "
                "Aliases include SMTP addresses other than the primary address. The domain comes from the primary email. "
                "Privacy applies to Microsoft 365 Groups. Group ID is the external directory object ID when returned. "
                "Directory-only groups, member and owner lists, and directory-specific export fields are outside this scope."
            )
        source = CollectionSource(
            sources[0].source, attribution if live else f"{attribution} No tenant was queried.",
        )
        mailbox_workbook = live and key == MAILBOXES and any(result.records for result in sources)
        categories.append(ReportCategory(key, label, tuple(results), source=source,
                                         embedded_workbook=embed_group_workbook and key == GROUPS or mailbox_workbook))
    if live:
        from group_excel_embed import build_mailboxes_workbook

        mailboxes = next((category for category in categories if category.key == MAILBOXES
                          and category.embedded_workbook), None)
        return ServiceSection(
            snapshot.service_id, "Exchange Online", tuple(categories),
            CollectionSource(LIVE_MAIL_FLOW_SOURCE, "The backend verified the delegated operator and tenant."),
            add_content=add_exchange_content,
            embedded_workbooks=((*MAILBOX_WORKBOOK, build_mailboxes_workbook(mailbox_rows(mailboxes))),)
            if mailboxes else (),
        )
    return ServiceSection(
        snapshot.service_id, "Exchange Online", tuple(categories),
        CollectionSource("Synthetic fixtures", "This Exchange section uses synthetic configuration data."),
        add_content=add_exchange_content,
    )
