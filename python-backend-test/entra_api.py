import asyncio
import hashlib
import hmac
import ipaddress
import json
import math
import os
import re
import time
import uuid
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field, replace
from threading import Lock
from urllib.parse import quote, unquote
from datetime import datetime, timezone
from io import BytesIO

from fastapi import APIRouter, BackgroundTasks, Depends, Header, HTTPException, Request
from fastapi.responses import Response
from azure.core import MatchConditions
from azure.core.exceptions import ResourceExistsError, ResourceNotFoundError
from azure.cosmos.exceptions import CosmosResourceNotFoundError
from azure.storage.blob import ContentSettings
from PIL import Image, UnidentifiedImageError
from starlette.concurrency import run_in_threadpool
from starlette.datastructures import UploadFile

from config import (
    WRITER_DEPLOYMENT, AZURE_BLOB_CONTAINER_NAME,
    BlobServiceClient, cosmos_tasks_container,
)
from m365_final_config_agents import (DNS_STATUSES, DOCUMENT_OVERVIEW_LABELS, Overviews, dns_lookup_exclusion,
                                      entra_service_section, overview_diagnostics, public_domain_name,
                                      request_m365_overviews, unavailable_service_section)
from m365_final_config_docx import build_m365_report, build_report
from exchange_config import (
    ALERT_POLICIES, CATEGORIES as EXCHANGE_CATEGORIES, GROUPS, MAILBOXES, MAIL_FLOW, MAX_PAYLOAD_BYTES as MAX_EXCHANGE_BYTES,
    MAX_RECORDS as MAX_EXCHANGE_RECORDS, ExchangeSnapshot, MailFlowRead, VerifiedExchangeOperator,
    build_exchange_section, normalize_alert_policy_result, normalize_group_results, normalize_mailbox_result,
    normalize_mail_flow_results,
)
from group_excel_embed import build_groups_workbook
from defender_config import (DefenderSnapshot, DefenderValidationError, INITIAL_COMMANDS as LIVE_DEFENDER_COMMANDS,
                             LIVE_CATEGORY_LABELS as DEFENDER_CATEGORY_LABELS, build_defender_section,
                             validate_initial_defender_collection)
from purview_config import (CATEGORIES as PURVIEW_CATEGORIES, PurviewSnapshot, PurviewValidationError,
                            build_purview_section, select_purview_report_groups, validate_purview_collection)
from intune_config import (CATEGORIES as INTUNE_CATEGORIES, IntuneSnapshot, IntuneValidationError,
                           build_intune_section, validate_live_intune_collection)
from teams_config import (CATEGORIES as TEAMS_CATEGORIES, TeamsSnapshot, TeamsValidationError,
                          build_teams_section, validate_live_teams_collection)
from sharepoint_config import (CATEGORIES as SHAREPOINT_CATEGORIES, COMMAND_ROLES as SHAREPOINT_COMMAND_ROLES,
                               SharePointSnapshot, SharePointValidationError, build_sharepoint_section,
                               validate_live_sharepoint_collection)
from pricing import (compute_cost_summary, load_pricing_settings, unpriced_reason, uses_app_settings_rates,
                     uses_model_pricing)
from chat_request import merge_usage_buckets
from task_manager import ENTRA_BLOB_PREFIX, ENTRA_DOCUMENT_TYPE, document_environment, in_this_environment

router = APIRouter(prefix="/api/m365/entra")
GUID = re.compile(r"[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}", re.I)
DOMAIN = re.compile(r"[a-z0-9](?:[a-z0-9.-]{0,251}[a-z0-9])?", re.I)
# Per service (owner decision D2, 2026-12-16): each selected service keeps its individually accepted 2,000-record limit
# instead of one shared 2,000-record limit, and the explicit aggregate safety limit below bounds the whole document.
MAX_RECORDS = 2000
MAX_COMBINED_RECORDS = 10000
LIVE_EXCHANGE_CATEGORIES = (MAIL_FLOW, MAILBOXES, GROUPS, ALERT_POLICIES)
EXCHANGE_OVERVIEW_LABELS = tuple(EXCHANGE_CATEGORIES[key][0] for key in LIVE_EXCHANGE_CATEGORIES)
DEFENDER_OVERVIEW_LABELS = ("Inbound Anti-Spam", "DKIM Configuration", "Connection Filtering", "Outbound Anti-Spam",
                            "Anti-Phishing", "Anti Malware")
PURVIEW_OVERVIEW_LABELS = tuple(label for label, _ in PURVIEW_CATEGORIES.values())
INTUNE_OVERVIEW_LABELS = tuple(INTUNE_CATEGORIES.values())
TEAMS_OVERVIEW_LABELS = tuple(TEAMS_CATEGORIES.values())
SHAREPOINT_OVERVIEW_LABELS = tuple(SHAREPOINT_CATEGORIES.values())
SECTIONS = {
    "overview": "Tenant Overview and Properties",
    "defaults": "Security Defaults",
    "users": "Users",
    "deleted": "Deleted Users",
    "methods": "Authentication Methods",
    "sspr": "Password Reset (SSPR)",
    "policies": "Conditional Access Policies",
    "locations": "Named Locations",
    "domains": "Domains and DNS Requirements",
}
CATEGORY_LABELS = {
    **SECTIONS, **DEFENDER_CATEGORY_LABELS, **INTUNE_CATEGORIES, **TEAMS_CATEGORIES, **SHAREPOINT_CATEGORIES,
    **{key: EXCHANGE_CATEGORIES[key][0] for key in LIVE_EXCHANGE_CATEGORIES},
    **{key: label for key, (label, _) in PURVIEW_CATEGORIES.items()},
}
OBJECT_CATEGORIES = {"users", "deleted", "policies", "locations", "domains"}
STATUSES = {"captured", "empty", "partial", "permission_denied", "unsupported", "unavailable", "retrieval_failed"}
CREDENTIAL_FIELDS = {"accesstoken", "refreshtoken", "idtoken", "authorization", "password", "passwordprofile",
                     "clientsecret", "privatekey", "secrettext", "temporaryaccesspass"}
TOKEN_TEXT = re.compile(r"(?i)\bBearer\s+[A-Za-z0-9._~+/=-]+|\beyJ[A-Za-z0-9_-]+(?:\.[A-Za-z0-9_-]*){2,}")


def require_renderer_caller(authorization: str = Header("")):
    secret = os.getenv("ENTRA_RENDER_SECRET", "")
    if len(secret) < 32:
        raise HTTPException(503, "The Entra renderer is not configured.")
    if not hmac.compare_digest(authorization.encode(), ("Bearer " + secret).encode()):
        raise HTTPException(403, "The Entra renderer requires a trusted application request.")


def valid_id(category, identifier):
    pattern = DOMAIN if category == "domains" else GUID
    return category in OBJECT_CATEGORIES and isinstance(identifier, str) and pattern.fullmatch(identifier)


def safe_text(value, length):
    return isinstance(value, str) and len(value) <= length and not TOKEN_TEXT.search(value)


def validate_data(value, budget, depth=0):
    budget[0] -= 1
    if budget[0] < 0 or depth > 24:
        raise ValueError
    if isinstance(value, dict):
        for key, child in value.items():
            if not safe_text(key, 256) or re.sub(r"[^a-z0-9]", "", key.lower()) in CREDENTIAL_FIELDS:
                raise ValueError
            validate_data(child, budget, depth + 1)
    elif isinstance(value, list):
        for child in value:
            validate_data(child, budget, depth + 1)
    elif isinstance(value, str):
        if not safe_text(value, 16000):
            raise ValueError
    elif isinstance(value, float) and not math.isfinite(value):
        raise ValueError


def parse_snapshot(selected_json, snapshot_json, *, allow_empty=False):
    if len(selected_json) > 100000 or len(snapshot_json.encode()) > 7 * 1024 * 1024:
        raise HTTPException(413, "Select a smaller export scope.")
    try:
        paths = json.loads(selected_json)
        snapshot = json.loads(snapshot_json)
        if (not isinstance(paths, list) or len(paths) > MAX_RECORDS or (not paths and not allow_empty)
                or not isinstance(snapshot, dict)):
            raise ValueError
        selected = set()
        for path in paths:
            if not isinstance(path, str):
                raise ValueError
            category, separator, identifier = path.partition("/")
            if category not in SECTIONS or (separator and not valid_id(category, identifier)):
                raise ValueError
            selected.add((category, identifier or None))
        tenant = snapshot.get("tenant")
        raw_time = snapshot.get("captured")
        rows = snapshot.get("rows")
        if (not isinstance(tenant, str) or not GUID.fullmatch(tenant) or not safe_text(raw_time, 40)
                or not isinstance(rows, list) or len(rows) > MAX_RECORDS or bool(rows) != bool(paths)):
            raise ValueError
        captured = datetime.fromisoformat(raw_time.replace("Z", "+00:00"))
        if captured.tzinfo is None:
            raise ValueError

        sections = {category: [] for category in SECTIONS}
        covered = set()
        objects = set()
        budget = [60000]
        for row in rows:
            if not isinstance(row, dict) or set(row) - {"category", "id", "result"}:
                raise ValueError
            category, identifier, result = row.get("category"), row.get("id"), row.get("result")
            if (not isinstance(category, str) or category not in SECTIONS
                    or (identifier is not None and not valid_id(category, identifier)) or not isinstance(result, dict)
                    or set(result) - {"status", "message", "data"}):
                raise ValueError
            path = (category, identifier)
            parent = (category, None)
            if path not in selected and parent not in selected:
                raise ValueError
            if identifier and path in objects:
                raise ValueError
            if identifier:
                objects.add(path)
            covered.update({path, parent} & selected)
            status, message = result.get("status"), result.get("message")
            if not isinstance(status, str) or status not in STATUSES or (message is not None and not safe_text(message, 2000)):
                raise ValueError
            data = result.get("data")
            if status == "captured" and not isinstance(data, (dict, list)):
                raise ValueError
            if identifier and isinstance(data, dict) and data.get("id") != identifier:
                raise ValueError
            validate_data(data, budget)
            sections[category].append((SECTIONS[category], identifier or "", {**result, "message": message}))
        if not selected <= covered | {path for path in selected if path[1] and (path[0], None) in covered}:
            raise ValueError
        return tenant, captured.astimezone(timezone.utc), [row for rows in sections.values() for row in rows]
    except (ValueError, OverflowError, RecursionError):
        raise HTTPException(400, "The Entra configuration snapshot or selection is invalid.") from None


TASK_ID = re.compile(r"entra-[a-f0-9]{32}")
TASK_TTL_SECONDS = 30 * 60
MAX_RETAINED_TASKS = 16
DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
NO_CACHE = {"Cache-Control": "no-store"}
STORAGE_ERROR = "Microsoft 365 history storage is unavailable."
MISSING_TASK = "This Entra document is unavailable."

def verified_binding(request):
    """The renderer accepts tenant/operator evidence only from its authenticated application proxy."""
    raw = request.headers.get("x-m365-verified-binding")
    if request.headers.get("x-m365-verified-scope") is not None:
        raise HTTPException(403, "Unable to verify access.", headers=NO_CACHE)
    if raw is None:
        return None
    try:
        binding = json.loads(raw) if len(raw) <= 256 else None
        if (not isinstance(binding, dict) or set(binding) != {"tenant", "operator"}
                or any(not isinstance(value, str) or not GUID.fullmatch(value)
                       or value != value.lower() or not uuid.UUID(value).int for value in binding.values())):
            raise ValueError
        return binding
    except (ValueError, RecursionError):
        raise HTTPException(403, "Unable to verify access.", headers=NO_CACHE) from None


def task_binding_matches(record, binding):
    protected = "snapshotAuthorization" in record or "verifiedScope" in record
    if binding is None:
        return not protected  # A mode change cannot expose a Stage C artifact through Stage B.
    if not protected or record.get("tenantId") != binding["tenant"]:
        return False
    if "snapshotAuthorization" in record:
        saved = record["snapshotAuthorization"]
        if (not isinstance(saved, dict) or saved.get("version") != 1 or saved.get("owner") != record.get("owner")
                or not isinstance(saved.get("scope"), list) or not saved["scope"] or not saved.get("collectedAt")):
            return False
    else:
        # Older Stage C tasks already have renderer-validated provenance. Keep their metadata intact.
        saved = record["verifiedScope"]
        if (not isinstance(saved, dict) or saved.get("version") != 1
                or not isinstance(saved.get("resources"), list) or not saved["resources"]):
            return False
    return all(saved.get(key) == binding[key] for key in ("tenant", "operator"))


def snapshot_authorization(owner, binding, render_args, exchange, defender, purview, intune, teams, sharepoint):
    """Capture source coverage from the normalized renderer input, not the browser's selection."""
    if render_args[2] != binding["tenant"]:
        raise HTTPException(403, "Unable to verify access.", headers=NO_CACHE)
    scope = []

    def add(category, source, status, records):
        item = {"category": category, "source": source, "status": status, "recordCount": len(records)}
        if records:
            # Bind the exact collected projection without retaining an additional copy of configuration values.
            payload = json.dumps(records, sort_keys=True, separators=(",", ":"), default=str).encode()
            item["recordsDigest"] = hashlib.sha256(payload).hexdigest()
        scope.append(item)

    entra_categories = {label: category for category, label in SECTIONS.items()}
    for label, identifier, result in render_args[4]:
        data = result.get("data")
        add(entra_categories[label], "microsoft-graph-or-approved-dns", result["status"],
            [(identifier, data)] if data else [])
    for snapshot in (exchange, defender, purview, intune, teams, sharepoint):
        if snapshot is None:
            continue
        if (str(snapshot.verified_tenant_id) != binding["tenant"]
                or str(snapshot.verified_operator_id) != binding["operator"]):
            raise HTTPException(403, "Unable to verify access.", headers=NO_CACHE)
        has_results = isinstance(snapshot, (ExchangeSnapshot, DefenderSnapshot, PurviewSnapshot))
        for source in (snapshot.results if has_results else snapshot.sources):
            if snapshot is intune:
                add(source.category, source.path, source.status, source.records + source.unsupported_records)
            else:
                category = source.category_id if has_results else source.category
                add(category, source.command, source.status, source.records)
    if not any(item["status"] in ("captured", "empty") or item["recordCount"] for item in scope):
        if scope and all(item["status"] == "permission_denied" for item in scope):
            raise HTTPException(403, "You do not have access to the selected Microsoft 365 categories.", headers=NO_CACHE)
        raise HTTPException(422, "No selected Microsoft 365 configuration could be collected.", headers=NO_CACHE)
    return {"version": 1, "owner": owner, **binding, "collectedAt": render_args[3].isoformat(), "scope": scope}


@dataclass
class EntraTask:
    owner: str
    expires_at: float
    status: str = "queued"
    document: bytes | None = None
    progress: int = 50
    stage: str = "queued"
    ai_status: str = "pending"
    cost_metrics: dict | None = None
    cost_summary: dict | None = None
    persistence: str = "pending"
    retrying: bool = False
    generated_filename: str = "Entra_Final_Configuration"
    # Selected services that could not be collected (service IDs and names only); empty for a complete document.
    service_failures: list = field(default_factory=list)
    verified_binding: dict | None = None
    collection_limited: bool = False
    excluded_categories: list[str] = field(default_factory=list)


_tasks: dict[str, EntraTask] = {}
_tasks_lock = Lock()


def require_owner(x_entra_owner: str = Header("")):
    if not x_entra_owner or len(x_entra_owner) > 512:
        raise HTTPException(403, "The Entra renderer requires an authenticated owner.")
    return x_entra_owner


MAX_AUTHOR_LENGTH = 256


def report_author(value):
    """The Change Record author: the signed-in operator's display name, which only the authenticated Next.js proxy sets
    (URI-encoded) from its verified session, never from browser input. Returns None for anything else, so the document
    shows Not recorded."""
    if not isinstance(value, str) or not value or len(value) > 3 * 4 * MAX_AUTHOR_LENGTH:
        return None
    try:
        name = unquote(value, errors="strict")
    except UnicodeDecodeError:
        return None
    name = " ".join(name.split())
    if (not name or len(name) > MAX_AUTHOR_LENGTH
            or any(ord(char) < 32 or 0x7F <= ord(char) <= 0x9F or 0xD800 <= ord(char) <= 0xDFFF for char in name)):
        return None
    return name


def expire_task(task_id):
    with _tasks_lock:
        _tasks.pop(task_id, None)


def entra_storage(*, preflight=False):
    metadata = cosmos_tasks_container
    connection = os.getenv("AZURE_STORAGE_CONNECTION_STRING")
    if metadata is None or not BlobServiceClient or not connection:
        raise HTTPException(503, STORAGE_ERROR, headers=NO_CACHE)
    try:
        blobs = BlobServiceClient.from_connection_string(connection).get_container_client(AZURE_BLOB_CONTAINER_NAME)
        if preflight:
            properties = metadata.read()
            if properties["partitionKey"]["paths"] != ["/taskId"]:
                raise ValueError("The shared task container requires the taskId partition key.")
            if blobs.get_container_properties().get("public_access") is not None:
                raise ValueError("The shared Blob container must be private.")
    except Exception:
        raise HTTPException(503, STORAGE_ERROR, headers=NO_CACHE) from None
    return metadata, blobs


def stored_record(metadata, task_id):
    try:
        record = metadata.read_item(item=task_id, partition_key=task_id)
    except CosmosResourceNotFoundError:
        return None
    if (record.get("documentType") != ENTRA_DOCUMENT_TYPE or record.get("id") != task_id
            or record.get("taskId") != task_id or not in_this_environment(task_id, record)):
        return None
    return record


def owned_record(metadata, task_id, owner):
    record = stored_record(metadata, task_id)
    return record if record is not None and record.get("owner") == owner else None


def discard_pending(metadata, task_id, owner):
    try:
        record = owned_record(metadata, task_id, owner)
        if record and record["state"] == "pending":
            metadata.delete_item(item=task_id, partition_key=task_id, etag=record["_etag"],
                                 match_condition=MatchConditions.IfNotModified)
    except Exception:
        # A pending reservation is excluded from both history feeds and contains no document.
        pass


async def expire_temporary_task(task_id, owner, metadata):
    expire_task(task_id)
    await run_in_threadpool(discard_pending, metadata, task_id, owner)


def replace_record(metadata, record, **updates):
    body = {key: value for key, value in record.items() if not key.startswith("_")}
    body.update(updates)
    return metadata.replace_item(record["id"], body, etag=record["_etag"],
                                 match_condition=MatchConditions.IfNotModified)


def document_path(task_id):
    return f"{ENTRA_BLOB_PREFIX}{task_id}/Final_Configuration_Document.docx"


def document_blob(blobs, task_id):
    return blobs.get_blob_client(document_path(task_id))


def failure_summary(failures):
    return [{"service": failure.service, "name": failure.name,
             **({"reason": failure.reason} if failure.reason != "time_limit" else {})} for failure in failures]


def excluded_category_labels(authorization):
    """Only report a category exclusion when validated scope contains no usable result for it."""
    if not isinstance(authorization, dict) or not isinstance(authorization.get("scope"), list):
        return []
    outcomes = {}
    for item in authorization["scope"]:
        if not isinstance(item, dict):
            continue
        category = item.get("category")
        if isinstance(category, str) and category in CATEGORY_LABELS:
            outcomes.setdefault(category, []).append(item)
    excluded = []
    unavailable = {"permission_denied", "retrieval_failed", "unsupported", "unavailable"}
    for category, items in outcomes.items():
        if all(isinstance(item.get("status"), str) and item["status"] in unavailable
               and item.get("recordCount") == 0 for item in items):
            excluded.append(CATEGORY_LABELS[category])
    return excluded


def report_completeness(service_failures, excluded_categories, collection_limited):
    if service_failures or excluded_categories:
        return "partial"
    return "limited" if collection_limited else "complete"


def task_result(task):
    return {
        "status": task.status, "generated_filename": task.generated_filename,
        "progress": task.progress, "stage": task.stage, "ai_status": task.ai_status,
        "cost_metrics": task.cost_metrics, "cost_summary": task.cost_summary,
        "persistence": task.persistence,
        "completeness": report_completeness(task.service_failures, task.excluded_categories, task.collection_limited),
        "service_failures": task.service_failures, "excluded_categories": task.excluded_categories,
    }


def safe_failures(value):
    """Stored failure summaries from task metadata: known service IDs with their fixed names only."""
    if not isinstance(value, list):
        return []
    return [{"service": item["service"], "name": FAILURE_SERVICES[item["service"]][0],
             **({"reason": item["reason"]} if (item["service"], item.get("reason")) in STAGE_C_FAILURE_REASONS else {})}
            for item in value
            if isinstance(item, dict) and isinstance(item.get("service"), str)
            and item["service"] in FAILURE_SERVICES][:len(FAILURE_SERVICES)]


def history_result(record):
    result = {key: record.get(key) for key in (
        "id", "taskId", "documentType", "createdAt", "filename", "generated_filename", "progress",
        "stage", "ai_status", "cost_metrics", "cost_summary",
    )}
    state = record["state"]
    failures = safe_failures(record.get("serviceFailures"))
    excluded = excluded_category_labels(record.get("snapshotAuthorization"))
    completeness = report_completeness(failures, excluded, record.get("completeness") == "limited")
    return {**result, "status": "completed" if state == "saved" else state, "persistence": state,
            "completeness": completeness, "service_failures": failures, "excluded_categories": excluded}


def save_document(storage, task_id, owner, task=None):
    metadata, blobs = storage
    record = owned_record(metadata, task_id, owner)
    if record is None or record["state"] == "deleting":
        raise HTTPException(404, MISSING_TASK, headers=NO_CACHE)
    if record["state"] == "saved":
        return
    if record["state"] == "pending" and task and task.document is not None:
        settled = task_result(task)
        record = replace_record(metadata, record, state="saving", ttl=-1, progress=100, **{
            key: settled[key] for key in ("stage", "ai_status", "cost_metrics", "cost_summary")
        })
    if record["state"] != "saving":
        raise HTTPException(409, "The generated document is not available to save.", headers=NO_CACHE)
    blob = document_blob(blobs, task_id)
    if task and task.document is not None:
        try:
            blob.upload_blob(task.document, overwrite=False, content_settings=ContentSettings(content_type=DOCX))
        except ResourceExistsError:
            # A prior save may have uploaded the file before the metadata write failed.
            pass
    elif not blob.exists():
        raise HTTPException(409, "The temporary document is no longer available to save.", headers=NO_CACHE)
    replace_record(metadata, record, state="saved", blobPath=document_path(task_id))


def overview_services():
    return (("Microsoft Entra ID", tuple(SECTIONS.values())), ("Exchange Online", EXCHANGE_OVERVIEW_LABELS),
            ("Microsoft Defender for Office 365", DEFENDER_OVERVIEW_LABELS),
            ("Microsoft Purview", PURVIEW_OVERVIEW_LABELS), ("Microsoft Intune", INTUNE_OVERVIEW_LABELS),
            ("Microsoft Teams", TEAMS_OVERVIEW_LABELS), ("SharePoint & OneDrive", SHAREPOINT_OVERVIEW_LABELS))


def overview_labels(category_labels):
    """All approved overview labels for a document: the document sections, the selected services and their
    fixed category labels. None when any requested label is not an approved category label."""
    services = overview_services()
    if not category_labels or any(not any(label in labels for _, labels in services) for label in category_labels):
        return None
    selected = [name for name, labels in services if any(label in labels for label in category_labels)]
    return (*DOCUMENT_OVERVIEW_LABELS, *selected, *category_labels)


# One AI request per selected service (owner decision D5, 2026-12-16), at most this many at a time.
OVERVIEW_PARALLEL_REQUESTS = 4


def overview_request_groups(category_labels):
    """Approved labels per request: each selected service's name with its selected category labels; the document
    labels go with the first service, so a single-service document still makes exactly one request with the same
    labels as before. None when any requested label is not approved."""
    if overview_labels(category_labels) is None:
        return None
    groups = [(name, *(label for label in category_labels if label in labels))
              for name, labels in overview_services() if any(label in labels for label in category_labels)]
    groups[0] = (*DOCUMENT_OVERVIEW_LABELS, *groups[0])
    return groups


def merge_overview_results(results):
    """Combine per-service results: accepted prose, summed sanitized diagnostics and summed provider usage. A failed
    request only leaves its own labels on the deterministic wording."""
    accepted, diagnostics = {}, []
    for overviews, _, _ in results:
        accepted.update(overviews)
        diagnostics.append(getattr(overviews, "diagnostics", None) or {})
    states = {item.get("state") for item in diagnostics}
    reasons = {}
    for item in diagnostics:
        for reason, count in (item.get("reasons") or {}).items():
            reasons[reason] = reasons.get(reason, 0) + count
    merged = {"state": states.pop() if len(states) == 1 else "mixed", "reasons": reasons,
              **{key: sum(item.get(key, 0) for item in diagnostics)
                 for key in ("requested", "accepted", "rejected", "missing", "unexpected")}}
    measured = [(metrics, standard) for _, metrics, standard in results if metrics]
    metrics = {key: sum(item[key] for item, _ in measured)
               for key in ("llm_tokens_prompt", "llm_tokens_completion")} if measured else None
    combined = Overviews(accepted, merged)
    combined.llm_usage = merge_usage_buckets(*(getattr(overviews, "llm_usage", None) for overviews, _, _ in results)) or None
    return combined, metrics, bool(measured) and all(standard for _, standard in measured)


def overview_status(descriptions, requested):
    """completed only when every requested overview was accepted; disabled when AI is not configured."""
    diagnostics = getattr(descriptions, "diagnostics", None) or {}
    if diagnostics.get("state") == "not_configured":
        return "disabled"
    if requested and all(label in descriptions for label in requested):
        return "completed"
    return "partial" if descriptions else "unavailable"


def log_overview_diagnostics(descriptions):
    """One sanitized line: response state, counts and rejection reason categories only."""
    diagnostics = getattr(descriptions, "diagnostics", None)
    if not diagnostics:
        return
    reasons = ",".join(f"{reason}:{count}" for reason, count in sorted(diagnostics["reasons"].items())) or "none"
    print(f"[M365 AI] overviews state={diagnostics['state']} requested={diagnostics['requested']} "
          f"accepted={diagnostics['accepted']} missing={diagnostics['missing']} rejected={diagnostics['rejected']} "
          f"unexpected={diagnostics['unexpected']} reasons={reasons}")


def generate_entra_overviews(category_labels):
    """One AI request per selected service with approved labels only (m365_final_config_agents); usage is kept even
    if prose is unusable, and each service falls back to its deterministic wording independently."""
    groups = overview_request_groups(category_labels)
    if groups is None:
        return Overviews(diagnostics=overview_diagnostics("not_requested", ())), None, False
    if len(groups) == 1:
        return request_m365_overviews(groups[0])

    def request(labels):
        try:
            return request_m365_overviews(labels)
        except Exception:
            return Overviews(diagnostics=overview_diagnostics("request_failed", labels)), None, False

    with ThreadPoolExecutor(max_workers=min(OVERVIEW_PARALLEL_REQUESTS, len(groups))) as pool:
        return merge_overview_results(list(pool.map(request, groups)))


def lock_entra_cost(metrics, standard_rates):
    """The locked cost of the overview requests, or None (the cost is then shown as Unavailable, never estimated).

    Tokens priced by the app-settings rates need the existing attestation of the deployment and billing model in the
    app-settings document. Tokens of a deployment in model_pricing.json are priced from their own rates and need only
    the exchange rate. A deployment with no confirmed price is never priced with the app-settings rates."""
    if not metrics or (not standard_rates and not uses_model_pricing(metrics)):
        return None
    settings = load_pricing_settings()
    try:
        reason = unpriced_reason(metrics, settings)
        if reason:
            print(f"[M365 AI] cost not locked: {reason}")
            return None
        needs_app_rates = uses_app_settings_rates(metrics, settings)
    except Exception:
        return None
    if needs_app_rates and not standard_rates:
        return None
    # The app's generic price fields do not establish which deployment or billing model they cover.
    # These fields in the existing app-settings document attest to the applicability of those rates.
    if needs_app_rates and (not isinstance(settings, dict) or settings.get("llmDeployment") != WRITER_DEPLOYMENT
                            or settings.get("llmBillingMode") != "standard-token"):
        return None
    if not isinstance(settings, dict):
        return None
    try:
        for key in (("llmInput", "llmCompletion", "exchangeRate") if needs_app_rates else ("exchangeRate",)):
            raw = settings[key]
            if isinstance(raw, bool) or not math.isfinite(float(raw)) or float(raw) <= 0:
                return None
    except (KeyError, TypeError, ValueError, OverflowError):
        return None
    summary = compute_cost_summary(metrics, settings)
    if not summary or not all(math.isfinite(summary[key]) for key in ("total_usd", "total_myr")):
        return None
    return {**summary, "deployment": WRITER_DEPLOYMENT}


def exchange_groups_workbook(section):
    """Build the embedded inventory from the same validated rows as the Word tables."""
    category = next((item for item in section.categories if item.key == GROUPS), None)
    if category is None:
        return None
    records = [record for _, result in category.results for record in result.get("data", ())]
    statuses = {"captured": "Captured", "partial": "Partial", "empty": "No records",
                "permission_denied": "Permission denied", "unavailable": "Not available",
                "retrieval_failed": "Not collected", "unsupported": "Not supported"}
    coverage = [(command, statuses.get(result["status"], result["status"]), str(len(result.get("data", ()))),
                 re.sub(r"\s*Records: [0-9]+\.$", "", result.get("message", "")))
                for command, result in category.results]
    return build_groups_workbook(records, coverage=coverage)


def build_task_document(task_id, render_args, category_labels, storage, *, exchange: ExchangeSnapshot | None = None,
                        defender: DefenderSnapshot | None = None, purview: PurviewSnapshot | None = None,
                        intune: IntuneSnapshot | None = None, teams: TeamsSnapshot | None = None,
                        sharepoint: SharePointSnapshot | None = None, author: str | None = None,
                        failures: tuple["ServiceFailure", ...] = ()):
    with _tasks_lock:
        task = _tasks.get(task_id)
        if task is None or task.expires_at <= time.monotonic():
            return
        task.status = "processing"
        task.stage = "overview"
        task.ai_status = "running"
    try:
        descriptions, metrics, standard_rates = generate_entra_overviews(category_labels)
    except Exception:
        descriptions, metrics, standard_rates = (Overviews(diagnostics=overview_diagnostics("request_failed", ())),
                                                    None, False)
    log_overview_diagnostics(descriptions)
    # The stored token totals keep their existing shape; the usage by deployment is only needed to price the lock,
    # and the rates applied are recorded in the locked cost_summary.
    lock_metrics = metrics
    if metrics and getattr(descriptions, "llm_usage", None):
        lock_metrics = {**metrics, "llm_usage": descriptions.llm_usage}
    try:
        summary = lock_entra_cost(lock_metrics, standard_rates)
    except Exception:
        summary = None
    with _tasks_lock:
        if task_id not in _tasks or task.expires_at <= time.monotonic():
            return
        requested = overview_labels(category_labels) or ()
        task.ai_status = overview_status(descriptions, requested)
        if task.ai_status == "completed":
            task.progress = 85
        task.cost_metrics = metrics
        task.cost_summary = summary
        task.stage = "render"
    try:
        if (exchange is None and defender is None and purview is None and intune is None and teams is None
                and sharepoint is None and not failures):
            document = build_report(*render_args, overviews=descriptions, task_id=task_id, author=author)
        else:
            project, client, tenant, captured, sections, logo = render_args
            services = [entra_service_section(client, captured, sections, descriptions)] if sections else []
            group_workbook = None
            failed = {failure.service: failure for failure in failures}

            def add_unavailable(service_id):
                # A selected service that could not be collected keeps its place, marked Not available (D1).
                if service_id in failed:
                    failure = failed[service_id]
                    services.append(unavailable_service_section(
                        service_id, failure.name, failure.labels(),
                        "Microsoft Defender (Email Security)" if service_id == "defender" else None))
            add_unavailable("exchange")
            if exchange is not None:
                if exchange.verified_operator_id is None or exchange.verified_tenant_id != uuid.UUID(tenant):
                    raise ValueError("Exchange results require verified provenance for the report tenant.")
                has_groups = any(result.category_id == GROUPS for result in exchange.results)
                exchange_section = build_exchange_section(exchange, embed_group_workbook=has_groups)
                group_workbook = exchange_groups_workbook(exchange_section)
                services.append(replace(exchange_section, categories=tuple(
                    replace(category, overview=descriptions.get(category.label)) for category in exchange_section.categories
                )))
            add_unavailable("defender")
            if defender is not None:
                if defender.verified_tenant_id != uuid.UUID(tenant) or defender.verified_operator_id is None:
                    raise ValueError("Defender results require verified provenance for the report tenant.")
                defender_section = build_defender_section(defender)
                services.append(replace(defender_section, categories=tuple(
                    replace(category, overview=descriptions.get(category.label)) for category in defender_section.categories
                )))
            add_unavailable("purview")
            if purview is not None:
                if purview.verified_tenant_id != uuid.UUID(tenant) or purview.verified_operator_id is None:
                    raise ValueError("Purview results require verified provenance for the report tenant.")
                purview_section = build_purview_section(purview)
                services.append(replace(purview_section, categories=tuple(
                    replace(category, overview=descriptions.get(category.label)) for category in purview_section.categories
                )))
            add_unavailable("intune")
            if intune is not None:
                if intune.verified_tenant_id != uuid.UUID(tenant) or not intune.verified_operator_id.int:
                    raise ValueError("Intune results require verified provenance for the report tenant.")
                intune_section = build_intune_section(intune.sources, verified_snapshot=intune)
                services.append(replace(intune_section, categories=tuple(
                    replace(category, overview=descriptions.get(category.label)) for category in intune_section.categories
                )))
            # Combined documents follow the roadmap order (owner decision D7): SharePoint & OneDrive, then Teams.
            add_unavailable("sharepoint")
            if sharepoint is not None:
                if sharepoint.verified_tenant_id != uuid.UUID(tenant) or not sharepoint.verified_operator_id.int:
                    raise ValueError("SharePoint results require verified provenance for the report tenant.")
                sharepoint_section = build_sharepoint_section(sharepoint.sources, verified_snapshot=sharepoint)
                services.append(replace(sharepoint_section, categories=tuple(
                    replace(category, overview=descriptions.get(category.label))
                    for category in sharepoint_section.categories
                )))
            add_unavailable("teams")
            if teams is not None:
                if teams.verified_tenant_id != uuid.UUID(tenant) or not teams.verified_operator_id.int:
                    raise ValueError("Teams results require verified provenance for the report tenant.")
                teams_section = build_teams_section(teams.sources, verified_snapshot=teams)
                services.append(replace(teams_section, categories=tuple(
                    replace(category, overview=descriptions.get(category.label)) for category in teams_section.categories
                )))
            document = build_m365_report(project, client, tenant, services, logo, group_workbook=group_workbook,
                                         overviews=descriptions, task_id=task_id, author=author)
    except Exception:
        with _tasks_lock:
            task.status = "failed"
        discard_pending(storage[0], task_id, task.owner)
        return
    with _tasks_lock:
        task.document = document
    try:
        save_document(storage, task_id, task.owner, task)
    except Exception:
        with _tasks_lock:
            task.persistence = "temporary"
            task.progress = 100
            task.status = "completed"
    else:
        expire_task(task_id)


@router.post("/generate", status_code=202, dependencies=[Depends(require_renderer_caller)])
async def generate(request: Request, background_tasks: BackgroundTasks, owner: str = Depends(require_owner)):
    # Authenticate before reading multipart data. The same-origin proxy bounds the request.
    binding = verified_binding(request)
    verified_exchange = request.headers.get("x-m365-verified-exchange") == "1"
    verified_defender = request.headers.get("x-m365-verified-defender") == "1"
    verified_purview = request.headers.get("x-m365-verified-purview") == "1"
    verified_intune = request.headers.get("x-m365-verified-intune") == "1"
    verified_teams = request.headers.get("x-m365-verified-teams") == "1"
    verified_sharepoint = request.headers.get("x-m365-verified-sharepoint") == "1"
    public_dns = request.headers.get("x-m365-public-dns") == "1"
    service_failures = request.headers.get("x-m365-service-failures") == "1"
    author = report_author(request.headers.get("x-entra-author"))
    # Every service is collected by the Next.js server on Windows; this renderer only builds and stores documents. On
    # another operating system it accepts Intune, Teams and SharePoint data only when explicitly enabled. The caller,
    # owner and binding checks above and every validation below apply either way.
    runtime_refused = os.name != "nt" and os.getenv("ENTRA_ALLOW_LINUX_RENDERING") != "1"
    if verified_intune and runtime_refused:
        raise HTTPException(404, "Intune collection requires the approved local Windows runtime.", headers=NO_CACHE)
    if verified_teams and runtime_refused:
        raise HTTPException(404, "Teams collection requires the approved local Windows runtime.", headers=NO_CACHE)
    if verified_sharepoint and runtime_refused:
        raise HTTPException(404, "SharePoint collection requires the approved local Windows runtime.", headers=NO_CACHE)
    # Combined generation (Stage B, 2026-12-16): SharePoint & OneDrive with any other service. The SharePoint-only
    # selection keeps its own unchanged export; every service keeps its own validation.
    exchange = None
    defender = None
    purview = None
    intune = None
    teams = None
    sharepoint = None
    async with request.form(max_files=1, max_fields=4 + int(verified_exchange) + int(verified_defender)
                            + int(verified_purview) + int(verified_intune) + int(verified_teams)
                            + int(verified_sharepoint) + int(public_dns) + int(service_failures)) as form:
        fields = [form.get(name) for name in ("projectTitle", "clientName", "selected", "snapshot")]
        logo = form.get("logo")
        if not all(isinstance(field, str) for field in fields) or (
            logo is not None and not isinstance(logo, UploadFile)
        ):
            raise HTTPException(400, "Submit a valid Entra configuration snapshot.")
        failures = ()
        if service_failures:
            verified = {service for service, flag in (
                ("exchange", verified_exchange), ("defender", verified_defender), ("purview", verified_purview),
                ("intune", verified_intune), ("teams", verified_teams), ("sharepoint", verified_sharepoint)) if flag}
            try:
                failures = parse_service_failures(form.get("serviceFailures"), verified, stage_c=binding is not None)
            except (KeyError, TypeError, ValueError, RecursionError):
                raise HTTPException(400, "The Microsoft 365 collection status is invalid.") from None
        if verified_sharepoint:
            render_args, exchange, defender, purview, intune, teams, sharepoint = await run_in_threadpool(
                prepare_mixed_sharepoint_export, *fields, logo, form.get("sharePointReads"),
                form.get("teamsReads") if verified_teams else None,
                form.get("intuneReads") if verified_intune else None,
                form.get("purviewReads") if verified_purview else None,
                form.get("defenderReads") if verified_defender else None,
                form.get("exchangeReads") if verified_exchange else None)
        elif verified_teams:
            render_args, exchange, defender, purview, intune, teams = await run_in_threadpool(
                prepare_mixed_teams_export, *fields, logo, form.get("teamsReads"),
                form.get("intuneReads") if verified_intune else None,
                form.get("purviewReads") if verified_purview else None,
                form.get("defenderReads") if verified_defender else None,
                form.get("exchangeReads") if verified_exchange else None)
        elif verified_intune:
            render_args, exchange, defender, purview, intune = await run_in_threadpool(
                prepare_mixed_intune_export, *fields, logo, form.get("intuneReads"),
                form.get("purviewReads") if verified_purview else None,
                form.get("defenderReads") if verified_defender else None,
                form.get("exchangeReads") if verified_exchange else None)
        elif verified_purview:
            render_args, exchange, defender, purview = await run_in_threadpool(
                prepare_purview_export, *fields, logo, form.get("purviewReads"),
                form.get("defenderReads") if verified_defender else None,
                form.get("exchangeReads") if verified_exchange else None)
        elif verified_defender:
            render_args, exchange, defender = await run_in_threadpool(
                prepare_defender_export, *fields, logo, form.get("defenderReads"),
                form.get("exchangeReads") if verified_exchange else None)
        elif verified_exchange:
            render_args, exchange = await run_in_threadpool(prepare_exchange_export, *fields, logo, form.get("exchangeReads"))
        else:
            render_args = await run_in_threadpool(prepare_snapshot, *fields, logo)
        if public_dns:
            render_args = await run_in_threadpool(add_public_dns, render_args, form.get("dnsReads"))
    # A document is never generated for failed services alone: at least one selected service must have been collected.
    if failures and not (render_args[4] or any(section is not None for section in
                                               (exchange, defender, purview, intune, teams, sharepoint))):
        raise HTTPException(400, "No selected Microsoft 365 service could be collected.", headers=NO_CACHE)
    authorization = snapshot_authorization(owner, binding, render_args, exchange, defender, purview, intune, teams,
                                           sharepoint) if binding is not None else None
    collection_limited = bool(authorization and any(item["status"] not in ("captured", "empty")
                                                   for item in authorization["scope"]))
    excluded = excluded_category_labels(authorization)
    task_id = "entra-" + uuid.uuid4().hex
    title = re.sub(r"[^\w-]+", "_", render_args[0]).strip("_")[:100]
    filename = f"{title}_Microsoft_365_Configuration" if title else "Entra_Final_Configuration"
    with _tasks_lock:
        if len(_tasks) >= MAX_RETAINED_TASKS:
            raise HTTPException(503, "Entra generation is busy. Please try again later.")
        _tasks[task_id] = EntraTask(owner, time.monotonic() + TASK_TTL_SECONDS, generated_filename=filename,
                                    service_failures=failure_summary(failures), verified_binding=binding,
                                    collection_limited=collection_limited, excluded_categories=excluded)
    try:
        storage = await run_in_threadpool(entra_storage, preflight=True)
        metadata, _ = storage
        await run_in_threadpool(metadata.create_item, {
            "id": task_id, "taskId": task_id, "owner": owner, "tenantId": render_args[2],
            "documentType": ENTRA_DOCUMENT_TYPE, "state": "pending", "ttl": -1,
            # Test and Production share this database: only the environment that made a document lists, opens or deletes it.
            "environment": document_environment()["name"], "storage": {"container": document_environment()["container"]},
            "filename": render_args[0], "generated_filename": filename,
            "createdAt": datetime.now(timezone.utc).isoformat(),
            # Partial generation is recorded with the document: service IDs and names only (owner decision D1).
            "completeness": report_completeness(failures, excluded, collection_limited),
            "serviceFailures": failure_summary(failures),
            **({"snapshotAuthorization": authorization} if authorization is not None else {}),
        })
    except Exception:
        expire_task(task_id)
        raise HTTPException(503, STORAGE_ERROR + " No AI request was started.", headers=NO_CACHE) from None
    asyncio.get_running_loop().call_later(
        TASK_TTL_SECONDS, lambda: asyncio.create_task(expire_temporary_task(task_id, owner, metadata))
    )
    captured_labels = {section for section, _, _ in render_args[4]}
    category_labels = tuple(label for label in SECTIONS.values() if label in captured_labels)
    if exchange is not None:
        category_labels += tuple(EXCHANGE_CATEGORIES[key][0] for key in dict.fromkeys(result.category_id for result in exchange.results))
    if defender is not None:
        category_labels += tuple(label for key, label in zip(LIVE_DEFENDER_COMMANDS, DEFENDER_OVERVIEW_LABELS)
                                 if any(result.category_id == key for result in defender.results))
    if purview is not None:
        category_labels += tuple(PURVIEW_CATEGORIES[result.category_id][0] for result in purview.results)
    if intune is not None:
        category_labels += tuple(INTUNE_CATEGORIES[key] for key in dict.fromkeys(source.category for source in intune.sources))
    if teams is not None:
        category_labels += tuple(TEAMS_CATEGORIES[key] for key in dict.fromkeys(source.category for source in teams.sources))
    if sharepoint is not None:
        category_labels += tuple(SHAREPOINT_CATEGORIES[key]
                                 for key in dict.fromkeys(source.category for source in sharepoint.sources))
    background_tasks.add_task(build_task_document, task_id, render_args, category_labels, storage,
                              exchange=exchange, defender=defender, purview=purview, intune=intune, teams=teams,
                              sharepoint=sharepoint, author=author, failures=failures)
    return {"task_id": task_id}


@router.get("/tasks", dependencies=[Depends(require_renderer_caller)])
def list_entra_tasks(request: Request, response: Response, owner: str = Depends(require_owner)):
    binding = verified_binding(request)
    metadata, _ = entra_storage()
    try:
        records = metadata.query_items(
            query=("SELECT * FROM c WHERE c.owner = @owner AND c.documentType = @type "
                   "AND c.state IN ('saved', 'saving', 'deleting') ORDER BY c.createdAt DESC"),
            parameters=[{"name": "@owner", "value": owner}, {"name": "@type", "value": ENTRA_DOCUMENT_TYPE}],
            enable_cross_partition_query=True,
        )
        result = [history_result(record) for record in records
                  if record.get("owner") == owner and task_binding_matches(record, binding)
                  and in_this_environment(record["id"], record)]
    except Exception:
        raise HTTPException(503, STORAGE_ERROR, headers=NO_CACHE) from None
    response.headers.update(NO_CACHE)
    return {"data": result}


def temporary_task(task_id, owner, binding=None):
    if not TASK_ID.fullmatch(task_id):
        raise HTTPException(404, MISSING_TASK, headers=NO_CACHE)
    with _tasks_lock:
        task = _tasks.get(task_id)
        if task is not None and (task.owner != owner or task.verified_binding != binding):
            raise HTTPException(404, MISSING_TASK, headers=NO_CACHE)
        return task if task is not None and task.expires_at > time.monotonic() else None


@router.get("/tasks/{task_id}", dependencies=[Depends(require_renderer_caller)])
def get_entra_task(task_id: str, request: Request, response: Response, owner: str = Depends(require_owner),
                   document: bool = False, filename: str = "Entra_Final_Configuration"):
    binding = verified_binding(request)
    # History is shared: a saved document opens for everyone the application proxy asks for. Everything else stays with the
    # creator and the verified connection it was made with; deleting has the same exception (delete_entra_task).
    shared = request.headers.get("x-shared-history") == "1"
    task = temporary_task(task_id, owner, binding)
    if task is not None and task.status != "completed":
        if document:
            raise HTTPException(409, "The Entra document is not available.", headers=NO_CACHE)
        response.headers.update(NO_CACHE)
        result = task_result(task)
        if task.status == "failed":
            result["error"] = "The Entra Word document could not be built. Please generate it again."
        return result
    try:
        metadata, blobs = entra_storage()
        record = stored_record(metadata, task_id)
        if (record is None or not (shared and record["state"] == "saved")
                and (record.get("owner") != owner or not task_binding_matches(record, binding))
                or record["state"] == "deleting" or (record["state"] == "pending" and task is None)):
            raise HTTPException(404, MISSING_TASK, headers=NO_CACHE)
        if record["state"] == "saved":
            result = history_result(record)
            content = document_blob(blobs, task_id).download_blob().readall() if document else None
        else:
            result = task_result(task) if task else history_result(record)
            content = task.document if task else None
    except ResourceNotFoundError:
        raise HTTPException(404, MISSING_TASK, headers=NO_CACHE) from None
    except HTTPException as error:
        if error.status_code != 503 or document or task is None:
            raise
        response.headers.update(NO_CACHE)
        return task_result(task)
    except Exception:
        if document or task is None:
            raise HTTPException(503, STORAGE_ERROR, headers=NO_CACHE) from None
        response.headers.update(NO_CACHE)
        return task_result(task)
    if document:
        if content is None:
            raise HTTPException(409, "The Entra document is not available.", headers=NO_CACHE)
        name = re.sub(r'[\x00-\x1f\x7f<>:"/\\|?*]', "_", filename[:160]).strip(" .")
        name = re.sub(r"\.docx$", "", name, flags=re.I) or "Entra_Final_Configuration"
        return Response(content, media_type=DOCX, headers={
            **NO_CACHE, "Content-Disposition": "attachment; filename*=UTF-8''" + quote(name + ".docx", safe=""),
        })
    response.headers.update(NO_CACHE)
    return result


@router.post("/tasks/{task_id}", dependencies=[Depends(require_renderer_caller)])
def retry_entra_save(task_id: str, request: Request, response: Response, owner: str = Depends(require_owner)):
    binding = verified_binding(request)
    task = temporary_task(task_id, owner, binding)
    if task is not None:
        with _tasks_lock:
            if task.status != "completed" or task.retrying:
                raise HTTPException(409, "The document is still being processed.", headers=NO_CACHE)
            task.retrying = True
    try:
        storage = entra_storage()
        record = owned_record(storage[0], task_id, owner)
        if record is None or not task_binding_matches(record, binding):
            raise HTTPException(404, MISSING_TASK, headers=NO_CACHE)
        save_document(storage, task_id, owner, task)
        expire_task(task_id)
    except HTTPException:
        raise
    except Exception:
        raise HTTPException(503, "The document could not be saved. You can retry without generating it again.",
                            headers=NO_CACHE) from None
    finally:
        if task is not None:
            with _tasks_lock:
                task.retrying = False
    response.headers.update(NO_CACHE)
    return {"persistence": "saved"}


@router.delete("/tasks/{task_id}", dependencies=[Depends(require_renderer_caller)])
def delete_entra_task(task_id: str, request: Request, response: Response, owner: str = Depends(require_owner)):
    binding = verified_binding(request)
    shared = request.headers.get("x-shared-history") == "1"
    task = temporary_task(task_id, owner, binding)
    if task is not None and task.status != "completed":
        raise HTTPException(409, "The document is still being processed.", headers=NO_CACHE)
    deleting = False
    try:
        metadata, blobs = entra_storage()
        record = stored_record(metadata, task_id)
        # History is shared: everyone the application proxy asks for may delete a saved document or finish its deletion.
        if (record is None or not (shared and record["state"] in {"saved", "deleting"})
                and (record.get("owner") != owner or not task_binding_matches(record, binding))
                or record["state"] not in {"saved", "saving", "deleting"}):
            raise HTTPException(404, MISSING_TASK, headers=NO_CACHE)
        # Only delete completed uploads or interrupted deletions. A save can still own a saving record.
        if record["state"] == "saving":
            raise HTTPException(409, "Retry saving this document before deleting it.", headers=NO_CACHE)
        if record["state"] != "deleting":
            record = replace_record(metadata, record, state="deleting")
        deleting = True
        expire_task(task_id)
        try:
            document_blob(blobs, task_id).delete_blob(delete_snapshots="include")
        except ResourceNotFoundError:
            pass
        try:
            metadata.delete_item(item=task_id, partition_key=task_id, etag=record["_etag"],
                                 match_condition=MatchConditions.IfNotModified)
        except CosmosResourceNotFoundError:
            pass
    except HTTPException:
        raise
    except Exception:
        detail = ("Deletion is pending. Retry from Document History." if deleting
                  else "The document could not be marked for deletion. Try again.")
        raise HTTPException(503, detail, headers=NO_CACHE) from None
    response.headers.update(NO_CACHE)
    return {"status": "deleted"}


def prepare_snapshot(projectTitle, clientName, selected, snapshot, logo, *, allow_empty=False):
    if any(not name.strip() or not safe_text(name, 200) for name in (projectTitle, clientName)):
        raise HTTPException(400, "Enter a project title and client name of up to 200 characters.")
    tenant, captured, sections = parse_snapshot(selected, snapshot, allow_empty=allow_empty)
    image = None
    if logo:
        content = logo.file.read(5_000_001)
        if len(content) > 5_000_000:
            raise HTTPException(413, "The client logo exceeds 5 MB.")
        try:
            with Image.open(BytesIO(content), formats=["PNG", "JPEG"]) as picture:
                if picture.width * picture.height > 16_000_000:
                    raise ValueError
                picture.verify()
        except (UnidentifiedImageError, ValueError, OSError, Image.DecompressionBombError):
            raise HTTPException(400, "Upload a valid PNG or JPEG client logo.") from None
        image = BytesIO(content)
    return projectTitle.strip(), clientName.strip(), tenant, captured, sections, image


DNS_FAILURE_STATUSES = {"timeout", "refused", "servfail", "lookup_failed"}


def public_resolver(value):
    try:
        return isinstance(value, str) and ipaddress.ip_address(value).is_global and str(ipaddress.ip_address(value)) == value
    except ValueError:
        return False


def dns_records_match(kind, status, records):
    """Record counts must fit the reported status, so no record can be attached to a missing or failed lookup."""
    if kind == "mx":
        if status == "null_mx":
            return len(records) == 1 and records[0]["exchange"] == ""
        return bool(records) if status == "found" else not records
    if status == "found":
        return len(records) == 1
    return len(records) >= 2 if status == "multiple" else bool(records) if status == "invalid" else not records


def add_public_dns(render_args, raw):
    """Append the proxy's read-only public MX/DMARC observations, limited to eligible verified domains in the snapshot."""
    sections = render_args[4]
    eligible = {public_domain_name(data["id"]) for category, _, result in sections
                if category == SECTIONS["domains"] and isinstance(data := result.get("data"), dict)
                and dns_lookup_exclusion(data) is None}
    try:
        reads = json.loads(raw) if isinstance(raw, str) and len(raw) <= 2_000_000 else None
        if (not isinstance(reads, dict) or set(reads) != {"capturedAt", "resolvers", "domains"}
                or not safe_text(reads["capturedAt"], 40)
                or not isinstance(reads["resolvers"], list) or not 1 <= len(reads["resolvers"]) <= 2
                or len(set(map(str, reads["resolvers"]))) != len(reads["resolvers"])
                or not all(map(public_resolver, reads["resolvers"]))
                or not isinstance(reads["domains"], list) or len(reads["domains"]) > 50
                or not any(category == SECTIONS["domains"] for category, _, _ in sections)):
            raise ValueError
        observed = datetime.fromisoformat(reads["capturedAt"].replace("Z", "+00:00"))
        if observed.tzinfo is None:
            raise ValueError
        seen = set()
        for entry in reads["domains"]:
            if not isinstance(entry, dict) or set(entry) != {"domain", "mx", "dmarc"} or entry["domain"] not in eligible - seen:
                raise ValueError
            seen.add(entry["domain"])
            for kind, statuses in DNS_STATUSES.items():
                lookup = entry[kind]
                if (not isinstance(lookup, dict) or set(lookup) != {"status", "records"} or lookup["status"] not in statuses
                        or not isinstance(lookup["records"], list) or len(lookup["records"]) > 20):
                    raise ValueError
                for record in lookup["records"]:
                    valid = (isinstance(record, dict) and set(record) == {"priority", "exchange"}
                             and isinstance(record["priority"], int) and not isinstance(record["priority"], bool)
                             and 0 <= record["priority"] <= 65535 and isinstance(record["exchange"], str)
                             and (record["exchange"] == "" or DOMAIN.fullmatch(record["exchange"]))) if kind == "mx" \
                        else safe_text(record, 1000)
                    if not valid:
                        raise ValueError
                if not dns_records_match(kind, lookup["status"], lookup["records"]):
                    raise ValueError
    except (ValueError, TypeError, OverflowError, RecursionError):
        raise HTTPException(400, "The public DNS observations are invalid.") from None
    failed = any(entry[kind]["status"] in DNS_FAILURE_STATUSES for entry in reads["domains"] for kind in DNS_STATUSES)
    stamp = observed.astimezone(timezone.utc)
    resolvers = ", ".join(reads["resolvers"])
    row = (SECTIONS["domains"], "Public DNS observations", {
        "status": "partial" if failed else "captured",
        "message": f"Source: public DNS (MX and _dmarc TXT queries) through the public DNS resolver"
                   f"{'s' if len(reads['resolvers']) > 1 else ''} {resolvers}, observed at {stamp:%Y-%m-%d %H:%M:%S} UTC. "
                   "Only verified public domain names were queried; no credentials or other tenant data were sent."
                   + (" One or more lookups failed." if failed else ""),
        "data": {"Public DNS observations": {"capturedAt": f"{stamp:%Y-%m-%d %H:%M:%S} UTC", "resolvers": reads["resolvers"],
                                             "domains": reads["domains"]}},
    })
    return (*render_args[:4], [*sections, row], *render_args[5:])


# Combined generation (Stage B, owner decisions D1 and D2, 2026-12-16).
# A service that could not start before the collection time budget expired is reported by the authenticated proxy with
# fixed identifiers only. A terminated worker has no verifiable final security outcome and stops the entire request.
# Stage C can also record a SharePoint-only authorization omission before any SharePoint read.
# Security, identity, tenant, operator, token, session, cleanup, configuration and limit failures still fail closed.
FAILURE_SERVICES = {
    "exchange": ("Exchange Online", {key: EXCHANGE_CATEGORIES[key][0] for key in LIVE_EXCHANGE_CATEGORIES}),
    "defender": ("Microsoft Defender for Office 365", DEFENDER_CATEGORY_LABELS),
    "purview": ("Microsoft Purview", {key: label for key, (label, _) in PURVIEW_CATEGORIES.items()}),
    "intune": ("Microsoft Intune", dict(INTUNE_CATEGORIES)),
    "sharepoint": ("SharePoint & OneDrive", dict(SHAREPOINT_CATEGORIES)),
    "teams": ("Microsoft Teams", dict(TEAMS_CATEGORIES)),
}
# Service order in combined documents (owner decision D7): the roadmap numbering.
SERVICE_ORDER = ("entra", "exchange", "defender", "purview", "intune", "sharepoint", "teams")


@dataclass(frozen=True)
class ServiceFailure:
    service: str
    reason: str
    categories: tuple[str, ...]

    @property
    def name(self):
        return FAILURE_SERVICES[self.service][0]

    def labels(self):
        return [FAILURE_SERVICES[self.service][1][key] for key in self.categories]


# Stage C only: a service omitted for authorization. SharePoint when its application assignment is withheld, Teams
# when the Teams service itself refused the verified identity (a confirmed denial, never a guess), Intune when its service
# rejects the already re-verified delegated token (unavailable, not a denial).
STAGE_C_FAILURE_REASONS = {("sharepoint", "authorization_unavailable"), ("teams", "access_denied"),
                            ("intune", "authorization_unavailable")}


def parse_service_failures(raw, verified, *, stage_c=False):
    """The proxy's list of services that could not be collected: service IDs, fixed reasons and the service's own
    category IDs only. A verified (collected) service can never also be reported as failed."""
    if not isinstance(raw, str) or len(raw) > 4096:
        raise ValueError
    items = json.loads(raw)
    if not isinstance(items, list) or not 1 <= len(items) <= len(FAILURE_SERVICES):
        raise ValueError
    failures, seen = [], set()
    for item in items:
        if not isinstance(item, dict) or set(item) != {"service", "reason", "categories"}:
            raise ValueError
        service, reason, categories = item["service"], item["reason"], item["categories"]
        if (service not in FAILURE_SERVICES or service in seen or service in verified
                or (reason != "time_limit" and not (stage_c and (service, reason) in STAGE_C_FAILURE_REASONS))
                or not isinstance(categories, list) or not categories
                or len(set(categories)) != len(categories)
                or any(not isinstance(key, str) or key not in FAILURE_SERVICES[service][1] for key in categories)):
            raise ValueError
        seen.add(service)
        failures.append(ServiceFailure(service, reason, tuple(categories)))
    return tuple(failures)


def service_record_counts(render_args, *, exchange=None, defender=None, purview=None, intune=None, teams=None,
                          sharepoint=None):
    """(per-service limit count, aggregate count) by service, counted as each service's own export limit counts."""
    counts = {"Microsoft Entra ID": (len(render_args[4]),) * 2}
    if exchange is not None:
        counts["Exchange Online"] = (sum(len(result.records) for result in exchange.results),) * 2
    if defender is not None:
        counts["Microsoft Defender for Office 365"] = (sum(len(result.records) for result in defender.results),) * 2
    if purview is not None:
        counts["Microsoft Purview"] = (sum(len(result.records) + result.invalid_records
                                           for result in purview.results),) * 2
    if intune is not None:
        counts["Microsoft Intune"] = (sum(len(source.records) for source in intune.sources),) * 2
    if teams is not None:
        counts["Microsoft Teams"] = (sum(len(source.records) for source in teams.sources),) * 2
    if sharepoint is not None:
        # Each command once (two categories share the site listing); the limit counts the site inventories.
        commands = {source.command: len(source.records) for source in sharepoint.sources}
        counts["SharePoint & OneDrive"] = (sum(value for command, value in commands.items()
                                               if SHAREPOINT_COMMAND_ROLES[command] in ("site", "deleted")),
                                           sum(commands.values()))
    return counts


def enforce_record_limits(render_args, **sections):
    """2,000 records per selected service and an explicit aggregate limit across all of them. Nothing is truncated:
    a request over either limit is refused and names what to deselect."""
    counts = service_record_counts(render_args, **sections)
    for name, (count, _) in counts.items():
        if count > MAX_RECORDS:
            raise HTTPException(413, f"The selected {name} categories exceed the 2,000-record export limit.")
    if sum(total for _, total in counts.values()) > MAX_COMBINED_RECORDS:
        raise HTTPException(413, f"The selected Microsoft 365 categories exceed the combined limit of "
                                 f"{MAX_COMBINED_RECORDS:,} records. Select fewer categories or services.")


def prepare_exchange_export(project_title, client_name, selected, snapshot, logo, collected):
    """Adapt the local collector output from the authenticated Next.js proxy."""
    if not isinstance(collected, str) or len(selected) > 100000:
        raise HTTPException(400, "Submit a valid delegated Exchange collection.")
    if len(collected.encode("utf-8")) > MAX_EXCHANGE_BYTES:
        raise HTTPException(413, "The Exchange collection exceeds the 7 MiB export payload limit.")
    status_map = {
        "ok": "captured", "empty": "empty", "permission_denied": "permission_denied",
        "unavailable": "unavailable", "failed": "retrieval_failed", "partial": "partial",
    }
    try:
        paths = json.loads(selected)
        if (not isinstance(paths, list) or any(not isinstance(key, str) for key in paths)
                or any(key.startswith("exchange:") and key not in LIVE_EXCHANGE_CATEGORIES for key in paths)):
            raise ValueError
        exchange_paths = [key for key in paths if key in LIVE_EXCHANGE_CATEGORIES]
        if not exchange_paths or len(set(exchange_paths)) != len(exchange_paths):
            raise ValueError
        paths = [key for key in paths if key not in LIVE_EXCHANGE_CATEGORIES]
        mail_flow = MAIL_FLOW in exchange_paths
        mailboxes = MAILBOXES in exchange_paths
        groups = GROUPS in exchange_paths
        alerts = ALERT_POLICIES in exchange_paths
        payload = json.loads(collected)
        expected_keys = {"tenant", "operatorId", "sources"}
        if mail_flow:
            expected_keys.update(("transport", "organization"))
        if mailboxes:
            expected_keys.add("mailboxes")
        if groups:
            expected_keys.add("groups")
        if alerts:
            expected_keys.add("alertPolicies")
        if not isinstance(payload, dict) or set(payload) != expected_keys:
            raise ValueError
        if not all(isinstance(payload[key], str) and GUID.fullmatch(payload[key]) for key in ("tenant", "operatorId")):
            raise ValueError
        operator = VerifiedExchangeOperator(uuid.UUID(payload["tenant"]), uuid.UUID(payload["operatorId"]))
        sources = payload["sources"]
        if not isinstance(sources, dict) or set(sources) != {
            command for key in exchange_paths for command in EXCHANGE_CATEGORIES[key][1]
        }:
            raise ValueError
        snapshots = []
        mailbox_count = 0
        if mail_flow:
            reads = []
            for command, status_key in zip(EXCHANGE_CATEGORIES[MAIL_FLOW][1], ("transport", "organization")):
                source = sources[command]
                if not isinstance(source, dict) or set(source) != {"capturedAt", "properties"}:
                    raise ValueError
                captured = datetime.fromisoformat(source["capturedAt"].replace("Z", "+00:00"))
                reads.append(MailFlowRead(command, captured, status_map[payload[status_key]], source["properties"]))
            snapshots.append(normalize_mail_flow_results(reads, verified_operator=operator))
        if mailboxes:
            source = sources[EXCHANGE_CATEGORIES[MAILBOXES][1][0]]
            if not isinstance(source, dict) or set(source) != {"capturedAt", "records"} or not isinstance(source["records"], list):
                raise ValueError
            mail_flow_count = sum(len(result.records) for part in snapshots for result in part.results)
            if len(source["records"]) + mail_flow_count > MAX_EXCHANGE_RECORDS:
                raise HTTPException(413, "All Mailboxes exceeds the export limit of 2,000 records across Exchange Online.")
            mailbox_count = len(source["records"])
            snapshots.append(normalize_mailbox_result(source["records"], status_map[payload["mailboxes"]],
                                                      source["capturedAt"], verified_operator=operator))
        if groups:
            group_sources = {command: sources[command] for command in EXCHANGE_CATEGORIES[GROUPS][1]}
            if (not isinstance(payload["groups"], dict) or set(payload["groups"]) != set(group_sources)
                    or any(not isinstance(source, dict) or not isinstance(source.get("records"), list)
                           for source in group_sources.values())):
                raise ValueError
            groups_count = sum(len(source["records"]) for source in group_sources.values())
            mail_flow_count = sum(len(result.records) for part in snapshots for result in part.results
                                  if result.category_id == MAIL_FLOW)
            if groups_count + mailbox_count + mail_flow_count > MAX_EXCHANGE_RECORDS:
                raise HTTPException(413, "Groups exceeds the export limit of 2,000 records across Exchange Online.")
            snapshots.append(normalize_group_results(
                group_sources, {command: status_map[state] for command, state in payload["groups"].items()},
                verified_operator=operator,
            ))
        if alerts:
            source = sources[EXCHANGE_CATEGORIES[ALERT_POLICIES][1][0]]
            if not isinstance(source, dict) or not isinstance(source.get("records"), list):
                raise ValueError
            if len(source["records"]) + sum(len(result.records) for part in snapshots for result in part.results) > MAX_EXCHANGE_RECORDS:
                raise HTTPException(413, "Alert Policies exceeds the export limit of 2,000 records across Exchange Online.")
            snapshots.append(normalize_alert_policy_result(source, status_map[payload["alertPolicies"]],
                                                           verified_operator=operator))
        exchange = replace(snapshots[0], results=tuple(result for part in snapshots for result in part.results))
    except (KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated Exchange collection is invalid.") from None
    render_args = prepare_snapshot(project_title, client_name, json.dumps(paths), snapshot, logo, allow_empty=not paths)
    if operator.tenant_id != uuid.UUID(render_args[2]):
        raise HTTPException(400, "The delegated Exchange collection belongs to a different tenant.")
    return render_args, exchange


def prepare_defender_export(project_title, client_name, selected, snapshot, logo, collected, exchange_collected=None):
    """Accept only the authenticated proxy's server-collected initial Defender sources."""
    if not isinstance(collected, str) or len(selected) > 100000:
        raise HTTPException(400, "Submit a valid delegated Defender collection.")
    exchange_size = len(exchange_collected.encode("utf-8")) if isinstance(exchange_collected, str) else 0
    if sum((len(snapshot.encode("utf-8")), len(collected.encode("utf-8")), exchange_size)) > MAX_EXCHANGE_BYTES:
        raise HTTPException(413, "The selected Microsoft 365 collection exceeds the 7 MiB export limit.")
    try:
        paths = json.loads(selected)
        if (not isinstance(paths, list) or not paths or any(not isinstance(key, str) for key in paths)
                or len(set(paths)) != len(paths)):
            raise ValueError
        defender_paths = [key for key in paths if key.startswith("defender:")]
        if not defender_paths or any(key not in LIVE_DEFENDER_COMMANDS for key in defender_paths):
            raise ValueError
        other_paths = [key for key in paths if key not in defender_paths]
        data = json.loads(collected)
        if not isinstance(data, dict) or set(data) != {"verifiedTenantId", "verifiedOperatorId", "payload"}:
            raise ValueError
        verified_tenant = uuid.UUID(data["verifiedTenantId"])
        verified_operator = uuid.UUID(data["verifiedOperatorId"])
        if not verified_tenant.int or not verified_operator.int:
            raise ValueError
        if exchange_collected is not None:
            render_args, exchange = prepare_exchange_export(
                project_title, client_name, json.dumps(other_paths), snapshot, logo, exchange_collected)
            if exchange.verified_operator_id != verified_operator:
                raise ValueError
        else:
            render_args = prepare_snapshot(project_title, client_name, json.dumps(other_paths), snapshot, logo,
                                           allow_empty=not other_paths)
            exchange = None
        if verified_tenant != uuid.UUID(render_args[2]):
            raise ValueError
        defender = validate_initial_defender_collection(
            defender_paths, json.dumps(data["payload"], ensure_ascii=False).encode("utf-8"),
            verified_tenant_id=verified_tenant, verified_operator_id=verified_operator)
        enforce_record_limits(render_args, exchange=exchange, defender=defender)
        return render_args, exchange, defender
    except HTTPException:
        raise
    except DefenderValidationError as error:
        if "2,000-record" in str(error) or "7 MiB" in str(error):
            raise HTTPException(413, "The selected Defender categories exceed the export limit.") from None
        raise HTTPException(400, "The delegated Defender collection is invalid.") from None
    except (KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated Defender collection is invalid.") from None


def prepare_purview_export(project_title, client_name, selected, snapshot, logo, collected,
                           defender_collected=None, exchange_collected=None, purview_groups=None):
    """Bind authenticated proxy-collected Purview data to the existing M365 task."""
    if not isinstance(collected, str) or len(selected) > 100000:
        raise HTTPException(400, "Submit a valid delegated Purview collection.")
    total_bytes = sum(len(value.encode("utf-8")) for value in
                      (snapshot, collected, defender_collected, exchange_collected) if isinstance(value, str))
    if total_bytes > MAX_EXCHANGE_BYTES:
        raise HTTPException(413, "The selected Microsoft 365 collection exceeds the 7 MiB export limit.")
    try:
        paths = json.loads(selected)
        if (not isinstance(paths, list) or not paths or any(not isinstance(key, str) for key in paths)
                or len(set(paths)) != len(paths)):
            raise ValueError
        purview_paths = [key for key in paths if key.startswith("purview:")]
        if not purview_paths or any(key not in PURVIEW_CATEGORIES for key in purview_paths):
            raise ValueError
        # DLP Rules are collected only as details of the selected DLP Policies.
        if "purview:dlp-rules" in purview_paths and "purview:dlp-policies" not in purview_paths:
            raise ValueError
        other_paths = [key for key in paths if key not in purview_paths]
        data = json.loads(collected)
        shared_groups = data.pop("reportGroups", None) if isinstance(data, dict) else None
        if not isinstance(data, dict) or set(data) != {"verifiedTenantId", "verifiedOperatorId", "payload"}:
            raise ValueError
        verified_tenant = uuid.UUID(data["verifiedTenantId"])
        verified_operator = uuid.UUID(data["verifiedOperatorId"])
        if not verified_tenant.int or not verified_operator.int:
            raise ValueError
        if defender_collected is not None:
            render_args, exchange, defender = prepare_defender_export(
                project_title, client_name, json.dumps(other_paths), snapshot, logo,
                defender_collected, exchange_collected)
            if defender.verified_operator_id != verified_operator:
                raise ValueError
        elif exchange_collected is not None:
            render_args, exchange = prepare_exchange_export(
                project_title, client_name, json.dumps(other_paths), snapshot, logo, exchange_collected)
            defender = None
        else:
            render_args = prepare_snapshot(project_title, client_name, json.dumps(other_paths), snapshot, logo,
                                           allow_empty=not other_paths)
            exchange = defender = None
        if verified_tenant != uuid.UUID(render_args[2]) or (
                exchange is not None and exchange.verified_operator_id != verified_operator):
            raise ValueError
        purview = validate_purview_collection(
            purview_paths, json.dumps(data["payload"], ensure_ascii=False).encode("utf-8"),
            verified_tenant_id=verified_tenant, verified_operator_id=verified_operator)
        enforce_record_limits(render_args, exchange=exchange, defender=defender, purview=purview)
        if shared_groups is not None:
            purview = select_purview_report_groups(purview, {"shared": shared_groups})
        elif purview_groups is not None:
            if not isinstance(purview_groups, str) or len(purview_groups) > 4096:
                raise ValueError
            def unique_groups(pairs):
                result = {}
                for key, value in pairs:
                    if key in result:
                        raise ValueError
                    result[key] = value
                return result
            purview = select_purview_report_groups(purview, json.loads(purview_groups,
                                                                        object_pairs_hook=unique_groups))
        return render_args, exchange, defender, purview
    except HTTPException:
        raise
    except PurviewValidationError as error:
        if "record limit" in str(error) or "size" in str(error):
            raise HTTPException(413, "The selected Purview categories exceed the export limit.") from None
        raise HTTPException(400, "The delegated Purview collection is invalid.") from None
    except (KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated Purview collection is invalid.") from None


def prepare_intune_export(project_title, client_name, selected, snapshot, logo, collected):
    """Bind the local, server-verified delegated Graph response to the report tenant."""
    if not isinstance(collected, str) or len(collected.encode("utf-8")) > 7 * 1024 * 1024:
        raise HTTPException(413, "The controlled Intune collection exceeds the export limit.")
    try:
        paths = json.loads(selected)
        if (not isinstance(paths, list) or not paths or len(set(paths)) != len(paths)
                or any(key not in INTUNE_CATEGORIES for key in paths)):
            raise ValueError
        data = json.loads(collected)
        render_args = prepare_snapshot(project_title, client_name, "[]", snapshot, logo, allow_empty=True)
        intune = validate_live_intune_collection(paths, data, tenant_id=uuid.UUID(render_args[2]))
        if any(source.captured_at != render_args[3] for source in intune.sources):
            raise ValueError
        if sum(len(source.records) for source in intune.sources) > MAX_RECORDS:
            raise HTTPException(413, "The selected Intune categories exceed the export limit.")
        return render_args, intune
    except HTTPException:
        raise
    except (IntuneValidationError, KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated Intune collection is invalid.") from None


def prepare_other_services(project_title, client_name, selected, snapshot, logo,
                           purview_collected=None, defender_collected=None, exchange_collected=None):
    """Prepare Entra, Exchange, Defender and Purview selections; returns (render_args, exchange, defender, purview)."""
    if purview_collected is not None:
        return prepare_purview_export(project_title, client_name, selected, snapshot, logo, purview_collected,
                                      defender_collected, exchange_collected)
    if defender_collected is not None:
        render_args, exchange, defender = prepare_defender_export(
            project_title, client_name, selected, snapshot, logo, defender_collected, exchange_collected)
        return render_args, exchange, defender, None
    if exchange_collected is not None:
        render_args, exchange = prepare_exchange_export(project_title, client_name, selected, snapshot, logo,
                                                        exchange_collected)
        return render_args, exchange, None, None
    return prepare_snapshot(project_title, client_name, selected, snapshot, logo), None, None, None


def prepare_mixed_intune_export(project_title, client_name, selected, snapshot, logo, intune_collected,
                                purview_collected=None, defender_collected=None, exchange_collected=None):
    """Combine server-verified Intune reads with every other selected M365 service."""
    if sum(len(value.encode("utf-8")) for value in
           (snapshot, intune_collected, purview_collected, defender_collected, exchange_collected)
           if isinstance(value, str)) > 13 * 1024 * 1024:
        raise HTTPException(413, "The selected Microsoft 365 collection exceeds the export limit.")
    try:
        paths = json.loads(selected)
        if not isinstance(paths, list) or not paths or len(set(paths)) != len(paths):
            raise ValueError
        intune_paths = [key for key in paths if key in INTUNE_CATEGORIES]
        other_paths = [key for key in paths if key not in INTUNE_CATEGORIES]
        if not intune_paths or any(key.startswith("intune:") for key in other_paths):
            raise ValueError
        if not other_paths:
            render_args, intune = prepare_intune_export(project_title, client_name, selected, snapshot, logo,
                                                         intune_collected)
            return render_args, None, None, None, intune
        render_args, exchange, defender, purview = prepare_other_services(
            project_title, client_name, json.dumps(other_paths), snapshot, logo,
            purview_collected, defender_collected, exchange_collected)
        empty_snapshot = json.dumps({"tenant": render_args[2], "captured": render_args[3].isoformat(), "rows": []})
        _, intune = prepare_intune_export(project_title, client_name, json.dumps(intune_paths), empty_snapshot,
                                          None, intune_collected)
        if any(section is not None and section.verified_operator_id != intune.verified_operator_id
               for section in (exchange, defender, purview)):
            raise ValueError
        enforce_record_limits(render_args, exchange=exchange, defender=defender, purview=purview, intune=intune)
        return render_args, exchange, defender, purview, intune
    except HTTPException:
        raise
    except (KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated mixed Microsoft 365 collection is invalid.") from None


def prepare_mixed_teams_export(project_title, client_name, selected, snapshot, logo, teams_collected,
                               intune_collected=None, purview_collected=None, defender_collected=None,
                               exchange_collected=None):
    """Combine server-verified Teams reads with every other selected M365 service."""
    if not isinstance(teams_collected, str) or sum(len(value.encode("utf-8")) for value in
            (snapshot, teams_collected, intune_collected, purview_collected, defender_collected, exchange_collected)
            if isinstance(value, str)) > 13 * 1024 * 1024:
        raise HTTPException(413, "The selected Microsoft 365 collection exceeds the export limit.")
    try:
        paths = json.loads(selected)
        if not isinstance(paths, list) or not paths or len(set(paths)) != len(paths):
            raise ValueError
        teams_paths = [key for key in paths if key in TEAMS_CATEGORIES]
        other_paths = [key for key in paths if key not in TEAMS_CATEGORIES]
        if not teams_paths or any(not isinstance(key, str) or key.startswith("teams:") for key in other_paths):
            raise ValueError
        exchange = defender = purview = intune = None
        if intune_collected is not None:
            render_args, exchange, defender, purview, intune = prepare_mixed_intune_export(
                project_title, client_name, json.dumps(other_paths), snapshot, logo, intune_collected,
                purview_collected, defender_collected, exchange_collected)
        elif other_paths:
            render_args, exchange, defender, purview = prepare_other_services(
                project_title, client_name, json.dumps(other_paths), snapshot, logo,
                purview_collected, defender_collected, exchange_collected)
        else:
            render_args = prepare_snapshot(project_title, client_name, "[]", snapshot, logo, allow_empty=True)
        teams = validate_live_teams_collection(teams_paths, json.loads(teams_collected),
                                               tenant_id=uuid.UUID(render_args[2]))
        if any(source.captured_at != render_args[3] for source in teams.sources):
            raise ValueError
        if any(section is not None and section.verified_operator_id != teams.verified_operator_id
               for section in (exchange, defender, purview, intune)):
            raise ValueError
        enforce_record_limits(render_args, exchange=exchange, defender=defender, purview=purview, intune=intune,
                              teams=teams)
        return render_args, exchange, defender, purview, intune, teams
    except HTTPException:
        raise
    except (TeamsValidationError, KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated Microsoft Teams collection is invalid.") from None


def sharepoint_collection(paths, sharepoint_collected, render_args):
    """Validate server-verified On-Behalf-Of reads for the report tenant and capture time."""
    sharepoint = validate_live_sharepoint_collection(paths, json.loads(sharepoint_collected),
                                                     tenant_id=uuid.UUID(render_args[2]))
    if any(source.captured_at != render_args[3] for source in sharepoint.sources):
        raise ValueError
    # Site and deleted-site inventories, each command counted once (two categories share the site listing).
    inventory = {source.command: len(source.records) for source in sharepoint.sources
                 if SHAREPOINT_COMMAND_ROLES[source.command] in ("site", "deleted")}
    if sum(inventory.values()) > MAX_RECORDS:
        raise HTTPException(413, "The selected SharePoint & OneDrive categories exceed the 2,000-record export "
                                 "limit. Select Active Sites or Deleted Sites separately.")
    return sharepoint


def prepare_sharepoint_export(project_title, client_name, selected, snapshot, logo, sharepoint_collected):
    """SharePoint-only export (2026-12-16) from server-verified On-Behalf-Of reads; no Entra rows or other service."""
    if not isinstance(sharepoint_collected, str) or sum(len(value.encode("utf-8")) for value in
            (snapshot, sharepoint_collected) if isinstance(value, str)) > 13 * 1024 * 1024:
        raise HTTPException(413, "The SharePoint & OneDrive collection exceeds the export limit.")
    try:
        paths = json.loads(selected)
        if (not isinstance(paths, list) or not paths or len(set(paths)) != len(paths)
                or any(key not in SHAREPOINT_CATEGORIES for key in paths)):
            raise ValueError
        render_args = prepare_snapshot(project_title, client_name, "[]", snapshot, logo, allow_empty=True)
        if render_args[4]:
            raise ValueError
        sharepoint = sharepoint_collection(paths, sharepoint_collected, render_args)
        return render_args, sharepoint
    except HTTPException:
        raise
    except (SharePointValidationError, KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated SharePoint & OneDrive collection is invalid.") from None


def prepare_mixed_sharepoint_export(project_title, client_name, selected, snapshot, logo, sharepoint_collected,
                                    teams_collected=None, intune_collected=None, purview_collected=None,
                                    defender_collected=None, exchange_collected=None):
    """Combine server-verified SharePoint & OneDrive reads with every other selected M365 service (Stage B,
    2026-12-16). A SharePoint-only selection uses the unchanged SharePoint-only export. Every other service keeps its
    own validation; then tenant, capture time and the verified operator must match across all of them."""
    others = (teams_collected, intune_collected, purview_collected, defender_collected, exchange_collected)
    if not isinstance(sharepoint_collected, str) or sum(len(value.encode("utf-8")) for value in
            (snapshot, sharepoint_collected, *others) if isinstance(value, str)) > 13 * 1024 * 1024:
        raise HTTPException(413, "The selected Microsoft 365 collection exceeds the export limit.")
    try:
        paths = json.loads(selected)
        if not isinstance(paths, list) or not paths or len(set(paths)) != len(paths):
            raise ValueError
        sharepoint_paths = [key for key in paths if key in SHAREPOINT_CATEGORIES]
        other_paths = [key for key in paths if key not in SHAREPOINT_CATEGORIES]
        if not sharepoint_paths or any(not isinstance(key, str) or key.startswith("sharepoint:") for key in other_paths):
            raise ValueError
        if not other_paths:
            if any(value is not None for value in others):
                raise ValueError
            render_args, sharepoint = prepare_sharepoint_export(project_title, client_name, selected, snapshot, logo,
                                                                sharepoint_collected)
            return render_args, None, None, None, None, None, sharepoint
        exchange = defender = purview = intune = teams = None
        if teams_collected is not None:
            render_args, exchange, defender, purview, intune, teams = prepare_mixed_teams_export(
                project_title, client_name, json.dumps(other_paths), snapshot, logo, teams_collected,
                intune_collected, purview_collected, defender_collected, exchange_collected)
        elif intune_collected is not None:
            render_args, exchange, defender, purview, intune = prepare_mixed_intune_export(
                project_title, client_name, json.dumps(other_paths), snapshot, logo, intune_collected,
                purview_collected, defender_collected, exchange_collected)
        else:
            render_args, exchange, defender, purview = prepare_other_services(
                project_title, client_name, json.dumps(other_paths), snapshot, logo,
                purview_collected, defender_collected, exchange_collected)
        sharepoint = sharepoint_collection(sharepoint_paths, sharepoint_collected, render_args)
        if any(section is not None and section.verified_operator_id != sharepoint.verified_operator_id
               for section in (exchange, defender, purview, intune, teams)):
            raise ValueError
        enforce_record_limits(render_args, exchange=exchange, defender=defender, purview=purview, intune=intune,
                              teams=teams, sharepoint=sharepoint)
        return render_args, exchange, defender, purview, intune, teams, sharepoint
    except HTTPException:
        raise
    except (SharePointValidationError, KeyError, TypeError, ValueError, AttributeError, OverflowError, RecursionError):
        raise HTTPException(400, "The delegated Microsoft 365 collection with SharePoint & OneDrive is invalid.") from None
