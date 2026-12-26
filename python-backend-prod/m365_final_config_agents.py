"""Microsoft 365 Final Configuration content: report model, deterministic configuration content, AI overviews
and Markdown.

Receives validated Microsoft 365 configuration (from entra_api and the service adapters), assembles the report
blocks for every service, and writes M365_FINAL_CONFIG_DOCUMENT.md. Collection stays in the browser, the Next.js
proxy and the existing PowerShell workers. Pandoc conversion and DOCX formatting live in m365_doc_styles, final
assembly (cover, TOC, embedded workbooks) in m365_final_config_docx.
"""
import json
import re
from collections.abc import Callable, Iterator, Mapping, Sequence
from dataclasses import dataclass
from datetime import datetime, timezone
from itertools import count
from pathlib import Path
from unicodedata import category as unicode_category

import requests

from chat_request import (WRITER_EFFORT_SETTING, ReasoningSettingError, chat_body, chat_result, error_summary, log_result,
                          reasoning_effort, usage_buckets)
from config import AGENT_OPENAI_ENDPOINT, AGENT_OPENAI_KEY, WRITER_DEPLOYMENT


INVALID_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
WORD_BOUNDARY = re.compile(r"(?<=[a-z0-9])(?=[A-Z])|(?<=[A-Z])(?=[A-Z][a-z])")
ACRONYMS = {"id": "ID", "ids": "IDs", "dns": "DNS", "ip": "IP", "mx": "MX", "url": "URL", "uuid": "UUID", "cidr": "CIDR",
            "mfa": "MFA", "otp": "OTP", "sspr": "SSPR", "sku": "SKU", "ttl": "TTL"}
SETTING_HEADERS = ("Setting", "Value")
# One wording for one state in every service: not read, explicitly unset, confirmed empty.
NOT_RETURNED = "Not available"
NULL_DISPLAY = "Not set"
CATEGORY_INTROS = {
    "Tenant Overview and Properties": "Below is the tenant overview for {client}.",
    "Security Defaults": "Below are the tenant properties and Security Defaults settings for {client}.",
    "Users": "Below is the user account and license information for {client}.",
    "Deleted Users": "Below are the deleted user accounts for {client}.",
    "Authentication Methods": "Below are the authentication method policies for {client}.",
    "Password Reset (SSPR)": "Below are the password reset settings for {client}.",
    "Conditional Access Policies": "Below are the Conditional Access policies for {client}.",
    "Named Locations": "Below are the named locations for {client}.",
    "Domains and DNS Requirements": "Below are the domains and their DNS information for {client}.",
    "exchange:mailboxes": "Below is the mailbox information for {client}.",
    "exchange:groups": "Below are the groups for {client}.",
    "exchange:alert-policies": "Below are the active Mail Flow alert policies for {client}.",
    "exchange:mail-flow": "Below are the mail flow settings for {client}.",
    "defender:anti-spam": "Below are the inbound Anti-Spam configurations for {client}.",
    "defender:anti-phishing": "Below are the Anti-Phishing configurations for {client}.",
    "defender:anti-malware": "Below are the Anti-Malware configurations for {client}.",
    "defender:safe-attachments": "Below are the Safe Attachments configurations for {client}.",
    "defender:safe-links": "Below are the Safe Links configurations for {client}.",
    "defender:tenant-allow-block-list": "Below are the Tenant Allow/Block List entries for {client}.",
    "defender:dkim": "Below are the DKIM configurations for {client}.",
}
# Scope qualifiers from CATEGORY_INTROS that still apply when an AI overview replaces the fixed introduction.
CATEGORY_SCOPE_NOTES = {
    "exchange:alert-policies": "Only active Mail Flow alert policies are included.",
    "defender:anti-spam": "Only inbound Anti-Spam configurations are included.",
}
CATEGORY_HEADINGS = {
    "Tenant Overview and Properties": "Overview",
    "Security Defaults": "Properties & Security Defaults",
    "Users": "All Users Information",
    "Password Reset (SSPR)": "Password Reset Properties",
    "Domains and DNS Requirements": "Domain",
}
CATEGORY_PARENTS = {"Deleted Users": "Users", "Named Locations": "Conditional Access Policies"}


@dataclass
class ReportParagraph:
    value: str
    level: int = 0
    style: str = "Normal"
    keep_with_next: bool | None = None
    # False for numbered body subsections that must stay out of the TOC at any TOC depth.
    toc: bool = True
    # (start, end) character ranges of `value` written as Word bold runs: named entities in narrative text, as in the
    # Azure Resources document. `value` stays the plain text, so Pandoc input and validation are unchanged.
    strong: tuple[tuple[int, int], ...] = ()


def emphasized(value, *names, style="Body Text", keep_with_next=None):
    """A paragraph whose occurrences of `names` (policy, configuration, group, site, application or service names) are
    bold. Longer names win where names overlap; a name that does not occur is ignored."""
    value = text(value)
    spans = []
    for name in sorted({text(name) for name in names if isinstance(name, str) and name.strip()}, key=len, reverse=True):
        start = value.find(name)
        while start >= 0:
            end = start + len(name)
            if all(end <= first or start >= last for first, last in spans):
                spans.append((start, end))
            start = value.find(name, end)
    return ReportParagraph(value, style=style, keep_with_next=keep_with_next, strong=tuple(sorted(spans)))


def add_record_introduction(blocks, start, name, end=None):
    """Insert the lead-in at `start` (just after a named record's heading) once the record's content is in
    blocks[start:end]: singular or plural by the number of Word tables the record added; nothing when it added none."""
    tables = sum(1 for block in blocks[start:end] if isinstance(block, ReportTable) and block.kind != "status"
                 and not block.workbook and not block.prefer_workbook)
    if tables:
        blocks.insert(start, record_introduction(name, tables=tables))


def record_introduction(name, *, tables=1):
    """Azure-style lead-in for a named record, with the name as a Word bold run."""
    name = " ".join(text(name).split())
    lead = "The table below shows" if tables == 1 else "The following tables show"
    return emphasized(f"{lead} the configuration of {name}.", name, style="Normal")


@dataclass
class ReportTable:
    rows: list[tuple[str, ...]]
    headers: tuple[str, ...] = SETTING_HEADERS
    widths: tuple[int, ...] = ()
    kind: str = "configuration"
    keep_last_rows: int = 0
    keep_rows_whole: bool = False
    # (filename, worksheet): the table moves to this embedded workbook while the report's workbook budget allows;
    # tables that share a filename become worksheets of one workbook. Otherwise it stays a complete Word table.
    workbook: tuple[str, str] | None = None
    # Short Word text that replaces a table moved to a workbook (for example, record counts).
    summary: str = ""
    # Optional Excel column widths (character units) for the workbook.
    workbook_widths: tuple[int, ...] = ()
    # Optional typed workbook cells (numbers and Booleans), row for row with `rows`, which stay the Word text, and an
    # Excel number format per column (None for the default). Used when the table moves to an embedded workbook.
    excel_rows: list[tuple] | None = None
    excel_formats: tuple[str | None, ...] = ()
    # Whether the Word text that replaces a table moved to a workbook states its record count (off for further tables
    # of the same records), and whether the table always moves to a workbook (a table too wide to read in Word).
    count_note: bool = True
    prefer_workbook: bool = False


ReportBlock = ReportParagraph | ReportTable


@dataclass(frozen=True)
class CollectionSource:
    name: str
    description: str
    captured: datetime | None = None
    timestamp_label: str = "Collection start"


@dataclass(frozen=True)
class ReportCategory:
    key: str
    label: str
    results: Sequence[tuple[str, dict]]
    heading: str | None = None
    parent: str | None = None
    introduction: str | None = None
    overview: str | None = None
    source: CollectionSource | None = None
    structural: bool = False
    embedded_workbook: bool = False


@dataclass(frozen=True)
class ServiceSection:
    service_id: str
    name: str
    categories: Sequence[ReportCategory]
    source: CollectionSource
    introduction: str | None = None
    add_content: Callable[[list[ReportBlock], ReportCategory, int, Iterator[int]], None] | None = None
    heading: str | None = None
    embedded_workbooks: tuple[tuple[str, str, str, bytes], ...] = ()
    add_appendix: Callable[[list[ReportBlock], "ServiceSection", int, Iterator[int]], None] | None = None
    # Optional client-facing hooks (default off, so existing services render unchanged): a service introduction used
    # only when no AI overview is available, and whether the shared per-category availability notes are added (a
    # service that states unavailable information in its own content turns them off).
    fallback_introduction: str | None = None
    category_availability: bool = True


def text(value):
    return INVALID_XML.sub("\ufffd", str(value))


def field_label(key):
    if key == "@odata.type":
        return "Graph Type"
    if key == "users":
        return "User and Group Assignments"
    words = WORD_BOUNDARY.sub(" ", key).replace("_", " ").split()
    return " ".join(ACRONYMS.get(word.lower(), word[:1].upper() + word[1:]) for word in words) or key


def observed_value(value):
    if value is None:
        return NULL_DISPLAY
    if isinstance(value, bool):
        return "True" if value else "False"
    if isinstance(value, list):
        return "None"
    if isinstance(value, dict):
        return "None"
    return "None" if value == "" else text(value)


def record_heading(record):
    if isinstance(record, dict):
        for key in ("displayName", "name", "userPrincipalName", "label", "recordType"):
            value = record.get(key)
            if isinstance(value, str) and value.strip():
                return value
    return None


def add_heading(blocks, title, depth):
    blocks.append(ReportParagraph(text(title), level=min(depth, 6)))


def add_workbook_heading(blocks, title, depth):
    """Heading above an embedded workbook: a heading in the body only, never a Table of Contents entry at any TOC depth
    (combined documents use a deeper TOC when Microsoft Purview is selected)."""
    blocks.append(ReportParagraph(text(title), level=min(depth, 6), toc=False))


def add_numbered_heading(blocks, title, *number):
    prefix = ".".join(map(str, number))
    add_heading(blocks, f"{prefix} {title}", len(number))


CATEGORY_NUMBER = re.compile(r"[0-9]+(?:\.[0-9]+)*")


def category_number(blocks, title):
    """Return the number of the category heading just written, or None when the last heading is another one."""
    for block in reversed(blocks):
        if isinstance(block, ReportParagraph) and block.level:
            prefix, _, heading = block.value.partition(" ")
            return prefix if heading == title and CATEGORY_NUMBER.fullmatch(prefix) else None
    return None


def add_numbered_subsection(blocks, prefix, index, title, depth):
    """Numbered Heading 3 (TOC) under a numbered category; unnumbered detail heading when no number is known."""
    if prefix:
        add_heading(blocks, f"{prefix}.{index} {title}", prefix.count(".") + 2)
        return depth
    add_heading(blocks, title, depth)
    return depth + 1


def next_subsection_number(blocks, number):
    """Next free child number under a category, after any numbered subsections its content already added."""
    prefix = ".".join(map(str, number)) + "."
    used = [int(block.value[len(prefix):].split(" ", 1)[0]) for block in blocks
            if isinstance(block, ReportParagraph) and block.level == len(number) + 1
            and block.value.startswith(prefix) and block.value[len(prefix):].split(" ", 1)[0].isdigit()]
    return max(used, default=0) + 1


STATUS_LABEL = "Status"


def status_table(value, *details):
    """Compact native Word table | Status | value | (plus optional label/value detail rows) that replaces a standalone
    status paragraph. It has no caption, no table number and no contents entry."""
    return ReportTable([(text(label), text(detail)) for label, detail in details], (STATUS_LABEL, text(value)),
                       kind="status")


def add_status(blocks, value, *details):
    """Pandoc separates adjacent Word tables with an empty paragraph, so a status that directly follows another
    status table becomes a further | Status | value | row of that table instead of a second table."""
    previous = blocks[-1] if blocks else None
    if isinstance(previous, ReportTable) and previous.kind == "status":
        previous.rows.extend([(STATUS_LABEL, text(value)), *((text(label), text(detail)) for label, detail in details)])
    else:
        blocks.append(status_table(value, *details))


def add_table(blocks, table, title, table_numbers):
    if table.rows:
        blocks.append(table)
        blocks.append(ReportParagraph(f"Table {next(table_numbers)}. {text(title)}", style="Caption"))


def add_settings_table(blocks, rows, caption_title, table_numbers):
    if not rows:
        return
    add_table(blocks, ReportTable([(text(label), observed_value(value)) for label, value in rows]),
              caption_title, table_numbers)


def caption_title(category, *labels):
    parts = [category]
    for label in labels:
        name = " ".join((label or "").split())
        if name and name != category:
            parts.append(name[:80] + ("…" if len(name) > 80 else ""))
    return " – ".join(parts)


def add_configuration(blocks, data, depth, category, table_numbers, record=None, value_label="Value"):
    title = caption_title(category, record, value_label if value_label != "Value" else None)
    if isinstance(data, dict) and data:
        rows = []
        groups = []
        for key, value in data.items():
            label = field_label(key)
            if isinstance(value, dict) and value:
                groups.append((label, value))
            elif isinstance(value, list) and any(isinstance(item, (dict, list)) for item in value):
                groups.append((label, value))
            elif isinstance(value, list) and value:
                rows.extend((label, item) for item in value)
            else:
                rows.append((label, value))
        add_settings_table(blocks, rows, title, table_numbers)
        for label, value in groups:
            add_heading(blocks, label, depth)
            add_configuration(blocks, value, depth + 1, category, table_numbers, record, label)
    elif isinstance(data, list) and data:
        first = data[0]
        if isinstance(first, dict) and len(first) == 1:
            key = next(iter(first))
            if all(isinstance(entry, dict) and list(entry) == [key]
                   and not isinstance(entry[key], (dict, list)) for entry in data):
                add_settings_table(blocks, [(field_label(key), entry[key]) for entry in data], title, table_numbers)
                return
        rows = []
        for index, entry in enumerate(data, 1):
            if isinstance(entry, (dict, list)) and entry:
                add_settings_table(blocks, rows, title, table_numbers)
                rows.clear()
                heading = record_heading(entry) or f"Record {index}"
                add_heading(blocks, heading, depth)
                add_configuration(blocks, entry, depth + 1, category, table_numbers, heading, value_label)
            else:
                rows.append((value_label, entry))
        add_settings_table(blocks, rows, title, table_numbers)
    else:
        add_settings_table(blocks, [(value_label, data)], title, table_numbers)


def user_value(value):
    displayed = observed_value(value)
    markers = {NOT_RETURNED, NULL_DISPLAY, "None",
               "True", "False", "See additional details"}
    if isinstance(value, str) and value and (displayed in markers or displayed.startswith("Text: ")):
        return f"Text: {displayed}"
    return displayed


def user_detail_rows(reference, path, value):
    """Keep exact keys and ordered array positions in the consolidated detail table."""
    if isinstance(value, dict) and value:
        for key, child in value.items():
            segment = key.replace("~", "~0").replace("/", "~1")
            yield from user_detail_rows(reference, f"{path}/{segment}", child)
    elif isinstance(value, list) and value:
        for index, child in enumerate(value):
            yield from user_detail_rows(reference, f"{path}/{index}", child)
    else:
        yield reference, text(path), user_value(value)


# Main worksheet columns and order of the reference user export. Values are written as Graph returned them:
# null stays an empty cell, a property Graph did not return reads "Not available".
USER_SHEET_COLUMNS = ("id", "displayName", "userPrincipalName", "userType", "onPremisesSyncEnabled", "identities",
                      "companyName", "creationType")
USER_STATUS_FIELDS = ("accountEnabled", "assignedLicenses")


# Users worksheet column widths (Excel character units), in USER_SHEET_COLUMNS order.
USER_SHEET_WIDTHS = (38, 28, 44, 11, 22, 100, 26, 16)


def identities_text(value):
    """The identities array as returned, serialized as compact JSON like the reference Microsoft export: every
    identity object, its properties and their order are kept; nothing is derived from other properties."""
    return text(json.dumps(value, ensure_ascii=False, separators=(",", ":")))


def workbook_cell(record, key):
    if key not in record:
        return NOT_RETURNED
    value = record[key]
    if value is None:
        return ""
    if isinstance(value, bool):
        return "True" if value else "False"
    if key == "identities" and isinstance(value, list):
        return identities_text(value)
    if isinstance(value, (dict, list)):
        return text(json.dumps(value, ensure_ascii=False, sort_keys=True))
    return f"Text: {value}" if value == NOT_RETURNED else text(value)


def user_tables(results):
    """Validated user rows for the embedded workbook: users, account status, license assignments, details."""
    users, status, licenses, details = [], [], [], []
    for index, (label, result) in enumerate(results, 1):
        if "data" not in result:
            continue
        data = result["data"]
        reference = text(data.get("id") if isinstance(data, dict) and isinstance(data.get("id"), str)
                         else label or f"Record {index}")
        if not isinstance(data, dict):
            details.extend(user_detail_rows(reference, "/data", data))
            continue
        users.append(tuple(workbook_cell(data, key) for key in USER_SHEET_COLUMNS))
        assignments = data.get("assignedLicenses")
        if isinstance(assignments, list) and assignments:
            license_summary = f"{len(assignments)} assignment(s)"
            for position, assignment in enumerate(assignments):
                path = f"/assignedLicenses/{position}"
                if isinstance(assignment, dict) and assignment:
                    sku = workbook_cell(assignment, "skuId")
                    plans = assignment.get("disabledPlans")
                    disabled = ("\n".join(plans) if isinstance(plans, list) and plans
                                and all(isinstance(plan, str) for plan in plans)
                                else "None" if plans == [] else workbook_cell(assignment, "disabledPlans"))
                    extra_assignment = {key: value for key, value in assignment.items()
                                        if key not in {"skuId", "disabledPlans"}}
                    if extra_assignment:
                        details.extend(user_detail_rows(reference, path, extra_assignment))
                else:
                    details.extend(user_detail_rows(reference, path, assignment))
                    sku, disabled = "See additional details", NOT_RETURNED
                licenses.append((reference, str(position + 1), sku, disabled))
        else:
            license_summary = "None" if assignments == [] else workbook_cell(data, "assignedLicenses")
        status.append((reference, workbook_cell(data, "displayName"), workbook_cell(data, "accountEnabled"),
                       license_summary))
        extra = {key: value for key, value in data.items() if key not in (*USER_SHEET_COLUMNS, *USER_STATUS_FIELDS)}
        if extra:
            details.extend(user_detail_rows(reference, "", extra))
    return users, status, licenses, details


USER_SHEETS = (
    ("Users", USER_SHEET_COLUMNS, USER_SHEET_WIDTHS),
    ("Account Status", ("id", "displayName", "accountEnabled", "License assignments"), (38, 28, 16, 22)),
    ("License Assignments", ("id", "Assignment", "SKU ID", "Disabled plan IDs"), (38, 12, 38, 40)),
    ("Additional Details", ("id", "Property", "Value"), (38, 40, 60)),
)


def build_users_workbook(results):
    """One macro-free workbook from the validated user rows; cells are written as text, never as formulas."""
    from group_excel_embed import build_multi_sheet_workbook

    tables = user_tables(results)
    if not tables[0]:
        return None
    return build_multi_sheet_workbook(tuple((name, columns, rows, widths)
                                            for (name, columns, widths), rows in zip(USER_SHEETS, tables)
                                            if rows or name == "Users"))


def add_users(blocks, results, depth, table_numbers):
    users = [result["data"] for _, result in results if "data" in result]
    if not user_tables(results)[0]:
        return

    def count(predicate):
        return str(sum(1 for user in users if predicate(user if isinstance(user, dict) else {})))

    licensed = lambda user: user.get("assignedLicenses")
    add_table(blocks, ReportTable([
        ("Users", str(len(users))),
        ("Member users", count(lambda user: user.get("userType") == "Member")),
        ("Guest users", count(lambda user: user.get("userType") == "Guest")),
        ("Users with other or unavailable user type", count(lambda user: user.get("userType") not in {"Member", "Guest"})),
        ("Synchronized from on-premises", count(lambda user: user.get("onPremisesSyncEnabled") is True)),
        ("Accounts enabled", count(lambda user: user.get("accountEnabled") is True)),
        ("Accounts disabled", count(lambda user: user.get("accountEnabled") is False)),
        ("Users with unavailable account status", count(lambda user: type(user.get("accountEnabled")) is not bool)),
        ("Users with license assignments", count(lambda user: isinstance(licensed(user), list) and bool(licensed(user)))),
        ("Users with no license assignments", count(lambda user: licensed(user) == [])),
        ("Users with unavailable license assignments", count(lambda user: not isinstance(licensed(user), list))),
    ], ("Measure", "Users"), (70, 30), "inventory"), "User inventory summary", table_numbers)
    add_workbook_heading(blocks, "Detailed User Inventory", depth)
    blocks.extend((ReportParagraph(USERS_WORKBOOK[1]), ReportParagraph(USERS_WORKBOOK[2])))


def add_category_record(blocks, category, data, depth, table_numbers, record):
    if category == "Tenant Overview and Properties" and isinstance(data, list) and data and all(
        isinstance(organization, dict) for organization in data
    ):
        for index, organization in enumerate(data, 1):
            name = record_heading(organization) or f"Record {index}"
            add_heading(blocks, name, depth)
            add_category_record(blocks, category, organization, depth + 1, table_numbers, name)
        return
    if not isinstance(data, dict):
        add_configuration(blocks, data, depth, category, table_numbers, record)
        return

    def group(title, value, level=depth):
        add_heading(blocks, title, level)
        add_configuration(blocks, value, level + 1, category, table_numbers, record, title)

    remaining = data.copy()
    if category == "Conditional Access Policies":
        keys = ("conditions", "grantControls", "sessionControls")
        settings = {key: value for key, value in remaining.items() if key not in keys}
        if settings:
            group("Policy properties", settings)
        conditions = remaining.get("conditions")
        if isinstance(conditions, dict) and conditions:
            conditions = conditions.copy()
            assignment_keys = ("users", "clientApplications")
            if any(key in conditions for key in assignment_keys):
                add_heading(blocks, "Assignments", depth)
                for key in assignment_keys:
                    if key in conditions:
                        group(field_label(key), conditions.pop(key), depth + 1)
            if "applications" in conditions:
                group("Target Resources", conditions.pop("applications"))
            if conditions:
                group("Conditions", conditions)
        elif "conditions" in remaining:
            group("Conditions", conditions)
        for key in keys[1:]:
            if key in remaining:
                group(field_label(key), remaining[key])
        if not remaining:
            add_configuration(blocks, data, depth, category, table_numbers, record)
        return

    layouts = {
        "Tenant Overview and Properties": ("Tenant properties", {"verifiedDomains": "Verified Domains"}),
        "Authentication Methods": ("Policy settings", {"authenticationMethodConfigurations": "Method Configurations"}),
        "Password Reset (SSPR)": ("Administrator password reset", {"Authentication methods policy": "Authentication Methods Policy"}),
        "Named Locations": ("Location properties", {"ipRanges": "IP Ranges", "countriesAndRegions": "Countries and Regions"}),
        "Domains and DNS Requirements": ("Domain properties", {"Expected service DNS records": "Expected Service DNS Records"}),
        "Security Defaults": ("Policy settings", {}),
    }
    if category not in layouts or not remaining:
        add_configuration(blocks, data, depth, category, table_numbers, record)
        return
    title, groups = layouts[category]
    nested = [(heading, remaining.pop(key)) for key, heading in groups.items() if key in remaining]
    if remaining:
        group(title, remaining)
    for heading, value in nested:
        if category == "Authentication Methods" and isinstance(value, list) and value:
            add_heading(blocks, heading, depth)
            for index, method in enumerate(value, 1):
                method_name = record_heading(method)
                if not method_name and isinstance(method, dict) and isinstance(method.get("id"), str):
                    method_name = method["id"]
                method_name = method_name or f"Method {index}"
                add_heading(blocks, method_name, depth + 1)
                add_configuration(blocks, method, depth + 2, category, table_numbers, method_name)
        else:
            group(heading, value)


def markdown_literal(value):
    """Encode text so Pandoc sees only literal characters in each single-line block."""
    escaped = value.replace("\\", r"\\").replace("\r", r"\r").replace("\n", r"\n").replace("\t", r"\t")
    encoded = []
    for char in escaped:
        if char.isalnum():
            encoded.append(char)
        elif not char.isascii() and unicode_category(char)[0] in {"C", "Z"}:
            # Pandoc can discard format characters such as soft hyphens even in character references.
            encoded.append(f"&#92;u{ord(char):06x}")
        else:
            encoded.append(f"&#{ord(char)};")
    return "".join(encoded)


def build_markdown(blocks):
    markdown = []
    for block in blocks:
        if isinstance(block, ReportTable):
            # A status table carries its value in the header row, so that value is literal-encoded like any cell.
            headers = (block.headers[0], *map(markdown_literal, block.headers[1:])) if block.kind == "status" \
                else block.headers
            rows = ["| " + " | ".join(headers) + " |", "| " + " | ".join(["---"] * len(headers)) + " |"]
            rows.extend("| " + " | ".join(map(markdown_literal, row)) + " |" for row in block.rows)
            markdown.append("\n".join(rows))
        else:
            prefix = "#" * block.level + " " if block.level else "- " if block.style == "List Paragraph" else ""
            markdown.append(prefix + markdown_literal(block.value))
    return "\n\n".join(markdown) + "\n"

MARKDOWN_FILENAME = "M365_FINAL_CONFIG_DOCUMENT.md"


def write_markdown_file(blocks, workspace):
    """Write the report Markdown as UTF-8 to M365_FINAL_CONFIG_DOCUMENT.md in the task's generation workspace.

    The file is created exclusively, so an existing file is never overwritten or shared between tasks."""
    path = Path(workspace) / MARKDOWN_FILENAME
    with open(path, "x", encoding="utf-8", newline="\n") as markdown:
        markdown.write(build_markdown(blocks))
    return path


def add_category_results(blocks, category, depth, table_numbers, add_record=add_configuration):
    for label, result in category.results:
        if "data" not in result:
            continue
        record = None
        data = result["data"]
        if label:
            record = record_heading(data)
            if category.key == "Domains and DNS Requirements":
                record = record or label
        if record:
            add_heading(blocks, record, depth)
        add_record(blocks=blocks, category=category.label, data=data, depth=depth + bool(record),
                   table_numbers=table_numbers, record=record)


def add_category_availability(blocks, category, has_data, overrides=None):
    statuses = dict.fromkeys(result["status"] for _, result in category.results)
    # Distinct status values: a failed, denied or unsupported read is never shown as None or Not configured.
    # Client-facing: a denied or failed read is Not available. The exact status stays on the validated result
    # (Appendix A was removed on 2026-12-16, owner decision).
    messages = {
        "empty": "No records",
        "permission_denied": NOT_AVAILABLE,
        "retrieval_failed": NOT_AVAILABLE,
        "partial": "Incomplete",
        "unsupported": "Not supported",
        "unavailable": NOT_AVAILABLE,
        **(overrides or {}),
    }
    if has_data:
        if any(status in messages and status != "empty" for status in statuses):
            blocks.append(ReportParagraph("Some configuration information is not available."))
    else:
        for status in statuses:
            if status in messages:
                add_status(blocks, messages[status])


def add_collection_notes(blocks, category):
    for index, (label, result) in enumerate(category.results, 1):
        status = result["status"]
        message = result.get("message")
        reference = label or (f"Record {index}" if "data" in result else "")
        if status != "captured":
            prefix = f"{reference}: " if reference else ""
            blocks.append(ReportParagraph(f"{prefix}Collection status: {status.replace('_', ' ')}.",
                                          keep_with_next=bool(message)))
        elif reference and message:
            blocks.append(ReportParagraph(text(reference), keep_with_next=True))
        if message:
            blocks.append(ReportParagraph(text(message)))


# Readable names for authentication methods policy configuration IDs. Methods are rendered only when the tenant
# returns them; an unknown ID keeps its returned display name or ID.
METHOD_NAMES = {
    "Fido2": "Passkey (FIDO2)", "MicrosoftAuthenticator": "Microsoft Authenticator", "Sms": "SMS",
    "TemporaryAccessPass": "Temporary Access Pass", "HardwareOath": "Hardware OATH tokens (Preview)",
    "SoftwareOath": "Software OATH tokens", "Voice": "Voice call", "Email": "Email OTP",
    "X509Certificate": "Certificate-based authentication", "VerifiableCredentials": "Verified ID",
    "QRCodePin": "QR code",
}
# Entra admin center order of the authentication methods policy. Password is listed in the portal but has no
# configuration in the authentication methods policy, so it is never returned and never shown.
METHOD_ORDER = ("Fido2", "MicrosoftAuthenticator", "Sms", "TemporaryAccessPass", "HardwareOath", "SoftwareOath",
                "Voice", "Email", "X509Certificate", "VerifiableCredentials", "QRCodePin")
# Primary numbered subsections, in the reference order; any state. Other methods stay in the summary table and the
# embedded method settings workbook.
PRIMARY_METHODS = (("Email", "Email OTP"), ("MicrosoftAuthenticator", "Microsoft Authenticator"),
                   ("TemporaryAccessPass", "Temporary Access Pass Settings"),
                   ("SoftwareOath", "Software OATH Tokens Settings"))
AUTHENTICATION_WORKBOOK = "Authentication_Method_Settings.xlsx"
# Methods Microsoft documents as usable for self-service password reset. Security questions are not part of the
# authentication methods policy.
SSPR_CAPABLE_METHODS = {"MicrosoftAuthenticator", "Sms", "Voice", "Email", "SoftwareOath", "HardwareOath"}
TENANT_PROPERTIES = "Tenant properties"
LICENSE_SUBSCRIPTIONS = "License subscriptions"
PUBLIC_DNS = "Public DNS observations"
REFERENCE_NAMES = "Reference names"
USERS_WORKBOOK = ("Users.xlsx", "ENTRA_USERS_WORKBOOK_OBJECT", "ENTRA_USERS_WORKBOOK_LABEL")
SUPPLEMENTARY_KEYS = {TENANT_PROPERTIES, LICENSE_SUBSCRIPTIONS, PUBLIC_DNS, REFERENCE_NAMES}
# Public DNS lookup outcomes from the proxy: (document status, text shown in place of a record).
DNS_FAILURES = {"timeout": "Query timed out", "refused": "Query refused by the DNS resolver",
                "servfail": "DNS resolver failure", "lookup_failed": "Lookup error"}
DNS_OUTCOMES = {
    "mx": {"missing": ("Not published", "No MX record"), "nxdomain": ("Not published", "Domain not found in public DNS"),
           **{status: ("Lookup failed", reason) for status, reason in DNS_FAILURES.items()}},
    "dmarc": {"missing": ("Not published", "No DMARC record"),
              **{status: ("Lookup failed", reason) for status, reason in DNS_FAILURES.items()}},
}
DNS_STATUSES = {"mx": {"found", "null_mx", *DNS_OUTCOMES["mx"]}, "dmarc": {"found", "invalid", "multiple", *DNS_OUTCOMES["dmarc"]}}
NO_VALUE = "\u2014"
# Public DNS eligibility, shared with the proxy (public-dns.ts) and the backend validator: verified domains whose name
# can exist in public DNS. Special-use, reserved and private-use suffixes (RFC 2606, 6761, 6762, 7686, 8375, 9476,
# the ICANN-reserved .internal) and common internal-network suffixes are rejected.
DNS_LABEL = re.compile(r"(?!-)[a-z0-9-]{1,63}(?<!-)")
DNS_TOP_LEVEL = re.compile(r"[a-z]{2,63}|xn--[a-z0-9-]{1,59}")
DNS_PRIVATE_SUFFIXES = ("local", "localhost", "localdomain", "internal", "intranet", "private", "lan", "corp", "home",
                        "home.arpa", "arpa", "test", "example", "invalid", "onion", "alt")
DMARC_RECORD = re.compile(r"[vV]\s*=\s*DMARC1\s*(?:;|$)")


def public_domain_name(value):
    """The lowercase name when it can exist in public DNS, otherwise None."""
    if not isinstance(value, str) or len(value) > 253:
        return None
    name = value.lower()
    labels = name.split(".")
    if len(labels) < 2 or not all(DNS_LABEL.fullmatch(label) for label in labels) or not DNS_TOP_LEVEL.fullmatch(labels[-1]):
        return None
    return None if any(name == suffix or name.endswith("." + suffix) for suffix in DNS_PRIVATE_SUFFIXES) else name


def dns_lookup_exclusion(data):
    """Why a captured domain is not eligible for public DNS lookup, or None when it is."""
    if not isinstance(data, dict) or data.get("isVerified") is not True:
        return "Domain not verified"
    return None if public_domain_name(data.get("id")) else "Not a public domain name"


def dmarc_policy(record):
    """The p= policy of a single valid DMARC record (RFC 7489), or None. Nothing is inferred for an invalid record."""
    if not isinstance(record, str) or not DMARC_RECORD.match(record):
        return None
    tags = {}
    for part in filter(None, (item.strip() for item in record.split(";"))):
        tag = re.fullmatch(r"([a-z][a-z0-9_]*)\s*=\s*(.*)", part, re.I)
        if not tag or tag[1].lower() in tags:
            return None
        tags[tag[1].lower()] = tag[2].strip()
    policy = tags.get("p", "").lower()
    return policy if policy in {"none", "quarantine", "reject"} else None
# Entra presentation vocabulary (Exchange, Defender, Purview and Intune keep their own wording).
NOT_AVAILABLE = "Not available"
NOT_CONFIGURED = "Not configured"
ENTRA_AVAILABILITY = {"empty": "No records", "permission_denied": "Not available", "unsupported": "Not supported"}
CA_STATES = {"enabled": "On", "disabled": "Off", "enabledForReportingButNotEnforced": "Report-only"}
METHOD_STATES = {"enabled": "Enabled", "disabled": "Disabled"}
# Keyword values Graph uses in place of object IDs.
KEYWORDS = {
    "users": {"All": "All users", "None": "None", "GuestsOrExternalUsers": "All guest and external users"},
    "applications": {"All": "All resources (formerly all cloud apps)", "None": "None", "Office365": "Office 365",
                     "MicrosoftAdminPortals": "Microsoft Admin Portals",
                     "ServicePrincipalsInMyTenant": "All service principals in the tenant"},
    "locations": {"All": "Any network or location", "AllTrusted": "All trusted networks and locations"},
    "targets": {"all_users": "All users"},
}
# Well-known Microsoft first-party application IDs (identical in every tenant). Other IDs stay as returned.
APP_NAMES = {
    "00000002-0000-0ff1-ce00-000000000000": "Office 365 Exchange Online",
    "00000003-0000-0ff1-ce00-000000000000": "Office 365 SharePoint Online",
    "00000003-0000-0000-c000-000000000000": "Microsoft Graph",
    "00000004-0000-0ff1-ce00-000000000000": "Skype for Business Online",
    "cc15fd57-2c6c-4117-a88c-83b1d56b4bbe": "Microsoft Teams Services",
    "797f4846-ba00-4fd7-ba43-dac1f8f63013": "Windows Azure Service Management API",
}
# Microsoft Entra built-in role template IDs, from Microsoft's built-in roles reference (identical in every tenant).
ROLE_NAMES = dict(line.split("|", 1) for line in """
db506228-d27e-4b7d-95e5-295956d6615f|Agent ID Administrator
adb2368d-a9be-41b5-8667-d96778e081b0|Agent ID Developer
6b942400-691f-4bf0-9d12-d8a254a2baf5|Agent Registry Administrator
d2562ede-74db-457e-a7b6-544e236ebb61|AI Administrator
1fe13547-53f6-408d-ac04-7f8eed167b38|AI Reader
9b895d92-2cd3-44c7-9d02-a6ac2d5ea5c3|Application Administrator
cf1c38e5-3621-4004-a7cb-879624dced7c|Application Developer
9c6df0f2-1e7c-4dc3-b195-66dfbd24aa8f|Attack Payload Author
c430b396-e693-46cc-96f3-db01bf8bb62a|Attack Simulation Administrator
58a13ea3-c632-46ae-9ee0-9c0d43cd7f3d|Attribute Assignment Administrator
ffd52fa5-98dc-465c-991d-fc073eb59f8f|Attribute Assignment Reader
8424c6f0-a189-499e-bbd0-26c1753c96d4|Attribute Definition Administrator
1d336d2c-4ae8-42ef-9711-b3604ce3fc2c|Attribute Definition Reader
5b784334-f94b-471a-a387-e7219fc49ca2|Attribute Log Administrator
9c99539d-8186-4804-835f-fd51ef9e2dcd|Attribute Log Reader
ecb2c6bf-0ab6-418e-bd87-7986f8d63bbe|Attribute Provisioning Administrator
422218e4-db15-4ef9-bbe0-8afb41546d79|Attribute Provisioning Reader
c4e39bd9-1100-46d3-8c65-fb160da0071f|Authentication Administrator
25a516ed-2fa0-40ea-a2d0-12923a21473a|Authentication Extensibility Administrator
0b00bede-4072-4d22-b441-e7df02a1ef63|Authentication Extensibility Password Administrator
0526716b-113d-4c15-b2c8-68e3c22b9f80|Authentication Policy Administrator
e3973bdf-4987-49ae-837a-ba8e231c7286|Azure DevOps Administrator
7495fdc4-34c4-4d15-a289-98788ce399fd|Azure Information Protection Administrator
aaf43236-0c0d-4d5f-883a-6955382ac081|B2C IEF Keyset Administrator
3edaf663-341e-4475-9f94-5c398ef6c070|B2C IEF Policy Administrator
b0f54661-2d74-4c50-afa3-1ec803f12efe|Billing Administrator
892c5842-a9a6-463a-8041-72aa08ca3cf6|Cloud App Security Administrator
158c047a-c907-4556-b7ef-446551a6b5f7|Cloud Application Administrator
7698a772-787b-4ac8-901f-60d6b08affd2|Cloud Device Administrator
17315797-102d-40b4-93e0-432062caca18|Compliance Administrator
e6d1a23a-da11-4be4-9570-befc86d067a7|Compliance Data Administrator
b1be1c3e-b65d-4f19-8427-f6fa0d97feb9|Conditional Access Administrator
fc8ad4e2-40e4-4724-8317-bcda7503ecbf|Customer Delegated Admin Relationship Administrator
5c4f9dcd-47dc-4cf7-8c9a-9e4207cbfc91|Customer Lockbox Access Approver
38a96431-2bdf-4b4c-8b6e-5d3d8abac1a4|Desktop Analytics Administrator
88d8e3e3-8f55-4a1e-953a-9b9898b8876b|Directory Readers
d29b2b05-8046-44ba-8758-1e26182fcf32|Directory Synchronization Accounts
9360feb5-f418-4baa-8175-e2a00bac4301|Directory Writers
8329153b-31d0-4727-b945-745eb3bc5f31|Domain Name Administrator
e93e3737-fa85-474a-aee4-7d3fb86510f3|Dragon Administrator
44367163-eba1-44c3-98af-f5787879f96a|Dynamics 365 Administrator
963797fb-eb3b-4cde-8ce3-5878b3f32a3f|Dynamics 365 Business Central Administrator
3f1acade-1e04-4fbc-9b69-f0302cd84aef|Edge Administrator
b6a27b2b-f905-4b2e-81b5-0d90e0ef1fdb|Entra Backup Administrator
f42252d9-5400-4d7b-b9ef-cc582dbb8577|Entra Backup Reader
58f930cc-fcf4-4152-852c-1d7dbf502139|Entra SOC Identity Responder
29232cdf-9323-42fd-ade2-1d097af3e4de|Exchange Administrator
49eb8f75-97e9-4e37-9b2b-6c3ebfcffa31|Exchange Backup Administrator
31392ffb-586c-42d1-9346-e59415a2cc4e|Exchange Recipient Administrator
dd13091a-6207-4fc0-82ba-3641e056ab95|Extended Directory User Administrator
6e591065-9bad-43ed-90f3-e9424366d2f0|External ID User Flow Administrator
0f971eea-41eb-4569-a71e-57bb8a3eff1e|External ID User Flow Attribute Administrator
be2f45a1-457d-42af-a067-6ec1fa63bc45|External Identity Provider Administrator
a9ea8996-122f-4c74-9520-8edcd192826c|Fabric Administrator
62e90394-69f5-4237-9190-012177145e10|Global Administrator
f2ef992c-3afb-46b9-b7cf-a126ee74c451|Global Reader
ac434307-12b9-4fa1-a708-88bf58caabc1|Global Secure Access Administrator
843318fb-79a6-4168-9e6f-aa9a07481cc4|Global Secure Access Log Reader
fdd7a751-b60b-444a-984c-02652fe8fa1c|Groups Administrator
95e79109-95c0-4d8e-aee3-d01accf2d47b|Guest Inviter
729827e3-9c14-49f7-bb1b-9608f156bbb8|Helpdesk Administrator
8ac3fc64-6eca-42ea-9e69-59f4c7b60eb2|Hybrid Identity Administrator
45d8d3c5-c802-45c6-b32a-1d70b5e1e86e|Identity Governance Administrator
eb1f4a8d-243a-41f0-9fbd-c7cdf6c5ef7c|Insights Administrator
25df335f-86eb-4119-b717-0ff02de207e9|Insights Analyst
31e939ad-9672-4796-9c2e-873181342d2d|Insights Business Leader
3a2c62db-5318-420d-8d74-23affee5d9d5|Intune Administrator
2ea5ce4c-b2d8-4668-bd81-3680bd2d227a|IoT Device Administrator
74ef975b-6605-40af-a5d2-b9539d836353|Kaizala Administrator
b5a8dcf3-09d5-43a9-a639-8e29ef291470|Knowledge Administrator
744ec460-397e-42ad-a462-8b3f9747a02c|Knowledge Manager
4d6ac14f-3453-41d0-bef9-a3e0c569773a|License Administrator
59d46f88-662b-457b-bceb-5c3809e5908f|Lifecycle Workflows Administrator
ac16e43d-7b2d-40e0-ac05-243ff356ab5b|Message Center Privacy Reader
790c1fb9-7f7d-4f88-86a1-ef1f95c05c1b|Message Center Reader
1707125e-0aa2-4d4d-8655-a7c786c76a25|Microsoft 365 Backup Administrator
8c8b803f-96e1-4129-9349-20738d9f9652|Microsoft 365 Migration Administrator
9f06204d-73c1-4d4c-880a-6edb90606fd8|Microsoft Entra Joined Device Local Administrator
ee67aa9c-e510-4759-b906-227085a7fd4d|Microsoft Graph Data Connect Administrator
1501b917-7653-4ff9-a4b5-203eaf33784f|Microsoft Hardware Warranty Administrator
281fe777-fb20-4fbb-b7a3-ccebce5b0d96|Microsoft Hardware Warranty Specialist
d37c8bed-0711-4417-ba38-b4abe66ce4c2|Network Administrator
2b745bdf-0803-4d80-aa65-822c4493daac|Office Apps Administrator
92ed04bf-c94a-4b82-9729-b799a7a4c178|Organizational Branding Administrator
9d70768a-0cbc-4b4c-aea3-2e124b2477f4|Organizational Data Source Administrator
e48398e2-f4bb-4074-8f31-4586725e205b|Organizational Messages Approver
507f53e4-4e52-4077-abd3-d2e1558b6ea2|Organizational Messages Writer
4ba39ca4-527c-499a-b93d-d9b492c50246|Partner Tier1 Support
e00e864a-17c5-4a4b-9c06-f5b95a8d5bd8|Partner Tier2 Support
966707d0-3269-4727-9be2-8c3a10f19b9d|Password Administrator
024906de-61e5-49c8-8572-40335f1e0e10|People Administrator
af78dc32-cf4d-46f9-ba4e-4428526346b5|Permissions Management Administrator
78b0ccd1-afc2-4f92-9116-b41aedd09592|Places Administrator
11648597-926c-4cf3-9c36-bcebb0ba8dcc|Power Platform Administrator
644ef478-e28f-4e28-b9dc-3fdde9aa0b1f|Printer Administrator
e8cef6f1-e4bd-4ea8-bc07-4b8d950f4477|Printer Technician
7be44c8a-adaf-4e2a-84d6-ab2649e08a13|Privileged Authentication Administrator
e8611ab8-c189-46e8-94e1-60213ab1f814|Privileged Role Administrator
3f04f91a-4ad7-4bd3-bcfa-49882ea1a88a|Purview Workload Content Administrator
e07494ad-1654-4dd2-922e-6f81a71bf00f|Purview Workload Content Reader
02d5655b-c1cf-4e5f-98da-5fb919085bf6|Purview Workload Content Writer
4a5d8f65-41da-4de4-8968-e035b65339cf|Reports Reader
c0c46a03-c257-4f91-ab71-3c7e59c89d97|Resource Policy Administrator
1dae4b79-8aea-40ab-9ad0-30d3ab1fa9c1|Resource Policy Evaluator
311877b7-9a2e-4337-81c2-068a250eaa22|Resource Policy Reader
0964bb5e-9bdb-4d7b-ac29-58e794862a40|Search Administrator
8835291a-918c-4fd7-a9ce-faa49f0cf7d9|Search Editor
194ae4cb-b126-40b2-bd5b-6091b380977d|Security Administrator
5f2222b1-57c3-48ba-8ad5-d4759f1fde6f|Security Operator
5d6b6bb7-de71-4623-b4af-96380a352509|Security Reader
f023fd81-a637-4b56-95fd-791ac0226033|Service Support Administrator
f28a1f50-f6e7-4571-818b-6a12f2af6b6c|SharePoint Administrator
99009c4a-3b3f-4957-82a9-9d35e12db77e|SharePoint Advanced Management Administrator
9d3e04ba-3ee4-4d1b-a3a7-9aef423a09be|SharePoint Backup Administrator
1a7d78b6-429f-476b-b8eb-35fb715fffd4|SharePoint Embedded Administrator
75941009-915a-4869-abe7-691bff18279e|Skype for Business Administrator
69091246-20e8-4a56-aa4d-066075b2a7a8|Teams Administrator
baf37b3a-610e-45da-9e62-d9d1e5e8914b|Teams Communications Administrator
f70938a0-fc10-4177-9e90-2178f8765737|Teams Communications Support Engineer
fcf91098-03e3-41a9-b5ba-6f0ec8188a12|Teams Communications Support Specialist
3d762c5a-1b6c-493f-843e-55a3b42923d4|Teams Devices Administrator
2fe872fb-daa8-4afc-8f6c-53c4565cfef4|Teams External Collaboration Administrator
1076ac91-f3d9-41a7-a339-dcdf5f480acc|Teams Reader
aa38014f-0993-46e9-9b45-30501a20909d|Teams Telephony Administrator
112ca1a2-15ad-4102-995e-45b0bc479a6a|Tenant Creator
1981f584-96e9-4a6f-95b0-f522373f8fae|Tenant Governance Administrator
e0a4caa6-fe82-443f-b92f-d87341d17b2e|Tenant Governance Reader
b8e31d83-1534-480f-9b10-0338ded51b7e|Tenant Governance Relationship Administrator
124577f8-48ed-456a-839f-13b419002e33|Tenant Governance Relationship Reader
75934031-6c7e-415a-99d7-48dbd49e875e|Usage Summary Reports Reader
fe930be7-5e62-47db-91af-98c3a49a38b1|User Administrator
27460883-1df1-4691-b032-3b79643e5e63|User Experience Success Manager
e300d9e7-4a2b-4295-9eff-f1c78b36cc98|Virtual Visits Administrator
0ec3f692-38d6-4d14-9e69-0377ca7797ad|Viva Glint Tenant Administrator
92b086b3-e367-4ef2-b869-1de128fb986e|Viva Goals Administrator
87761b17-1ed2-4af3-9acd-92a150038160|Viva Pulse Administrator
11451d60-acb2-45eb-a7d6-43d0f0125c13|Windows 365 Administrator
32696413-001a-46ae-978c-ce0f6b3620d2|Windows Update Deployment Administrator
810a2642-a034-447f-a5e8-41beaa378541|Yammer Administrator
""".strip().splitlines())
GUEST_TYPES = {"internalGuest": "Local guest users", "b2bCollaborationGuest": "B2B collaboration guest users",
               "b2bCollaborationMember": "B2B collaboration member users", "b2bDirectConnectUser": "B2B direct connect users",
               "otherExternalUser": "Other external users", "serviceProvider": "Service provider users"}
GRANT_CONTROLS = {"block": "Block access", "mfa": "Require multifactor authentication",
                  "compliantDevice": "Require device to be marked as compliant",
                  "domainJoinedDevice": "Require Microsoft Entra hybrid joined device",
                  "approvedApplication": "Require approved client app", "compliantApplication": "Require app protection policy",
                  "passwordChange": "Require password change", "riskRemediation": "Require risk remediation"}
CLIENT_APP_TYPES = {"all": "All client apps", "browser": "Browser",
                    "mobileAppsAndDesktopClients": "Mobile apps and desktop clients",
                    "exchangeActiveSync": "Exchange ActiveSync clients", "other": "Other clients"}
PLATFORMS = {"all": "Any device", "android": "Android", "iOS": "iOS", "windows": "Windows",
             "windowsPhone": "Windows Phone", "macOS": "macOS", "linux": "Linux"}
AUTHENTICATION_FLOWS = {"deviceCodeFlow": "Device code flow", "authenticationTransfer": "Authentication transfer"}
RISK_LEVELS = {"low": "Low", "medium": "Medium", "high": "High", "none": "No risk", "minor": "Minor",
               "moderate": "Moderate", "elevated": "Elevated"}
# Assignment and resource lists with more entries than this move to an embedded workbook.
EXCEL_LIST_THRESHOLD = 20
CA_INVENTORY_WORKBOOK = "Conditional_Access_Policies.xlsx"
USER_ACTIONS = {"urn:user:registersecurityinfo": "Register security information",
                "urn:user:registerdevice": "Register or join devices"}
DNS_SERVICES = {"Email": "Exchange Online (Email)", "OfficeCommunicationsOnline": "Teams and Skype for Business "
                "(OfficeCommunicationsOnline)", "SharePointDefaultDomain": "SharePoint (SharePointDefaultDomain)",
                "OrgIdAuthentication": "Microsoft Entra ID (OrgIdAuthentication)", "Intune": "Intune (Intune)"}


def domain_capabilities(domain):
    """Capabilities of a verified domain with the service names of the DNS tables; unknown ones as returned."""
    value = domain.get("capabilities") if isinstance(domain, dict) else None
    if not isinstance(value, str) or not value.strip():
        return cell_value(domain, "capabilities")
    return "\n".join(DNS_SERVICES.get(part.strip(), part.strip()) for part in value.split(","))


def entra_value(value):
    """Readable value: empty collection None, null Not set, booleans Yes/No; actual values unchanged."""
    if value is None:
        return NULL_DISPLAY
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (list, dict)) and not value:
        return "None"
    if isinstance(value, list) and all(isinstance(item, (str, int, float, bool, type(None))) for item in value):
        return "\n".join(entra_value(item) for item in value)
    if isinstance(value, (list, dict)):
        return text(json.dumps(value, ensure_ascii=False))
    return "None" if value == "" else text(value)


def entra_rows(data, prefix=""):
    """Flatten a Graph object into readable (setting, value) rows; scalar lists stay in one cell, Graph type names
    are omitted."""
    rows = []
    for key, value in data.items():
        if key == "@odata.type":
            continue
        label = f"{prefix}{field_label(key)}"
        if isinstance(value, dict) and value:
            rows.extend(entra_rows(value, label + " – ") or [(label, "None")])
        elif isinstance(value, list) and any(isinstance(item, (dict, list)) for item in value):
            for index, item in enumerate(value, 1):
                name = f"{label} – {record_heading(item) or index}"
                rows.extend(entra_rows(item, name + " – ") or [(name, "None")] if isinstance(item, dict)
                            else [(name, entra_value(item))])
        else:
            rows.append((label, entra_value(value)))
    return rows


def add_entra_table(blocks, rows, title, table_numbers):
    if rows:
        add_table(blocks, ReportTable([(text(label), value) for label, value in rows]), title, table_numbers)


def cell_value(data, key):
    if not isinstance(data, dict) or key not in data:
        return NOT_RETURNED
    return entra_value(data[key])


def data_rows(category, *, supplementary=None):
    """Data rows; supplementary single-key rows are kept apart unless one is asked for."""
    rows = []
    for label, result in category.results:
        if "data" not in result:
            continue
        data = result["data"]
        key = next(iter(data)) if isinstance(data, dict) and len(data) == 1 else None
        if (key in SUPPLEMENTARY_KEYS) == bool(supplementary) and (not supplementary or key == supplementary):
            rows.append((label, data[key] if supplementary else data))
    return rows


def method_name(method, index):
    identifier = method.get("id") if isinstance(method, dict) else None
    if isinstance(identifier, str) and identifier in METHOD_NAMES:
        return METHOD_NAMES[identifier]
    return record_heading(method) or (identifier if isinstance(identifier, str) and identifier else f"Method {index}")


def graph_date(value):
    if value is None:
        return NULL_DISPLAY
    try:
        moment = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
        return f"{moment.astimezone(timezone.utc):%Y-%m-%d %H:%M} UTC" if moment.tzinfo else text(value)
    except ValueError:
        return text(value)


def duration_text(amount, unit="minutes"):
    if not isinstance(amount, int) or isinstance(amount, bool):
        return entra_value(amount)
    base = {"minutes": 60, "seconds": 3600}[unit]
    for size, name in ((base * 24, "Day"), (base, "Hour")):
        if amount and amount % size == 0:
            count_ = amount // size
            return f"{count_} {name}{'s' if count_ != 1 else ''} ({amount} {unit})"
    return f"{amount} {unit}"


def resolve(kind, identifier, names):
    """Readable name for an ID under the existing data; unresolved IDs are kept as returned."""
    if not isinstance(identifier, str):
        return entra_value(identifier)
    keyword = KEYWORDS.get(kind, {}).get(identifier)
    if keyword:
        return keyword
    name = (names.get(kind) or {}).get(identifier.lower())
    return f"{name}" if name else identifier


def resolved_list(kind, values, names):
    return "\n".join(resolve(kind, value, names) for value in values) if isinstance(values, list) else entra_value(values)


def entra_names(categories):
    """ID-to-name maps from validated snapshot rows: users, named locations, reference names; static roles and apps."""
    names = {"users": {}, "locations": {}, "roles": dict(ROLE_NAMES), "applications": dict(APP_NAMES), "groups": {}}
    for label, results in categories.items():
        for _, result in results:
            data = result.get("data")
            if label == "Users" and isinstance(data, dict) and isinstance(data.get("id"), str):
                parts = [value for value in (data.get("displayName"), data.get("userPrincipalName"))
                         if isinstance(value, str) and value]
                if parts:
                    names["users"][data["id"].lower()] = f"{parts[0]} ({parts[1]})" if len(parts) > 1 else parts[0]
            elif label == "Named Locations" and isinstance(data, dict) and isinstance(data.get("id"), str) \
                    and isinstance(data.get("displayName"), str):
                names["locations"][data["id"].lower()] = data["displayName"]
            elif isinstance(data, dict) and isinstance(data.get(REFERENCE_NAMES), dict):
                for kind, key in (("users", "users"), ("locations", "namedLocations"), ("groups", "groups")):
                    mapping = data[REFERENCE_NAMES].get(key)
                    if isinstance(mapping, dict):
                        # Group display names are not unique, so the object ID stays next to the name.
                        names[kind].update({str(identifier).lower(): f"{text(name)} ({identifier})" if kind == "groups"
                                            else text(name) for identifier, name in mapping.items()
                                            if isinstance(name, str) and name})
    return names


def add_overview(blocks, category, depth, table_numbers, names=None):
    for _, data in data_rows(category):
        organizations = data if isinstance(data, list) else [data]
        for organization in organizations:
            if not isinstance(organization, dict):
                add_entra_table(blocks, [("Value", entra_value(organization))], caption_title(category.label), table_numbers)
                continue
            domains = organization.get("verifiedDomains")
            domains = domains if isinstance(domains, list) else []
            default = next((item.get("name") for item in domains if isinstance(item, dict) and item.get("isDefault") is True), None)
            initial = next((item.get("name") for item in domains if isinstance(item, dict) and item.get("isInitial") is True), None)
            rows = [("Tenant name", cell_value(organization, "displayName")),
                    ("Tenant ID", cell_value(organization, "id")),
                    ("Primary domain", text(default) if default is not None else NOT_RETURNED),
                    ("Initial domain", text(initial) if initial is not None else NOT_RETURNED),
                    ("Tenant type", cell_value(organization, "tenantType"))]
            add_entra_table(blocks, rows, caption_title(category.label, "Tenant overview"), table_numbers)
            extra = {key: value for key, value in organization.items()
                     if key not in {"id", "displayName", "tenantType", "verifiedDomains"}}
            if extra:
                add_heading(blocks, "Additional Tenant Details", depth)
                add_entra_table(blocks, entra_rows(extra), caption_title(category.label, "Additional tenant details"),
                                table_numbers)
            if domains:
                add_table(blocks, ReportTable(
                    [(cell_value(item, "name"), cell_value(item, "isDefault"), cell_value(item, "isInitial"),
                      cell_value(item, "type"), domain_capabilities(item)) for item in domains],
                    ("Verified domain", "Default", "Initial", "Type", "Capabilities"), (32, 12, 12, 16, 28), "inventory"),
                    "Verified domains", table_numbers)
    for _, skus in data_rows(category, supplementary=LICENSE_SUBSCRIPTIONS):
        add_heading(blocks, "License Summary", depth)
        if isinstance(skus, list) and skus:
            def units(sku, key):
                prepaid = sku.get("prepaidUnits") if isinstance(sku, dict) else None
                return cell_value(prepaid, key) if isinstance(prepaid, dict) else cell_value(sku, "prepaidUnits")
            add_table(blocks, ReportTable(
                [(cell_value(sku, "skuPartNumber"), cell_value(sku, "capabilityStatus"), units(sku, "enabled"),
                  cell_value(sku, "consumedUnits"), cell_value(sku, "appliesTo")) for sku in skus],
                ("Subscription (SKU)", "Status", "Enabled units", "Consumed units", "Applies to"),
                (34, 16, 16, 16, 18), "inventory"), "License summary", table_numbers)
        else:
            add_status(blocks, ENTRA_AVAILABILITY["empty"])


def add_properties_and_defaults(blocks, category, depth, table_numbers, names=None):
    for _, properties in data_rows(category, supplementary=TENANT_PROPERTIES):
        add_heading(blocks, "Tenant Properties", depth)
        if isinstance(properties, dict) and properties.get("onPremisesSyncEnabled", "") is None:
            # Microsoft Graph (organization resource): null means the tenant is not synchronized from on-premises.
            properties = {**properties, "onPremisesSyncEnabled": False}
            if properties.get("onPremisesLastSyncDateTime", "") is None:
                properties["onPremisesLastSyncDateTime"] = "Not applicable"
        rows = entra_rows(properties) if isinstance(properties, dict) else [("Value", entra_value(properties))]
        add_entra_table(blocks, rows, caption_title(category.label, "Tenant properties"), table_numbers)
    for _, data in data_rows(category):
        add_heading(blocks, "Security Defaults", depth)
        rows = entra_rows(data) if isinstance(data, dict) else [("Value", entra_value(data))]
        add_entra_table(blocks, rows, caption_title(category.label, "Security defaults"), table_numbers)


def add_deleted_users(blocks, category, depth, table_numbers, names=None):
    users = data_rows(category)
    if not users:
        return
    rows = []
    for label, data in users:
        record = data if isinstance(data, dict) else {}
        licenses = record.get("assignedLicenses")
        rows.append((cell_value(record, "displayName"), cell_value(record, "userPrincipalName"),
                     cell_value(record, "userType"),
                     graph_date(record["deletedDateTime"]) if "deletedDateTime" in record else NOT_RETURNED,
                     f"{len(licenses)} assignment(s)" if isinstance(licenses, list) and licenses
                     else cell_value(record, "assignedLicenses")))
    add_table(blocks, ReportTable(rows, ("Display name", "User principal name", "User type", "Deleted", "Licenses"),
                                  (24, 32, 12, 18, 14), "inventory"), "Deleted users", table_numbers)


def target_rows(targets, names, *, kind="targets"):
    rows = []
    for target in targets:
        if not isinstance(target, dict):
            rows.append((entra_value(target), NOT_RETURNED))
            continue
        target_type = target.get("targetType")
        lookup = "users" if target_type == "user" else "groups" if target_type == "group" else kind
        identifier = target.get("id")
        name = KEYWORDS["targets"].get(identifier) if isinstance(identifier, str) else None
        rows.append((name or resolve(lookup, identifier, names),
                     text(target_type).capitalize() if isinstance(target_type, str) else cell_value(target, "targetType")))
    return rows


def method_enabled(method):
    """Yes / No for the returned state; anything else is Not available."""
    state = method.get("state") if isinstance(method, dict) else None
    return {"enabled": "Yes", "disabled": "No"}.get(state, NOT_AVAILABLE)


def method_target(method):
    """Portal-style target from the returned include targets only: All users, or the number of groups (and users).
    A missing include list is Not available. A returned empty list is None, also for an enabled method: Microsoft Graph
    documents exactly that response for Email OTP, whose use by guests is a separate setting."""
    include = method.get("includeTargets") if isinstance(method, dict) else None
    if not isinstance(include, list):
        return NOT_AVAILABLE
    if not include:
        return "None"
    targets = [target for target in include if isinstance(target, dict)]
    if any(target.get("id") == "all_users" for target in targets):
        return "All users"
    parts = []
    for kind, word in (("group", "group"), ("user", "user")):
        number = sum(1 for target in targets if target.get("targetType") == kind)
        if number:
            parts.append(f"{number} {word}{'s' if number != 1 else ''}")
    other = len(include) - sum(1 for target in targets if target.get("targetType") in {"group", "user"})
    if other:
        parts.append(f"{other} other target{'s' if other != 1 else ''}")
    return ", ".join(parts)


def target_names(method, key, names):
    """Included or excluded target names, keeping unresolved IDs; Not available when the list was not returned."""
    if not isinstance(method, dict) or key not in method:
        return NOT_AVAILABLE
    targets = method[key]
    if not isinstance(targets, list):
        return entra_value(targets)
    return "\n".join(name for name, _ in target_rows(targets, names)) or "None"


AUTHENTICATION_MODES = {"any": "Any", "push": "Push", "deviceBasedPush": "Passwordless"}


def per_target(method, key, names, display):
    """One value for all include targets, or one line per target when they differ; None when no target has it."""
    include = method.get("includeTargets") if isinstance(method, dict) else None
    if not isinstance(include, list):
        return None
    pairs = [(name, display(source.get(key)) if key in source else NOT_RETURNED)
             for (name, _), source in zip(target_rows(include, names), include)
             if isinstance(source, dict)]
    if not any(isinstance(source, dict) and key in source for source in include):
        return None
    values = {value for _, value in pairs}
    return values.pop() if len(values) == 1 else "\n".join(f"{name}: {value}" for name, value in pairs)


def method_target_rows(method, names):
    """Enable and Target rows: enablement, target, included and excluded groups, and per-target options."""
    rows = [("Enable", method_enabled(method)), ("Target", method_target(method)),
            ("Included groups", target_names(method, "includeTargets", names)),
            ("Excluded groups", target_names(method, "excludeTargets", names))]
    registration = per_target(method, "isRegistrationRequired", names,
                              lambda value: "Required" if value is True else "Optional" if value is False
                              else entra_value(value))
    if registration is not None:
        rows.append(("Registration", registration))
    mode = per_target(method, "authenticationMode", names,
                      lambda value: AUTHENTICATION_MODES.get(value, entra_value(value)))
    if mode is not None:
        rows.append(("Authentication mode", mode))
    return rows


# All-zero GUID that Graph returns as the feature-setting target when no group is selected.
NO_FEATURE_TARGET = "00000000-0000-0000-0000-000000000000"
FEATURE_LABELS = {
    "displayAppInformationRequiredState": "Show application name in push and passwordless notifications",
    "displayLocationInformationRequiredState": "Show geographic location in push and passwordless notifications",
    "companionAppAllowedState": "Microsoft Authenticator on companion applications",
    "numberMatchingRequiredState": "Require number matching for push notifications",
}
FEATURE_STATES = {"default": "Microsoft managed", "enabled": "Enabled", "disabled": "Disabled"}


def method_settings(method, names):
    """Readable Configure rows for one method. Email OTP shows its portal setting only; for the other methods,
    properties without a readable mapping are kept as returned (Graph type names are omitted)."""
    handled = {"@odata.type", "id", "state", "includeTargets", "excludeTargets"}
    rows = []
    identifier = method.get("id")
    if identifier == "Email":
        value = method.get("allowExternalIdToUseEmailOtp", None)
        return [("Allow external users to use email OTP",
                 {"enabled": "Yes", "disabled": "No", "default": "Default"}.get(value, entra_value(value))
                 if "allowExternalIdToUseEmailOtp" in method else NOT_AVAILABLE)]
    if identifier == "MicrosoftAuthenticator":
        if "isSoftwareOathEnabled" in method:
            handled.add("isSoftwareOathEnabled")
            rows.append(("Allow use of Microsoft Authenticator OTP", entra_value(method["isSoftwareOathEnabled"])))
        features = method.get("featureSettings")
        if isinstance(features, dict):
            handled.add("featureSettings")
            for key, feature in features.items():
                label = FEATURE_LABELS.get(key, field_label(key))
                if not isinstance(feature, dict):
                    rows.append((label, entra_value(feature)))
                    continue
                state = feature.get("state")
                rows.append((label, FEATURE_STATES.get(state, entra_value(state))))
                for part, title in (("includeTarget", "included"), ("excludeTarget", "excluded")):
                    target = feature.get(part)
                    if isinstance(target, dict):
                        rows.append((f"{label} – {title}", "None" if target.get("id") == NO_FEATURE_TARGET
                                     else target_rows([target], names)[0][0]))
                rows.extend(entra_rows({key: value for key, value in feature.items()
                                        if key not in {"state", "includeTarget", "excludeTarget"}}, label + " – "))
    if identifier == "TemporaryAccessPass":
        for key, label in (("minimumLifetimeInMinutes", "Minimum lifetime"), ("maximumLifetimeInMinutes", "Maximum lifetime"),
                           ("defaultLifetimeInMinutes", "Default lifetime")):
            if key in method:
                handled.add(key)
                rows.append((label, duration_text(method[key])))
        for key, label in (("isUsableOnce", "One-time use"), ("defaultLength", "Length (characters)")):
            if key in method:
                handled.add(key)
                rows.append((label, entra_value(method[key])))
    rows.extend(entra_rows({key: value for key, value in method.items() if key not in handled}))
    return rows


def ordered_methods(methods):
    """Returned methods in the Entra admin center order; unknown methods follow in returned order."""
    named = [(method_name(method, position), method) for position, method in enumerate(methods, 1)]
    order = {identifier.lower(): index for index, identifier in enumerate(METHOD_ORDER)}

    def rank(item):
        identifier = item[1].get("id") if isinstance(item[1], dict) else None
        return order.get(identifier.lower(), len(order)) if isinstance(identifier, str) else len(order)

    return sorted(named, key=rank)


def add_mini_heading(blocks, title, level):
    """Unnumbered heading in the Heading N look, kept out of the Table of Contents at any TOC depth."""
    blocks.append(ReportParagraph(text(title), level=min(level, 6), toc=False))


def add_authentication_methods(blocks, category, depth, table_numbers, names=None):
    names = names or {}
    prefix = category_number(blocks, category.heading or category.label)
    mini = prefix.count(".") + 3 if prefix else depth + 1
    for _, data in data_rows(category):
        methods = data.get("authenticationMethodConfigurations") if isinstance(data, dict) else None
        if not isinstance(methods, list):
            add_entra_table(blocks, entra_rows(data) if isinstance(data, dict) else [("Value", entra_value(data))],
                            caption_title(category.label, "Policy settings"), table_numbers)
            continue
        named = ordered_methods(methods)
        add_table(blocks, ReportTable(
            [(name, method_target(method), method_enabled(method)) for name, method in named],
            ("Method", "Target", "Enabled"), (50, 30, 20), "inventory"), "Authentication methods summary", table_numbers)
        add_method_details(blocks, data, named, mini if prefix else depth, table_numbers, names)

        by_id = {method.get("id"): (name, method) for name, method in named if isinstance(method, dict)}
        index = 0
        for identifier, title in PRIMARY_METHODS:
            if identifier not in by_id:
                continue
            index += 1
            name, method = by_id[identifier]
            number = add_numbered_subsection(blocks, prefix, index, title, depth)
            level = mini if prefix else number
            settings = method_settings(method, names)
            blocks.append(record_introduction(title, tables=1 + bool(settings)))
            add_mini_heading(blocks, "Enable and Target", level)
            add_table(blocks, ReportTable(method_target_rows(method, names), ("Setting", "Configuration")),
                      caption_title(category.label, title, "Enable and target"), table_numbers)
            # Software OATH tokens has no configurable settings in the reference: Enable and Target only. Any
            # setting the policy does return is still shown rather than dropped.
            if identifier == "SoftwareOath" and not settings:
                continue
            add_mini_heading(blocks, "Configure", level)
            if settings:
                add_table(blocks, ReportTable([(text(label), value) for label, value in settings],
                                              ("Setting", "Configuration")),
                          caption_title(category.label, title, "Configure"), table_numbers)
            else:
                blocks.append(ReportParagraph("No additional configuration settings apply to this method."))


def add_method_details(blocks, data, named, level, table_numbers, names):
    """Settings of the methods without a numbered subsection, and the tenant-wide policy settings, kept in one
    embedded workbook instead of additional body tables."""
    primary = {identifier for identifier, _ in PRIMARY_METHODS}
    details = []
    for name, method in named:
        if isinstance(method, dict) and method.get("id") in primary:
            continue
        if not isinstance(method, dict):
            details.append((name, "Value", entra_value(method)))
            continue
        details += [(name, label, value) for label, value in method_target_rows(method, names)]
        details += [(name, text(label), value) for label, value in method_settings(method, names)]
    details += [("Authentication methods policy", text(label), value)
                for label, value in policy_settings_rows(data, names)]
    if details:
        add_mini_heading(blocks, "Additional Method Settings", level)
        add_table(blocks, ReportTable(details, ("Method", "Setting", "Configuration"), (25, 35, 40), "detail",
                                      workbook=(AUTHENTICATION_WORKBOOK, "Method Settings"),
                                      workbook_widths=(32, 48, 70)),
                  caption_title("Authentication Methods", "Additional method and policy settings"), table_numbers)


def policy_settings_rows(data, names):
    """Tenant-wide authentication methods policy settings, including the registration campaign."""
    settings = {key: value for key, value in data.items()
                if key not in {"authenticationMethodConfigurations", "registrationEnforcement"}}
    rows = entra_rows(settings)
    campaign = data.get("registrationEnforcement")
    campaign = campaign.get("authenticationMethodsRegistrationCampaign") if isinstance(campaign, dict) else None
    if isinstance(campaign, dict):
        label = "Registration campaign"
        for key, value in campaign.items():
            if key == "snoozeDurationInDays":
                rows.append((f"{label} – snooze duration", f"{value} days" if isinstance(value, int) else entra_value(value)))
            elif key == "state":
                rows.append((f"{label} – state", {"default": "Default (Microsoft managed)", "enabled": "Enabled",
                                                   "disabled": "Disabled"}.get(value, entra_value(value))))
            elif key in {"includeTargets", "excludeTargets"} and isinstance(value, list):
                lines = []
                for (name, _), target in zip(target_rows(value, names), value):
                    method = target.get("targetedAuthenticationMethod") if isinstance(target, dict) else None
                    if isinstance(method, str) and method:
                        name += " – " + METHOD_NAMES.get(method[:1].upper() + method[1:], method)
                    lines.append(name)
                rows.append((f"{label} – {'included' if key == 'includeTargets' else 'excluded'}",
                             "\n".join(lines) or "None"))
            else:
                rows.extend(entra_rows({key: value}, f"{label} – "))
    elif isinstance(data.get("registrationEnforcement"), dict):
        rows.extend(entra_rows({"registrationEnforcement": data["registrationEnforcement"]}))
    return rows


# Collector key for the administrator setting (authorizationPolicy.allowedToUseSSPR).
ADMIN_SSPR = "Administrators can use SSPR"


def migration_state(data):
    policy = data.get("Authentication methods policy") if isinstance(data, dict) else None
    state = policy.get("policyMigrationState") if isinstance(policy, dict) else None
    return policy, (state if isinstance(state, str) else None)


def add_password_reset(blocks, category, depth, table_numbers, names=None):
    prefix = category_number(blocks, category.heading or category.label)
    for _, data in data_rows(category):
        if not isinstance(data, dict):
            add_entra_table(blocks, [("Value", entra_value(data))], caption_title(category.label), table_numbers)
            continue
        policy, state = migration_state(data)
        # The general-user setting (None / Selected / All) has no supported Graph source, so it has no row;
        # allowedToUseSSPR applies to administrators only.
        rows = [("Administrators can use self-service password reset", cell_value(data, ADMIN_SSPR))]
        rows += entra_rows({key: value for key, value in data.items()
                            if key not in {ADMIN_SSPR, "Authentication methods policy"}})
        add_table(blocks, ReportTable([(text(label), value) for label, value in rows], ("Setting", "Configuration")),
                  caption_title(category.label, "Properties"), table_numbers)
        add_numbered_subsection(blocks, prefix, 1, "Authentication Method", depth)
        methods = policy.get("authenticationMethodConfigurations") if isinstance(policy, dict) else None
        if (state or "").lower() not in {"migrationinprogress", "migrationcomplete"} or not isinstance(methods, list):
            add_status(blocks, NOT_AVAILABLE)
            continue
        add_table(blocks, ReportTable(
            [(name, method_enabled(method),
              ("Yes" if method.get("id") in SSPR_CAPABLE_METHODS else "No") if isinstance(method, dict) else NOT_AVAILABLE)
             for name, method in ordered_methods(methods)],
            ("Method", "Enabled", "Usable for password reset"), (50, 20, 30), "inventory"),
            "Password reset authentication methods", table_numbers)


def ca_state(data):
    if not isinstance(data, dict) or "state" not in data:
        return NOT_RETURNED
    return CA_STATES.get(data["state"], entra_value(data["state"]))


def guests_text(guests, names):
    if guests is None:
        return None
    if not isinstance(guests, dict):
        return entra_value(guests)
    lines = []
    types = guests.get("guestOrExternalUserTypes")
    if isinstance(types, str) and types:
        lines += [GUEST_TYPES.get(item.strip(), item.strip()) for item in types.split(",") if item.strip()]
    tenants = guests.get("externalTenants")
    if isinstance(tenants, dict):
        kind = tenants.get("membershipKind")
        members = tenants.get("members")
        lines.append("External tenants: " + ("All" if kind == "all" else ", ".join(map(text, members))
                                             if isinstance(members, list) and members else entra_value(kind)))
    extra = {key: value for key, value in guests.items() if key not in {"guestOrExternalUserTypes", "externalTenants"}}
    lines += [f"{label}: {value}" for label, value in entra_rows(extra)]
    return "\n".join(lines) or "None"


def configured(value):
    return value not in (None, [], {}, "")


def mapped_list(values, mapping):
    """Readable names for a list of Graph keywords; unknown values stay as returned."""
    if isinstance(values, list):
        return "\n".join(mapping.get(item, text(item)) if isinstance(item, str) else entra_value(item) for item in values)
    return entra_value(values)


def workbook_filename(*parts):
    """Embedded workbook filename from meaningful parts, within the embedded-package filename rules."""
    stem = re.sub(r"_+", "_", "_".join(re.sub(r"[^A-Za-z0-9-]+", "_", part).strip("_") for part in parts if part))
    stem = stem if stem[:1].isalpha() else "Entra_" + stem
    return stem[:46].rstrip("_-") + ".xlsx"


def list_items(label, kind, values, names):
    """(type, name, ID) rows for one returned list; resolved names keep the original ID in its own column."""
    if not isinstance(values, list):
        return [(label, entra_value(values), "")]
    items = []
    for value in values:
        name = resolve(kind, value, names)
        if isinstance(value, str):
            suffix = f" ({value})"
            items.append((label, name[:-len(suffix)] if name.endswith(suffix) else name, text(value)))
        else:
            items.append((label, name, ""))
    return items


def row_items(rows):
    """(type, value, "") rows for settings without object IDs, one row per listed value."""
    return [(label, line, "") for label, value in rows for line in str(value).split("\n")]


def add_list_workbook(blocks, items, filename, sheet, title, table_numbers):
    counts = {}
    for label, _, _ in items:
        counts[label] = counts.get(label, 0) + 1
    add_table(blocks, ReportTable(
        items, ("Type", "Name", "ID"), (24, 46, 30), "detail", workbook=(filename, sheet),
        summary=f"{len(items)} entries ({'; '.join(f'{label}: {number}' for label, number in counts.items())}).",
        workbook_widths=(26, 60, 40)), title, table_numbers)


def assignment_items(users, clients, side, names):
    """Every included or excluded assignment as (type, name, ID) rows."""
    items = []
    if isinstance(users, dict):
        for key, label, kind in ((f"{side}Users", "Users", "users"), (f"{side}Groups", "Groups", "groups"),
                                 (f"{side}Roles", "Directory roles", "roles")):
            if configured(users.get(key)):
                items += list_items(label, kind, users[key], names)
        guests = users.get(f"{side}GuestsOrExternalUsers")
        if configured(guests):
            items += row_items([("Guest or external users", guests_text(guests, names))])
    if isinstance(clients, dict):
        if configured(clients.get(f"{side}ServicePrincipals")):
            items += list_items("Workload identities", "applications", clients[f"{side}ServicePrincipals"], names)
        flt = clients.get("servicePrincipalFilter")
        if side == "include" and configured(flt):
            items += row_items([("Workload identity filter", "\n".join(f"{label}: {value}"
                                                                        for label, value in entra_rows(flt)))])
    return items


def assignment_rows(users, clients, side, names):
    rows = []
    if isinstance(users, dict):
        for key, label, kind in ((f"{side}Users", "Users", "users"), (f"{side}Groups", "Groups", "groups"),
                                 (f"{side}Roles", "Directory roles", "roles")):
            if configured(users.get(key)):
                rows.append((label, resolved_list(kind, users[key], names)))
        guests = users.get(f"{side}GuestsOrExternalUsers")
        if configured(guests):
            rows.append(("Guest or external users", guests_text(guests, names)))
    if isinstance(clients, dict):
        if configured(clients.get(f"{side}ServicePrincipals")):
            rows.append(("Workload identities", resolved_list("applications", clients[f"{side}ServicePrincipals"], names)))
        flt = clients.get("servicePrincipalFilter")
        if side == "include" and configured(flt):
            rows.append(("Workload identity filter", "\n".join(f"{label}: {value}" for label, value in entra_rows(flt))))
    return rows


def add_ca_heading(blocks, number, title, depth):
    if number:
        # Numbered Heading 4/5 configuration subsections stay in the body only, in Entra-only and mixed reports.
        level = number.count(".") + 1
        blocks.append(ReportParagraph(text(f"{number} {title}"), level=min(level, 6), toc=level < 4))
    else:
        add_heading(blocks, title, depth)


def add_policy_details(blocks, data, number, depth, table_numbers, names, name):
    """One Conditional Access policy: summary, then numbered Users, Target Resources, Network, Conditions,
    Grant Access and Session subsections. Numbering is omitted only when no section number is known."""
    def sub(index):
        return f"{number}.{index}" if number else None

    def child(index, inner):
        return f"{number}.{index}.{inner}" if number else None

    def caption(*parts):
        return caption_title("Conditional Access Policies", name, *parts)

    def statement(value, *details):
        add_status(blocks, value, *details)

    if not isinstance(data, dict):
        add_entra_table(blocks, [("Value", entra_value(data))], caption("Policy"), table_numbers)
        return
    known = {"id", "displayName", "state", "createdDateTime", "modifiedDateTime", "templateId", "conditions",
             "grantControls", "sessionControls"}
    summary = [("Policy name", cell_value(data, "displayName")), ("State", ca_state(data)),
               ("Created", graph_date(data["createdDateTime"]) if "createdDateTime" in data else NOT_RETURNED),
               ("Last modified", graph_date(data["modifiedDateTime"]) if "modifiedDateTime" in data else NOT_RETURNED)]
    if data.get("templateId") is not None:
        summary.append(("Template ID", text(data["templateId"])))
    summary.append(("Policy ID", cell_value(data, "id")))
    summary += entra_rows({key: value for key, value in data.items() if key not in known and value is not None})
    add_entra_table(blocks, summary, caption("Policy"), table_numbers)

    def workbook(subsection):
        return workbook_filename("CA", (number or "").replace(".", "_"), subsection, name)

    conditions = data.get("conditions") if isinstance(data.get("conditions"), dict) else {}
    users, clients = conditions.get("users"), conditions.get("clientApplications")
    add_ca_heading(blocks, sub(1), "Users", depth)
    for inner, side, title in ((1, "include", "Included Users"), (2, "exclude", "Excluded Users")):
        add_ca_heading(blocks, child(1, inner), title, depth + 1)
        if "conditions" not in data or (users is None and clients is None and "users" not in conditions):
            statement(NOT_AVAILABLE)
            continue
        rows = assignment_rows(users, clients, side, names)
        items = assignment_items(users, clients, side, names)
        if len(items) > EXCEL_LIST_THRESHOLD:
            add_list_workbook(blocks, items, workbook("Users"), title, caption(title), table_numbers)
        elif rows:
            add_entra_table(blocks, rows, caption(title), table_numbers)
        else:
            statement("None" if side == "exclude" else "No users, groups or roles")

    applications = conditions.get("applications")
    add_ca_heading(blocks, sub(2), "Target Resources", depth)
    for inner, side, title in ((1, "include", "Include"), (2, "exclude", "Exclude")):
        add_ca_heading(blocks, child(2, inner), title, depth + 1)
        rows, items = [], []
        if isinstance(applications, dict):
            key = f"{side}Applications"
            if configured(applications.get(key)):
                rows.append(("Resources (cloud apps)", resolved_list("applications", applications[key], names)))
                items += list_items("Resources (cloud apps)", "applications", applications[key], names)
            if side == "include":
                if configured(applications.get("includeUserActions")):
                    rows.append(("User actions", "\n".join(USER_ACTIONS.get(item, text(item))
                                                           for item in applications["includeUserActions"])))
                if configured(applications.get("includeAuthenticationContextClassReferences")):
                    rows.append(("Authentication context",
                                 entra_value(applications["includeAuthenticationContextClassReferences"])))
                extra = {key: value for key, value in applications.items() if key not in {
                    "includeApplications", "excludeApplications", "includeUserActions",
                    "includeAuthenticationContextClassReferences", "applicationFilter"} and configured(value)}
                rows += entra_rows(extra)
            flt = applications.get("applicationFilter")
            if isinstance(flt, dict) and flt.get("mode") == side:
                rows.append(("Application filter rule", cell_value(flt, "rule")))
            items += row_items(rows[1:] if items else rows)
        if len(items) > EXCEL_LIST_THRESHOLD:
            add_list_workbook(blocks, items, workbook("Target_Resources"), title,
                              caption(f"Target resources – {title.lower()}"), table_numbers)
        elif rows:
            add_entra_table(blocks, rows, caption(f"Target resources – {title.lower()}"), table_numbers)
        elif applications is None and "applications" not in conditions:
            statement(NOT_AVAILABLE)
        else:
            statement("None")

    locations = conditions.get("locations")
    add_ca_heading(blocks, sub(3), "Network", depth)
    if isinstance(locations, dict) and any(configured(value) for value in locations.values()):
        rows = [(label, resolved_list("locations", locations[key], names))
                for key, label in (("includeLocations", "Include"), ("excludeLocations", "Exclude"))
                if configured(locations.get(key))]
        extra = entra_rows({key: value for key, value in locations.items()
                            if key not in {"includeLocations", "excludeLocations"} and configured(value)})
        items = [item for key, label in (("includeLocations", "Include"), ("excludeLocations", "Exclude"))
                 if configured(locations.get(key)) for item in list_items(label, "locations", locations[key], names)]
        if len(items) > EXCEL_LIST_THRESHOLD:
            add_list_workbook(blocks, items + row_items(extra), workbook("Network"), "Locations", caption("Network"),
                              table_numbers)
        else:
            add_entra_table(blocks, rows + extra, caption("Network"), table_numbers)
    else:
        statement(NOT_CONFIGURED)

    add_ca_heading(blocks, sub(4), "Conditions", depth)
    rows = []
    for key, label in (("userRiskLevels", "User risk"), ("signInRiskLevels", "Sign-in risk"),
                       ("insiderRiskLevels", "Insider risk"), ("servicePrincipalRiskLevels", "Service principal risk")):
        if configured(conditions.get(key)):
            rows.append((label, mapped_list(conditions[key], RISK_LEVELS)))
    platforms = conditions.get("platforms")
    if isinstance(platforms, dict):
        for key, label in (("includePlatforms", "Device platforms – include"), ("excludePlatforms", "Device platforms – exclude")):
            if configured(platforms.get(key)):
                rows.append((label, mapped_list(platforms[key], PLATFORMS)))
    client_types = conditions.get("clientAppTypes")
    if configured(client_types):
        rows.append(("Client apps", mapped_list(client_types, CLIENT_APP_TYPES)))
    devices = conditions.get("devices")
    if isinstance(devices, dict):
        flt = devices.get("deviceFilter")
        if isinstance(flt, dict):
            rows.append(("Filter for devices", f"{text(flt.get('mode', NOT_RETURNED)).capitalize()}: "
                                               f"{cell_value(flt, 'rule')}"))
        rows += entra_rows({key: value for key, value in devices.items() if key != "deviceFilter" and configured(value)},
                           "Devices – ")
    flows = conditions.get("authenticationFlows")
    if isinstance(flows, dict) and configured(flows.get("transferMethods")):
        transfer = flows["transferMethods"]
        rows.append(("Authentication flows", mapped_list(transfer.split(",") if isinstance(transfer, str) else transfer,
                                                         AUTHENTICATION_FLOWS)))
    handled = {"users", "clientApplications", "applications", "locations", "userRiskLevels", "signInRiskLevels",
               "insiderRiskLevels", "servicePrincipalRiskLevels", "platforms", "clientAppTypes", "devices",
               "authenticationFlows"}
    rows += entra_rows({key: value for key, value in conditions.items() if key not in handled and configured(value)})
    if rows and rows != [("Client apps", "All client apps")]:
        add_entra_table(blocks, rows, caption("Conditions"), table_numbers)
    else:
        statement(NOT_CONFIGURED, *rows)

    grant = data.get("grantControls")
    add_ca_heading(blocks, sub(5), "Grant Access", depth)
    if "grantControls" not in data:
        statement(NOT_AVAILABLE)
    elif not isinstance(grant, dict) or not grant:
        statement(NOT_CONFIGURED)
    else:
        controls = grant.get("builtInControls") if isinstance(grant.get("builtInControls"), list) else []
        rows = [("Access", "Block access" if "block" in controls else "Grant access")]
        granted = [GRANT_CONTROLS.get(item, text(item)) for item in controls if item != "block"]
        if granted:
            rows.append(("Controls", "\n".join(granted)))
        strength = grant.get("authenticationStrength")
        if isinstance(strength, dict):
            rows.append(("Require authentication strength", text(strength.get("displayName") or strength.get("id")
                                                                  or NOT_RETURNED)))
        for key, label in (("customAuthenticationFactors", "Custom controls"), ("termsOfUse", "Terms of use")):
            if configured(grant.get(key)):
                rows.append((label, entra_value(grant[key])))
        if "operator" in grant:
            rows.append(("For multiple controls", {"AND": "Require all the selected controls",
                                                   "OR": "Require one of the selected controls"}.get(
                                                       grant["operator"], entra_value(grant["operator"]))))
        rows += entra_rows({key: value for key, value in grant.items() if key not in {
            "builtInControls", "authenticationStrength", "customAuthenticationFactors", "termsOfUse", "operator"}
            and configured(value)})
        add_entra_table(blocks, rows, caption("Grant access"), table_numbers)

    session = data.get("sessionControls")
    rows = []
    if isinstance(session, dict):
        for key, value in session.items():
            # Unconfigured controls: null, resilience defaults left on, or a control whose isEnabled is false.
            if (value is None or value is False and key == "disableResilienceDefaults"
                    or isinstance(value, dict) and value.get("isEnabled") is False):
                continue
            label = {"applicationEnforcedRestrictions": "Use app enforced restrictions",
                     "cloudAppSecurity": "Use Conditional Access App Control", "signInFrequency": "Sign-in frequency",
                     "persistentBrowser": "Persistent browser session", "disableResilienceDefaults": "Disable resilience defaults",
                     "secureSignInSession": "Secure sign-in session"}.get(key, field_label(key))
            if key == "signInFrequency" and isinstance(value, dict):
                parts = ["Enabled" if value.get("isEnabled") is True else "Disabled" if value.get("isEnabled") is False
                         else NOT_RETURNED]
                if value.get("frequencyInterval") == "everyTime":
                    parts.append("Every time")
                elif value.get("value") is not None:
                    parts.append(f"{value.get('value')} {value.get('type') or ''}".strip())
                if value.get("authenticationType"):
                    parts.append("Applies to: " + {
                        "primaryAndSecondaryAuthentication": "Primary and secondary authentication",
                        "secondaryAuthentication": "Secondary authentication"}.get(
                            value["authenticationType"], text(value["authenticationType"])))
                rows.append((label, ", ".join(map(text, parts))))
            elif isinstance(value, dict) and set(value) == {"isEnabled"}:
                rows.append((label, entra_value(value["isEnabled"])))
            elif isinstance(value, dict):
                rows.append((label, "\n".join(f"{name}: {item}" for name, item in entra_rows(value)) or "None"))
            else:
                rows.append((label, entra_value(value)))
    # Session is always present, as in the reference: configured controls in a table, otherwise one statement.
    add_ca_heading(blocks, sub(6), "Session", depth)
    if "sessionControls" not in data:
        statement(NOT_AVAILABLE)
    elif rows:
        add_entra_table(blocks, rows, caption("Session"), table_numbers)
    else:
        statement(NOT_CONFIGURED)


def add_conditional_access(blocks, category, depth, table_numbers, names=None):
    names = names or {}
    prefix = category_number(blocks, category.heading or category.label)
    policies = data_rows(category)
    if policies:
        add_mini_heading(blocks, "Conditional Access Policy Inventory", depth)
        add_table(blocks, ReportTable(
            [(record_heading(data) or label or f"Policy {index}", ca_state(data),
              graph_date(data["createdDateTime"]) if isinstance(data, dict) and "createdDateTime" in data else NOT_RETURNED,
              graph_date(data["modifiedDateTime"]) if isinstance(data, dict) and "modifiedDateTime" in data else NOT_RETURNED,
              cell_value(data, "id"))
             for index, (label, data) in enumerate(policies, 1)],
            ("Policy Name", "State", "Created Date", "Last Modified", "Policy ID"),
            (34, 12, 17, 17, 20), "inventory", workbook=(CA_INVENTORY_WORKBOOK, "Policies"),
            workbook_widths=(60, 14, 22, 22, 40)),
            "Conditional Access policy inventory", table_numbers)
    for index, (label, data) in enumerate(policies, 1):
        name = record_heading(data) or label or f"Policy {index}"
        add_numbered_subsection(blocks, prefix, index, name, depth)
        start = len(blocks)
        add_policy_details(blocks, data, f"{prefix}.{index}" if prefix else None, depth, table_numbers, names, name)
        add_record_introduction(blocks, start, name)


def add_named_locations(blocks, category, depth, table_numbers, names=None):
    prefix = category_number(blocks, category.heading or category.label)
    kinds = {"#microsoft.graph.countryNamedLocation": "Countries (IP or GPS based)",
             "#microsoft.graph.ipNamedLocation": "IP ranges"}
    for index, (label, data) in enumerate(data_rows(category), 1):
        name = record_heading(data) or label or f"Location {index}"
        add_ca_heading(blocks, f"{prefix}.{index}" if prefix else None, name, depth)
        if not isinstance(data, dict):
            blocks.append(record_introduction(name))
            add_entra_table(blocks, [("Value", entra_value(data))], caption_title(category.label, name), table_numbers)
            continue
        start = len(blocks)
        rows = []
        if "@odata.type" in data:
            rows.append(("Location type", kinds.get(data["@odata.type"], text(data["@odata.type"]).rsplit(".", 1)[-1])))
        ranges = data.get("ipRanges")
        rest = {key: value for key, value in data.items() if key not in {"@odata.type", "ipRanges"}
                and not (key == "deletedDateTime" and value is None)}
        rows += [(label_, value) for label_, value in entra_rows(rest)
                 if not label_.startswith(("Created Date Time", "Modified Date Time"))]
        for key, title in (("createdDateTime", "Created"), ("modifiedDateTime", "Last modified")):
            if key in data:
                rows.append((title, graph_date(data[key])))
        add_entra_table(blocks, rows, caption_title(category.label, name, "Location properties"), table_numbers)
        if isinstance(ranges, list) and ranges:
            large = len(ranges) > EXCEL_LIST_THRESHOLD
            add_table(blocks, ReportTable(
                [(str(position), cell_value(item, "cidrAddress") if isinstance(item, dict) else entra_value(item))
                 for position, item in enumerate(ranges, 1)], ("No.", "IP range"), (15, 85), "configuration",
                workbook=(workbook_filename("Named_Location", f"{prefix or ''}_{index}".replace(".", "_"), name),
                          "IP Ranges") if large else None,
                summary=f"{len(ranges)} IP ranges." if large else "", workbook_widths=(10, 50) if large else ()),
                caption_title(category.label, name, "IP Ranges"), table_numbers)
        add_record_introduction(blocks, start, name)


def ttl_text(value):
    return duration_text(value, "seconds")


def dns_record_type(record):
    kind = record.get("recordType")
    if isinstance(kind, str) and kind:
        return kind.upper()
    return "Not applicable" if str(record.get("@odata.type", "")).endswith("UnavailableRecord") else NOT_RETURNED


def dns_value(record):
    """Clean record value: MX host and priority, TXT text, CNAME target, SRV target with port, priority and weight."""
    kind = str(record.get("recordType") or "").lower()
    handled = {"@odata.type", "id", "recordType", "label", "ttl", "isOptional", "supportedService"}
    if kind == "mx":
        handled |= {"mailExchange", "preference"}
        value = f"{entra_value(record.get('mailExchange'))}"
        if record.get("preference") is not None:
            value += f" (Priority {record['preference']})"
    elif kind == "txt":
        handled.add("text")
        value = cell_value(record, "text")
    elif kind == "cname":
        handled.add("canonicalName")
        value = cell_value(record, "canonicalName")
    elif kind == "srv":
        handled |= {"nameTarget", "port", "priority", "weight", "protocol", "service"}
        value = (f"{entra_value(record.get('nameTarget'))}: Port {entra_value(record.get('port'))}, "
                 f"Priority {entra_value(record.get('priority'))}, Weight {entra_value(record.get('weight'))}")
    elif "description" in record:
        handled.add("description")
        value = cell_value(record, "description")
    else:
        value = ""
    extra = [f"{label}: {item}" for label, item in entra_rows({key: item for key, item in record.items() if key not in handled})]
    return "\n".join(part for part in [value, *extra] if part) or NOT_RETURNED


def dns_status(record):
    if dns_record_type(record) == "Not applicable":
        return NOT_AVAILABLE
    return "Expected record (optional)" if record.get("isOptional") is True else "Expected record"


def add_domains(blocks, category, depth, table_numbers, names=None):
    prefix = category_number(blocks, category.heading or category.label)
    domains = data_rows(category)
    observations = [data for _, data in data_rows(category, supplementary=PUBLIC_DNS)]
    if domains:
        add_table(blocks, ReportTable(
            [(label or cell_value(data, "id"),
              ("Yes" if data.get("isDefault") is True else "No" if data.get("isDefault") is False
               else cell_value(data, "isDefault")) if isinstance(data, dict) else NOT_RETURNED,
              ("Verified" if data.get("isVerified") is True else "Unverified" if data.get("isVerified") is False
               else cell_value(data, "isVerified")) if isinstance(data, dict) else NOT_RETURNED)
             for label, data in domains],
            ("Domain Name", "Default", "Verification status"), (50, 20, 30), "inventory"), "Domain inventory", table_numbers)
    index = 0
    if any(isinstance(data, dict) and "Expected service DNS records" in data for _, data in domains):
        index += 1
        add_numbered_subsection(blocks, prefix, index, "DNS Records Status", depth)
        blocks.append(ReportParagraph("Below are the DNS records Microsoft 365 requires for each domain and service."))
        for label, data in domains:
            records = data.get("Expected service DNS records", None) if isinstance(data, dict) else None
            if not isinstance(data, dict) or "Expected service DNS records" not in data:
                blocks.append(emphasized(f"{text(label)}: the required DNS records are not available.", text(label),
                                         style="Normal"))
            elif isinstance(records, list) and records:
                blocks.append(emphasized(f"The DNS records required for {text(label)} are shown below.", text(label),
                                         style="Normal"))
                services = {}
                for record in records:
                    service = record.get("supportedService") if isinstance(record, dict) else None
                    # One table per service: Graph returns service names in mixed case.
                    key = service.lower() if isinstance(service, str) else service
                    services.setdefault(key, (service, []))[1].append(record)
                for service, items in services.values():
                    service_name = next((name for key, name in DNS_SERVICES.items()
                                         if isinstance(service, str) and key.lower() == service.lower()),
                                        text(service) if service else "Service not available")
                    add_table(blocks, ReportTable(
                        [(dns_record_type(record), dns_status(record), cell_value(record, "label"), dns_value(record),
                          ttl_text(record["ttl"]) if "ttl" in record else NOT_RETURNED)
                         if isinstance(record, dict) else (NOT_RETURNED,) * 3 + (entra_value(record), NOT_RETURNED)
                         for record in items],
                        ("Type", "Status", "Name", "Value", "TTL"), (10, 16, 26, 32, 16), "inventory"),
                        f"DNS Records Status – {label} – {service_name}", table_numbers)
            else:
                blocks.append(emphasized(f"{text(label)}: no DNS records are required.", text(label), style="Normal"))
    expected_mx = {}
    for label, data in domains:
        records = data.get("Expected service DNS records") if isinstance(data, dict) else None
        expected_mx[str(label).lower()] = {str(record["mailExchange"]).lower().rstrip(".") for record in records or ()
                                           if isinstance(record, dict) and str(record.get("recordType")).lower() == "mx"
                                           and record.get("mailExchange")} if isinstance(records, list) else None
    if not domains:
        return
    observation = observations[0] if observations and isinstance(observations[0], dict) else None
    entries = {str(entry.get("domain")).lower(): entry for entry in (observation or {}).get("domains", [])
               if isinstance(entry, dict)}
    for kind, title in (("mx", "MX Record Status"), ("dmarc", "DMARC Status")):
        index += 1
        add_numbered_subsection(blocks, prefix, index, title, depth)
        rows, unmatched = [], []
        for label, data in domains:
            domain = text(label)
            entry = entries.get(str(label).lower())
            if entry is None:
                # Every domain is listed; those not queried are Not checked, with the reason in place of a record.
                reason = dns_lookup_exclusion(data) or ("Public DNS lookup not enabled" if observation is None
                                                        else "Not included in the lookup")
                rows.append((domain, reason, NO_VALUE, "Not checked"))
                continue
            result = entry.get(kind) if isinstance(entry.get(kind), dict) else {}
            status = result.get("status")
            records = result.get("records") if isinstance(result.get("records"), list) else []
            if kind == "mx":
                expected = expected_mx.get(str(label).lower())
                published = [item for item in records if isinstance(item, dict)]
                if status in ("found", "null_mx"):
                    for item in published:
                        exchange = str(item.get("exchange") or "").lower().rstrip(".")
                        value = (exchange + (" (expected by Microsoft 365)" if expected and exchange in expected else "")
                                 if exchange else "Null MX (the domain accepts no email)")
                        rows.append((domain, value, text(item.get("priority")), "Published"))
                else:
                    outcome, reason = DNS_OUTCOMES["mx"].get(status, ("Lookup failed", NOT_RETURNED))
                    rows.append((domain, reason, NO_VALUE, outcome))
                # The expected Microsoft 365 MX is compared only where both are known; a lookup failure proves nothing.
                observed = {str(item.get("exchange") or "").lower().rstrip(".") for item in published}
                if expected and (status in ("found", "null_mx", "missing", "nxdomain")) and not expected <= observed:
                    unmatched.append(f"{domain} ({', '.join(sorted(expected - observed))})")
            elif status in ("found", "invalid", "multiple"):
                policy = dmarc_policy(records[0]) if status == "found" and len(records) == 1 else None
                rows.append((domain, "\n".join(text(item) for item in records),
                             policy or ("Not applied (multiple records)" if status == "multiple"
                                        else "Not valid" if status == "invalid" else NOT_AVAILABLE), "Published"))
            else:
                outcome, reason = DNS_OUTCOMES["dmarc"].get(status, ("Lookup failed", NOT_RETURNED))
                rows.append((domain, reason, NO_VALUE, outcome))
        headers, widths = ((("Domain", "Mail Exchange", "Priority", "Status"), (28, 44, 12, 16)) if kind == "mx"
                           else (("Domain", "DMARC Record", "Policy", "Status"), (24, 46, 14, 16)))
        add_table(blocks, ReportTable(rows, headers, widths, "inventory"), title, table_numbers)
        if unmatched:
            blocks.append(ReportParagraph("Expected Microsoft 365 MX record not observed in public DNS: "
                                          + "; ".join(unmatched) + "."))


def add_entra_content(blocks, category, depth, table_numbers, names=None):
    content = {
        "Tenant Overview and Properties": add_overview, "Security Defaults": add_properties_and_defaults,
        "Deleted Users": add_deleted_users, "Authentication Methods": add_authentication_methods,
        "Password Reset (SSPR)": add_password_reset, "Conditional Access Policies": add_conditional_access,
        "Named Locations": add_named_locations, "Domains and DNS Requirements": add_domains,
    }.get(category.key)
    if category.key == "Users":
        add_users(blocks, category.results, depth, table_numbers)
    elif content is not None:
        content(blocks, category, depth, table_numbers, names or {})
    else:
        add_category_results(blocks, category, depth, table_numbers, add_category_record)


def entra_service_section(client, captured, sections, overviews=None, *, source=None):
    categories = {}
    for category, label, result in sections:
        if (category == "Password Reset (SSPR)" and result.get("status") == "partial"
                and isinstance(result.get("data"), dict)
                and {ADMIN_SSPR, "Authentication methods policy"} <= result["data"].keys()):
            # Earlier frontends always report this category as partial; it is complete when both sources were read.
            result = {**result, "status": "captured"}
        categories.setdefault(category, []).append((label, result))
    users_workbook = build_users_workbook(categories["Users"]) if "Users" in categories else None
    names = entra_names(categories)
    return ServiceSection(
        service_id="entra", name="Microsoft Entra ID",
        add_content=lambda blocks, category, depth, table_numbers: add_entra_content(
            blocks, category, depth, table_numbers, names),
        embedded_workbooks=((*USERS_WORKBOOK, users_workbook),) if users_workbook else (),
        categories=[ReportCategory(
            key=label, label=label, results=results, heading=CATEGORY_HEADINGS.get(label),
            parent=CATEGORY_PARENTS.get(label),
            overview=(overviews or {}).get(label),
        ) for label, results in categories.items()],
        source=source or CollectionSource(
            name="Microsoft Graph v1.0", captured=captured, timestamp_label="Browser-reported collection start",
            description="Configuration was read from Microsoft Graph through the signed-in Client Tenant Connection.",
        ),
    )


def entra_method_notes(category):
    """Notes for authentication methods shown in the Entra admin center but not reported (unused since Appendix A
    was removed on 2026-12-16)."""
    returned = {str(method.get("id")).lower() for _, data in data_rows(category) if isinstance(data, dict)
                for method in (data.get("authenticationMethodConfigurations") or [])
                if isinstance(data.get("authenticationMethodConfigurations"), list) and isinstance(method, dict)}
    if not returned:
        return []
    missing = [METHOD_NAMES[identifier] for identifier in METHOD_ORDER if identifier.lower() not in returned]
    notes = []
    if missing:
        notes.append("Not returned by the authentication methods policy and not shown: " + ", ".join(missing) + ".")
    notes.append("Password has no configuration in the authentication methods policy and is not shown.")
    return notes


def entra_password_reset_notes(category):
    """Notes for the password reset settings that are not collected (unused since Appendix A was removed on
    2026-12-16)."""
    notes = ["Administrator password reset eligibility applies to administrator accounts only."]
    for _, data in data_rows(category):
        _, state = migration_state(data)
        normalized = (state or "").lower()
        if normalized == "migrationinprogress":
            notes.append("Authentication methods policy migration state: migration in progress. The methods listed "
                         "for password reset come from the authentication methods policy; methods enabled only in "
                         "the legacy password reset policy are not shown. An enabled method is offered for password "
                         "reset only to users within the password reset scope.")
        elif normalized == "migrationcomplete":
            notes.append("Authentication methods policy migration state: migration complete. An enabled method is "
                         "offered for password reset only to users within the password reset scope.")
        elif normalized == "premigration":
            notes.append("Authentication methods policy migration state: pre-migration. The methods used for "
                         "password reset come from the legacy password reset policy and are not shown.")
        else:
            notes.append("The authentication methods policy migration state was not collected, so the password "
                         "reset methods are not shown.")
    return notes


def report_client_name(client, verified_tenant_display_name=None):
    return (client or "").strip() or (verified_tenant_display_name or "").strip() or "the connected tenant"


# Shorter forms of service names that are also bold in that service's narrative (the full name wins where both occur).
SERVICE_NAME_PARTS = {"exchange": ("Exchange Online",), "defender": ("Microsoft Defender",),
                      "sharepoint": ("SharePoint", "OneDrive")}
UNAVAILABLE_SERVICE_INTRODUCTION = ("The {name} configuration was not available when this document was generated. "
                                    "The selected categories are shown as Not available.")


def unavailable_service_section(service_id, name, labels, heading=None):
    """A selected service whose configuration could not be obtained after every identity check passed (combined
    generation, owner decision D1): its own section, one client-facing sentence and each selected category shown as
    Not available. It is never shown as None, 0 or empty, and no AI overview is requested for it."""
    return ServiceSection(
        service_id, name,
        tuple(ReportCategory(label, label, (("", {"status": "unavailable"}),)) for label in dict.fromkeys(labels)),
        CollectionSource("Not available", "The service configuration could not be obtained."),
        introduction=UNAVAILABLE_SERVICE_INTRODUCTION.format(
            name="Microsoft Exchange Online" if service_id == "exchange" else name),
        heading=heading,
    )


def report_blocks(project, client, tenant, services: Sequence[ServiceSection],
                  overviews: Mapping[str, str] | None = None):
    """Report blocks for the selected services. `overviews` holds validated AI prose keyed by approved label
    (Executive Summary, Document Objective and service names); category prose comes from ReportCategory.overview.
    Missing prose falls back to the deterministic wording. Tenant facts are always deterministic."""
    overviews = overviews or {}
    client = report_client_name(client)
    included_services = [service for service in services if service.categories]

    blocks = []

    def prose(value, *, keep_with_next=None):
        blocks.append(emphasized(value, project, client, keep_with_next=keep_with_next))

    # Client-facing wording (2026-12-13): the purpose of the document for the client, without collection processes,
    # coverage notes or identifiers, and without claiming who implemented the configuration. Appendix A was removed
    # from every Microsoft 365 document (owner decision 2026-12-16): collection status, sources and coverage stay
    # internal (validated data, task metadata and sanitized logs) and never appear in the client document.
    add_numbered_heading(blocks, "Executive Summary", 1)
    prose(f"This Final Configuration document provides an overview of the Microsoft 365 environment for {client} as "
          f"part of {project}.")
    prose(overviews.get("Executive Summary") or EXECUTIVE_SUMMARY_FALLBACK)
    if included_services:
        prose("The following Microsoft 365 services are included in this document:", keep_with_next=True)
        for service in included_services:
            blocks.append(ReportParagraph(service.name, style="List Paragraph"))

    add_numbered_heading(blocks, "Document Objective", 2)
    prose(f"The objective of this document is to provide a reference for the Microsoft 365 configurations "
          f"implemented within {client}. " + (overviews.get("Document Objective") or DOCUMENT_OBJECTIVE_FALLBACK))

    table_numbers = count(1)

    def add_category(category, number, add_content, availability=None, report_availability=True, names=()):
        # `names`: the service's names, bold where the category's narrative mentions them.
        title = category.heading or category.label
        add_numbered_heading(blocks, title, *number)
        content_depth = max(4, len(number) + 1)
        if category.structural:
            add_content(blocks, category, content_depth, table_numbers)
            return
        if category.overview:
            blocks.append(emphasized(category.overview, *names))
        has_data = any("data" in result for _, result in category.results)
        if has_data:
            if category.introduction:
                blocks.append(emphasized(category.introduction, *names))
            elif category.overview and category.key in CATEGORY_SCOPE_NOTES:
                # The AI overview replaces the fixed "Below are..." sentence; only a scope qualifier remains.
                prose(CATEGORY_SCOPE_NOTES[category.key])
            elif category.key in CATEGORY_INTROS and not category.overview:
                blocks.append(emphasized(CATEGORY_INTROS[category.key].format(client=client), *names))
        add_content(blocks, category, content_depth, table_numbers)
        if report_availability:
            add_category_availability(blocks, category, has_data, availability)

    # The TOC goes to depth 4 whenever Microsoft Purview is selected (its policy headings are level 4). In a combined
    # document only Purview's level-4 headings are contents entries; other services keep their depth-3 contents.
    purview_contents = len(included_services) > 1 and any(
        service.service_id == "purview" for service in included_services)
    for service_number, service in enumerate(included_services, 3):
        service_start = len(blocks)
        add_numbered_heading(blocks, service.heading or service.name, service_number)
        name = "Microsoft Exchange Online" if service.service_id == "exchange" else service.name
        # Service names in the service's own narrative are bold, as named entities are in the Azure document.
        names = (name, service.name, *SERVICE_NAME_PARTS.get(service.service_id, ()), project, client)

        def service_prose(value):
            blocks.append(emphasized(value, *names))

        if overviews.get(service.name):
            service_prose(overviews[service.name])
        if service.introduction:
            service_prose(service.introduction)
        elif overviews.get(service.name):
            # The AI overview introduces the service; the fixed "Below are..." sentence would only repeat it.
            pass
        elif service.fallback_introduction:
            service_prose(service.fallback_introduction.format(client=client))
        elif any("data" in result for category in service.categories for _, result in category.results):
            service_prose(f"Below are the {name} configurations for {client}.")
        else:
            service_prose(f"Below is a summary of the {name} configuration information for {client}.")
        category_keys = {category.key for category in service.categories}
        children = {}
        for category in service.categories:
            parent = category.parent if category.parent in category_keys else None
            children.setdefault(parent, []).append(category)
        add_content = service.add_content or add_category_results

        def add_children(parent, number):
            for category in children.get(parent, ()):
                # Child categories follow numbered subsections that the parent's content added (for example,
                # Named Locations after the individual Conditional Access policies).
                child_number = (*number, next_subsection_number(blocks, number))
                add_category(category, child_number, add_content,
                             ENTRA_AVAILABILITY if service.service_id == "entra" else None,
                             service.category_availability, names)
                add_children(category.key, child_number)

        add_children(None, (service_number,))
        if purview_contents and service.service_id != "purview":
            for block in blocks[service_start:]:
                if isinstance(block, ReportParagraph) and block.level >= 4:
                    block.toc = False

    return blocks

# AI-generated overviews. One request per document, with approved labels only: the two document sections, the
# selected service names and their fixed category labels. No client or project name, tenant data, user
# information, identifiers or configuration values are sent. The response is untrusted prose: each value must be
# one short plain-text paragraph, or the deterministic wording is used instead. Tenant facts stay deterministic.
DOCUMENT_OVERVIEW_LABELS = ("Executive Summary", "Document Objective")
EXECUTIVE_SUMMARY_FALLBACK = ("It documents the relevant service configurations, policies and settings, providing a "
                              "reference for system administration, operational management and future configuration "
                              "reviews.")
DOCUMENT_OBJECTIVE_FALLBACK = ("This document supports ongoing administration, troubleshooting, maintenance and future "
                               "configuration changes.")
OVERVIEW_LIMITS = {"Executive Summary": 1100, "Document Objective": 900}
OVERVIEW_LIMIT = 900
OVERVIEW_MINIMUM = 40
OVERVIEW_TIMEOUT_SECONDS = 60
OVERVIEW_SYSTEM_PROMPT = (
    "You write concise, professional prose for a Microsoft 365 Final Configuration document prepared by Enfrasys "
    "Solutions. Return a JSON object whose keys are exactly the supplied labels, copied character for character. For "
    "\"Executive Summary\", write 2 to 3 sentences, from the client's perspective, on how this document describes the "
    "configurations, policies and settings of the Microsoft 365 services in the labels and serves as a reference for "
    "system administration, operational management and future configuration reviews. For \"Document Objective\", "
    "write 1 to 2 sentences on how the document supports ongoing administration, troubleshooting, maintenance and "
    "future configuration changes. Do not say who implemented or deployed the configurations, and do not mention "
    "coverage, limitations, exports or how the information was obtained. For every other label, which names a "
    "Microsoft 365 service or configuration area, write 2 to 3 sentences explaining its general purpose. Use plain "
    "text only, with no headings, lists, tables, links, Markdown, code, commands, DNS record names or symbols such as "
    "@, #, _ or *. Do not mention any organisation, tenant, user, identifier or setting value. Do not state what is or "
    "is not configured, enabled, collected or retrieved, and make no recommendations: avoid the words should, "
    "recommend, captured, retrieved, returned and collected. Do not explain how this document or its data was "
    "produced, gathered or checked, do not mention captured or returned records, coverage, selected operators or "
    "retrieval success or failure, "
    "and do not mention Microsoft Graph, APIs, PowerShell, cmdlets, scripts, collectors, JSON or "
    "data validation. Do not mention appendices, collection scope or methods, technical identifiers, permissions or "
    "the document generator. When describing device compliance (\"Device Compliance Policy\" or \"Microsoft "
    "Intune\"), explain that compliance policies evaluate devices against organizational requirements and that "
    "access decisions based on compliance depend on Conditional Access; do not claim that compliance policies alone "
    "limit access to compliant devices."
)
# Prose that could carry links, markup, identifiers, tenant claims, advice or implementation detail is rejected.
# Each rule has a fixed reason category so that sanitized diagnostics never need the rejected prose itself.
OVERVIEW_MARKUP = re.compile(r"https?:|www\.|[@#|`<>\[\]{}*_~\\]|\b[0-9a-f]{8}-[0-9a-f]{4}-", re.I)
# "Snapshot" and plain "validation" (for example domain validation) are ordinary words for a dated configuration
# record; data, schema and input validation, validators and the other implementation terms stay rejected.
OVERVIEW_IMPLEMENTATION = re.compile(
    r"\bgraph\b|\bapis?\b|\bjson\b|powershell|cmdlet|\bscripts?\b|collector|"
    r"\b(?:data|schema|input|response) validation\b|\bvalidator|"
    # Overviews describe the service, not the document: no appendix, collection method, identifier or permission talk.
    r"\bappendix\b|\bappendices\b|\bidentifiers?\b|\b(?:api|delegated|graph|application) permissions?\b|"
    r"\bdocument generator\b|\bcollection (?:scope|method|methodology|methods)\b", re.I)
OVERVIEW_RECOMMENDATION = re.compile(r"recommend", re.I)
OVERVIEW_ADVICE = re.compile(r"\bshould\b", re.I)
# A statement that something is (not) configured, enabled, captured and so on is a claim about the tenant, unless the
# clause is conditional ("When security defaults are enabled, ...").
OVERVIEW_STATE = re.compile(
    r"\b(?:is|are|was|were|has been|have been|been) (?:not |currently |already |now )?"
    r"(?:configured|enabled|disabled|captured|retrieved|collected)\b", re.I)
OVERVIEW_SOURCE_CLAIM = re.compile(
    r"\b(?:captured|retrieved|collected|configured|enabled|disabled) (?:from|in|for|on|within) (?:the|this|your) "
    r"(?:tenant|environment|organi[sz]ation|subscription)\b", re.I)
OVERVIEW_CONDITION = re.compile(r"\b(?:when|whenever|if|once|unless|until|whether|after|before)\b", re.I)
OVERVIEW_QUESTION = re.compile(r"\b(?:when|whenever|if|once|unless|until|whether|which|who|whom|what|how|where)\b",
                               re.I)
OVERVIEW_SENTENCE_END = re.compile(r"(?<!\be\.g)(?<!\bi\.e)[.!?](?:\s|$)", re.I)
OVERVIEW_REJECTION_REASONS = ("invalid_type", "invalid_characters", "length", "markup_or_link",
                              "implementation_detail", "advice", "tenant_claim", "sentence_structure",
                              "overstated_enforcement")
# Device compliance evaluates devices; access enforcement depends on Conditional Access. For these labels, a sentence
# about compliance that claims access enforcement without naming Conditional Access is rejected.
COMPLIANCE_OVERVIEW_LABELS = {"Device Compliance Policy", "Microsoft Intune"}
# Overviews are client-facing: collection and transport terms are rejected for every label (Intune first, all
# services since the 2026-12-13 shared wording correction).
COLLECTION_TERMS = re.compile(
    r"\bhttps?\b|\bstatus codes?\b|\bAPI\b|\bGraph\b|\bv1\.0\b|\bbeta\b|\bselected operator\b|"
    r"\breturned by the source\b|\bretriev\w*|\bcaptured\b|\bcollection (?:coverage|methodology|status)\b|"
    r"\bcoverage notes?\b|\bnil identifiers?\b|\bsource propert\w*|\bprojection\b|\binternal validation\b|"
    r"\b(?:validated|captured) records?\b", re.I)
# The shared Executive Summary and Document Objective describe the document's purpose for the client: collection,
# coverage, limitation and export talk, and claims about who implemented the configuration, are rejected.
DOCUMENT_COLLECTION_TERMS = re.compile(
    COLLECTION_TERMS.pattern + r"|\bcoverage\b|\bcollect\w*|\blimitations?\b|\bexport\w*|"
    r"\b(?:implemented|deployed|configured) by\b", re.I)
OVERVIEW_ENFORCEMENT = re.compile(
    r"\bonly (?:compliant|approved|secure|healthy|trusted|managed) devices\b|"
    r"\b(?:ensur|guarante|enforc|block|prevent|restrict|den(?:y|ies|ied)|limit)\w*\b[^.!?]*\baccess\b", re.I)


def overstated_enforcement(prose):
    """True when a sentence about compliance claims access enforcement without naming Conditional Access."""
    return any(re.search(r"complian", sentence, re.I) and OVERVIEW_ENFORCEMENT.search(sentence)
               and not re.search(r"conditional access", sentence, re.I)
               for sentence in re.split(r"(?<=[.!?])\s+", prose))


def unqualified(pattern, prose, qualifier):
    """True when a match is not inside a clause opened by a qualifying word such as "when" or "whether"."""
    for match in pattern.finditer(prose):
        clause = re.split(r"[.!?;,:]", prose[:match.start()])[-1]
        if not qualifier.search(clause):
            return True
    return False


def overview_check(value, limit=OVERVIEW_LIMIT):
    """(prose, None) for one validated plain-text paragraph of 1 to 4 sentences, otherwise (None, reason category)."""
    if not isinstance(value, str):
        return None, "invalid_type"
    prose = " ".join(value.split())
    if INVALID_XML.search(prose):
        return None, "invalid_characters"
    if not OVERVIEW_MINIMUM <= len(prose) <= limit:
        return None, "length"
    if OVERVIEW_MARKUP.search(prose):
        return None, "markup_or_link"
    if OVERVIEW_IMPLEMENTATION.search(prose):
        return None, "implementation_detail"
    if OVERVIEW_RECOMMENDATION.search(prose) or unqualified(OVERVIEW_ADVICE, prose, OVERVIEW_QUESTION):
        return None, "advice"
    if OVERVIEW_SOURCE_CLAIM.search(prose) or unqualified(OVERVIEW_STATE, prose, OVERVIEW_CONDITION):
        return None, "tenant_claim"
    if prose[-1] not in ".!?" or not 1 <= len(OVERVIEW_SENTENCE_END.findall(prose)) <= 4:
        return None, "sentence_structure"
    return prose, None


def overview_text(value, limit=OVERVIEW_LIMIT):
    """One validated plain-text paragraph of 1 to 4 sentences, or None."""
    return overview_check(value, limit)[0]


class Overviews(dict):
    """Accepted overviews by label, with sanitized diagnostics: counts, reason categories and a response state only."""

    llm_usage = None  # Token usage of the request by deployment (chat_request.usage_buckets), for model-specific pricing.

    def __init__(self, values=(), diagnostics=None):
        super().__init__(values)
        self.diagnostics = diagnostics or {}


def overview_diagnostics(state, labels, accepted=(), reasons=None, unexpected=0):
    reasons = {reason: count for reason, count in (reasons or {}).items() if count}
    requested = len(labels or ())
    rejected = sum(reasons.values())
    return {"state": state, "requested": requested, "accepted": len(accepted), "rejected": rejected,
            "missing": max(requested - len(accepted) - rejected, 0), "reasons": reasons, "unexpected": unexpected}


def label_key(label):
    return " ".join(label.replace("&", " and ").casefold().split()) if isinstance(label, str) else None


def parse_m365_overviews(payload, labels):
    choice = payload["choices"][0]
    if choice.get("finish_reason") != "stop":
        return Overviews(diagnostics=overview_diagnostics("truncated", labels))
    try:
        prose = json.loads(choice["message"]["content"])
    except (TypeError, ValueError):
        prose = None
    if not isinstance(prose, dict):
        return Overviews(diagnostics=overview_diagnostics("invalid_json", labels))
    # A returned key that differs from a requested label only in case, spacing or "&" is matched to that label.
    normalized = {}
    for key in prose:
        normalized.setdefault(label_key(key), []).append(key)
    used, accepted, reasons = set(), {}, dict.fromkeys(OVERVIEW_REJECTION_REASONS, 0)
    for label in labels:
        keys = [label] if label in prose else normalized.get(label_key(label), [])
        if len(keys) != 1 or keys[0] in used:
            continue
        used.add(keys[0])
        value, reason = overview_check(prose[keys[0]], OVERVIEW_LIMITS.get(label, OVERVIEW_LIMIT))
        if value and label in COMPLIANCE_OVERVIEW_LABELS and overstated_enforcement(value):
            value, reason = None, "overstated_enforcement"
        if value and COLLECTION_TERMS.search(value):
            value, reason = None, "implementation_detail"
        if value and label in DOCUMENT_OVERVIEW_LABELS and DOCUMENT_COLLECTION_TERMS.search(value):
            value, reason = None, "implementation_detail"
        if value:
            accepted[label] = value
        else:
            reasons[reason] += 1
    return Overviews(accepted, overview_diagnostics("ok", labels, accepted, reasons, len(set(prose) - used)))


def overview_request_body(effort, labels):
    """The overview request: the existing format unless WRITER_REASONING_EFFORT is set (see chat_request)."""
    messages = [{"role": "system", "content": OVERVIEW_SYSTEM_PROMPT},
                {"role": "user", "content": json.dumps(list(labels))}]
    return chat_body(WRITER_DEPLOYMENT, messages, max_tokens=min(3000, 300 + 110 * len(labels)), temperature=0.2,
                     effort=effort, response_format={"type": "json_object"})


def request_m365_overviews(labels):
    """Request overviews for approved labels in one call. Returns (Overviews, usage metrics, standard_rates).

    Usage reported by the provider is kept even when the prose cannot be used. standard_rates is True when the plain
    two-rate calculation can describe the response (no cached tokens). The usage by deployment is kept on the returned
    Overviews as llm_usage: entra_api.lock_entra_cost prices a deployment from model_pricing.json with it."""
    if not AGENT_OPENAI_ENDPOINT or not AGENT_OPENAI_KEY:
        return Overviews(diagnostics=overview_diagnostics("not_configured", labels)), None, False
    if not labels:
        return Overviews(diagnostics=overview_diagnostics("not_requested", labels)), None, False
    try:
        effort = reasoning_effort(WRITER_EFFORT_SETTING)
    except ReasoningSettingError:
        return Overviews(diagnostics=overview_diagnostics("invalid_setting", labels)), None, False
    endpoint = AGENT_OPENAI_ENDPOINT.split("/openai")[0].rstrip("/")
    try:
        response = requests.post(
            f"{endpoint}/openai/v1/chat/completions",
            headers={"api-key": AGENT_OPENAI_KEY},
            json=overview_request_body(effort, labels),
            timeout=OVERVIEW_TIMEOUT_SECONDS,
            allow_redirects=False,
        )
        if response.status_code != 200:
            print(f"[M365 AI] overview request failed: {error_summary(response)}")
            return Overviews(diagnostics=overview_diagnostics("http_error", labels)), None, False
        payload = response.json()
        if not isinstance(payload, dict):
            return Overviews(diagnostics=overview_diagnostics("invalid_response", labels)), None, False
    except requests.RequestException:
        return Overviews(diagnostics=overview_diagnostics("request_failed", labels)), None, False
    except ValueError:
        return Overviews(diagnostics=overview_diagnostics("invalid_response", labels)), None, False

    chat = chat_result(payload, effort)
    log_result("m365 overview", WRITER_DEPLOYMENT, effort, chat)
    usage = payload.get("usage")
    metrics = None
    standard_rates = False
    if isinstance(usage, dict):
        prompt, completion = usage.get("prompt_tokens"), usage.get("completion_tokens")
        if type(prompt) is int and type(completion) is int and prompt > 0 and completion >= 0:
            metrics = {"llm_tokens_prompt": prompt, "llm_tokens_completion": completion}
        breakdown = usage.get("prompt_tokens_details")
        # The existing calculator cannot represent separately billed cached tokens.
        standard_rates = breakdown is None or (
            isinstance(breakdown, dict) and breakdown.get("cached_tokens", 0) == 0
        )

    try:
        overviews = parse_m365_overviews(payload, labels)
    except Exception:
        # Response handling cannot discard usage already reported by the provider.
        overviews = Overviews(diagnostics=overview_diagnostics("invalid_response", labels))
    if not isinstance(overviews, Overviews):
        overviews = Overviews(overviews, overview_diagnostics("ok", labels, overviews))
    overviews.llm_usage = usage_buckets(WRITER_DEPLOYMENT, chat) or None
    return overviews, metrics, standard_rates
