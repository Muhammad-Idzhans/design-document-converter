"""Stage B combined Microsoft 365 generation (owner approval 2026-12-16): all seven services in one document,
categories across services, tenant, operator and capture-time binding, per-service and aggregate record limits,
partial collection failures, one AI overview request per service, the roadmap service order, no Appendix A and
Azure-style bold names. Offline only: no tenant, Cosmos DB, storage account, DNS or AI provider is contacted.
Documents are rendered in memory and never stored."""
import test_offline  # noqa: F401  (first: keeps tests offline)
import asyncio
import json
import os
import time
import unittest
from contextlib import contextmanager
from datetime import datetime, timezone
from io import BytesIO
from types import SimpleNamespace
from unittest.mock import patch
from uuid import UUID

from docx import Document
from fastapi import FastAPI, HTTPException

with patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                               "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import config  # noqa: F401
    import entra_api
    import m365_final_config_agents as agents
    import m365_final_config_docx as m365_docx
    import test_entra as harness  # in-memory metadata and blob fixtures only
    from test_purview import live_fixture as purview_body
    from test_sharepoint import live_responses as sharepoint_responses
    from test_teams import fixture as teams_responses

TENANT = "00000000-0000-0000-0000-000000000001"
OPERATOR = "00000000-0000-0000-0000-000000000002"
OTHER = "00000000-0000-0000-0000-000000000003"
POLICY = "00000000-0000-0000-0000-0000000000aa"
STAMP = datetime(2026, 12, 4, tzinfo=timezone.utc)
SECRET = "test-only-renderer-credential-value"
SERVICE_HEADINGS = ["Microsoft Entra ID", "Exchange Online", "Microsoft Defender (Email Security)",
                    "Microsoft Purview", "Microsoft Intune", "SharePoint & OneDrive", "Microsoft Teams"]
ENTRA = ["defaults", "policies"]
EXCHANGE = ["exchange:mail-flow"]
DEFENDER = ["defender:anti-spam", "defender:dkim"]
PURVIEW = ["purview:sensitivity-labels"]
INTUNE = ["intune:device-compliance"]
TEAMS = list(entra_api.TEAMS_CATEGORIES)
SHAREPOINT = list(entra_api.SHAREPOINT_CATEGORIES)
BUILD_TASK_DOCUMENT = entra_api.build_task_document  # The real one, before any test patches it.


def snapshot(rows=True, captured=STAMP, tenant=TENANT):
    return json.dumps({"tenant": tenant, "captured": captured.isoformat(), "rows": [
        {"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": True}}},
        {"category": "policies", "id": POLICY, "result": {"status": "captured", "data": {
            "id": POLICY, "displayName": "Require MFA for administrators", "state": "enabled"}}},
    ] if rows else []})


def reads(*, operator=OPERATOR, tenant=TENANT, captured=STAMP):
    """Synthetic verified reads, in the shape the authenticated proxy forwards, for every server-collected service."""
    stamp = captured.isoformat()
    return {
        "exchangeReads": {"tenant": tenant, "operatorId": operator, "transport": "ok", "organization": "ok",
                          "sources": {"Get-TransportConfig": {"capturedAt": stamp, "properties": {
                              "SmtpClientAuthenticationDisabled": True, "AllowLegacyTLSClients": False}},
                              "Get-OrganizationConfig": {"capturedAt": stamp, "properties": {
                                  "SendFromAliasEnabled": True}}}},
        "defenderReads": {"verifiedTenantId": tenant, "verifiedOperatorId": operator, "payload": {
            "serviceId": "defender", "results": [
                {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterPolicy", "capturedAt": stamp,
                 "status": "captured", "records": [{"id": "default", "Name": "Default", "IsDefault": True,
                                                     "BulkThreshold": 7, "RegionBlockList": []}]},
                {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterRule", "capturedAt": stamp,
                 "status": "empty", "records": []},
                {"categoryId": "defender:dkim", "command": "Get-DkimSigningConfig", "capturedAt": stamp,
                 "status": "empty", "records": []}]}},
        "purviewReads": {"verifiedTenantId": tenant, "verifiedOperatorId": operator,
                         "payload": purview_body({"purview:sensitivity-labels": "captured"})},
        "intuneReads": {"verifiedTenantId": tenant, "verifiedOperatorId": operator, "capturedAt": stamp,
                        "responses": {"/deviceManagement/deviceCompliancePolicies": {"value": []}}},
        "teamsReads": {"verifiedTenantId": tenant, "verifiedOperatorId": operator, "capturedAt": stamp,
                       "responses": teams_responses()},
        "sharePointReads": {"verifiedTenantId": tenant, "verifiedOperatorId": operator, "capturedAt": stamp,
                            "authentication": "on-behalf-of", "responses": sharepoint_responses()},
    }


def prepare(selected, *, payloads=None, entra_rows=True):
    payloads = payloads or reads()
    wire = {key: json.dumps(value) for key, value in payloads.items()}
    return entra_api.prepare_mixed_sharepoint_export(
        "Combined baseline", "Synthetic Client", json.dumps(selected), snapshot(entra_rows), None,
        wire["sharePointReads"], wire["teamsReads"], wire["intuneReads"], wire["purviewReads"],
        wire["defenderReads"], wire["exchangeReads"])


class OfflineStorage(unittest.TestCase):
    def setUp(self):
        self.metadata, self.blobs = harness.InMemoryMetadata(), harness.InMemoryBlobs()
        for item in (patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime")),
                     patch.multiple(agents, AGENT_OPENAI_ENDPOINT="", AGENT_OPENAI_KEY="")):
            item.start()
            self.addCleanup(item.stop)
        entra_api._tasks.clear()
        self.addCleanup(entra_api._tasks.clear)

    def render(self, render_args, labels, *, failures=(), **sections):
        task_id = "entra-" + "c" * 32
        self.metadata.create_item({"id": task_id, "taskId": task_id, "owner": "operator", "tenantId": TENANT,
                                   "documentType": entra_api.ENTRA_DOCUMENT_TYPE, "state": "pending", "ttl": -1,
                                   "environment": "production", "filename": "Combined baseline", "createdAt": STAMP.isoformat()})
        entra_api._tasks[task_id] = entra_api.EntraTask(
            "operator", time.monotonic() + 60, service_failures=entra_api.failure_summary(failures))
        entra_api.build_task_document(task_id, render_args, labels, (self.metadata, self.blobs), failures=failures,
                                      author="Synthetic Operator", **sections)
        self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
        return Document(BytesIO(self.blobs.files[entra_api.document_path(task_id)]))


def labels_for(render_args, sections):
    labels = tuple(label for label in entra_api.SECTIONS.values() if label in {row[0] for row in render_args[4]})
    exchange, defender, purview, intune, teams, sharepoint = sections
    if exchange:
        labels += tuple(entra_api.EXCHANGE_CATEGORIES[key][0] for key in dict.fromkeys(
            result.category_id for result in exchange.results))
    if defender:
        labels += tuple(label for key, label in zip(entra_api.LIVE_DEFENDER_COMMANDS,
                                                    entra_api.DEFENDER_OVERVIEW_LABELS)
                        if any(result.category_id == key for result in defender.results))
    if purview:
        labels += tuple(entra_api.PURVIEW_CATEGORIES[result.category_id][0] for result in purview.results)
    if intune:
        labels += tuple(entra_api.INTUNE_CATEGORIES[key] for key in dict.fromkeys(
            source.category for source in intune.sources))
    if teams:
        labels += tuple(entra_api.TEAMS_CATEGORIES[key] for key in dict.fromkeys(
            source.category for source in teams.sources))
    if sharepoint:
        labels += tuple(entra_api.SHAREPOINT_CATEGORIES[key] for key in dict.fromkeys(
            source.category for source in sharepoint.sources))
    return labels


def service_headings(document):
    return [p.text.split(" ", 1)[1] for p in document.paragraphs
            if p.style.name == "Heading 1" and p.text.split(" ", 1)[0].isdigit()][2:]


def bold_runs(document):
    return {run.text for p in document.paragraphs for run in p.runs if run.bold and not p.style.name.startswith(
        ("Heading", "TOC", "Body Heading", "Caption")) and run.text.strip()}


class AllSevenServices(OfflineStorage):
    ALL = ENTRA + EXCHANGE + DEFENDER + PURVIEW + INTUNE + SHAREPOINT + TEAMS

    def test_all_seven_services_render_one_document_in_roadmap_order(self):
        render_args, *sections = prepare(self.ALL)
        self.assertTrue(all(section is not None for section in sections))
        exchange, defender, purview, intune, teams, sharepoint = sections
        document = self.render(render_args, labels_for(render_args, sections), exchange=exchange, defender=defender,
                               purview=purview, intune=intune, teams=teams, sharepoint=sharepoint)
        self.assertEqual(service_headings(document), SERVICE_HEADINGS)
        numbers = [p.text.split(" ", 1)[0] for p in document.paragraphs
                   if p.style.name == "Heading 1" and p.text[:1].isdigit()]
        self.assertEqual(numbers, [str(number) for number in range(1, 10)])
        text = "\n".join(p.text for p in document.paragraphs)
        self.assertNotIn("Appendix", text)
        self.assertNotIn("Collection Coverage", text)
        self.assertNotIn("**", text)
        self.assertEqual(document.core_properties.title, "Microsoft 365 Final Configuration")
        # Contents: linked entries for every service, Purview selected so depth 4, none for workbook headings.
        toc = [p.text.split("\t")[0] for p in document.paragraphs if p.style.name.lower().startswith("toc ")]
        for heading in SERVICE_HEADINGS:
            self.assertTrue(any(entry.endswith(heading) for entry in toc), heading)
        self.assertFalse([entry for entry in toc if "Appendix" in entry or entry.startswith("Detailed ")])
        levels = [(int(p.style.name.split()[-1]), p.text.split("\t")[0]) for p in document.paragraphs
                  if p.style.name.lower().startswith("toc ")]
        # Depth 4 for Purview's policy headings only; other services keep depth-3 contents.
        purview = next(index for index, (_, entry) in enumerate(levels) if entry.endswith("Microsoft Purview"))
        following = next(index for index, (level, _) in enumerate(levels) if index > purview and level == 1)
        self.assertTrue(any(level == 4 for level, _ in levels[purview:following]))
        self.assertFalse([entry for index, (level, entry) in enumerate(levels)
                          if level == 4 and not purview < index < following])
        # Change Record: the verified author and version 1.0.
        self.assertEqual([cell.text for cell in document.tables[0].rows[1].cells][1:3], ["Synthetic Operator", "1.0"])
        # Azure-style bold names: service names in their narrative and named records in their lead-ins.
        bold = bold_runs(document)
        for name in ("Microsoft Entra ID", "Microsoft Teams", "Microsoft Intune", "Require MFA for administrators",
                     "Synthetic Chat Policy", "Synthetic Restricted Meetings", "Default"):
            self.assertIn(name, bold)
        self.assertIn("The following tables show the configuration of Synthetic Restricted Meetings.", text)
        self.assertFalse(any(run.bold for p in document.paragraphs if p.style.name in ("Body Text", "Normal")
                             for run in p.runs if len(run.text) > 120))

    def test_individual_categories_across_services(self):
        selected = ["defaults", "exchange:mail-flow", "purview:sensitivity-labels", "sharepoint:sharing",
                    "teams:messaging-policies"]
        payloads = reads()
        payloads["teamsReads"]["responses"] = {key: value for key, value in teams_responses().items()
                                               if key.startswith("teams:messaging-policies:")}
        payloads["sharePointReads"]["responses"] = {key: value for key, value in sharepoint_responses().items()
                                                    if key in {"Get-PnPTenant", "Get-PnPTenantSite"}}
        wire = {key: json.dumps(value) for key, value in payloads.items()}
        render_args, exchange, defender, purview, intune, teams, sharepoint = \
            entra_api.prepare_mixed_sharepoint_export(
                "Combined baseline", "Synthetic Client", json.dumps(selected), json.dumps({
                    "tenant": TENANT, "captured": STAMP.isoformat(), "rows": [
                        {"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": True}}}]}),
                None, wire["sharePointReads"], wire["teamsReads"], None, wire["purviewReads"], None,
                wire["exchangeReads"])
        self.assertEqual((defender, intune), (None, None))
        document = self.render(render_args, labels_for(render_args, (exchange, None, purview, None, teams,
                                                                     sharepoint)),
                               exchange=exchange, purview=purview, teams=teams, sharepoint=sharepoint)
        self.assertEqual(service_headings(document), ["Microsoft Entra ID", "Exchange Online", "Microsoft Purview",
                                                      "SharePoint & OneDrive", "Microsoft Teams"])
        headings = [p.text for p in document.paragraphs if p.style.name == "Heading 2"]
        self.assertTrue(any(text.endswith("Sharing Policies") for text in headings))
        self.assertFalse(any(text.endswith("Active Sites") for text in headings))

    def test_sharepoint_with_one_other_service_and_unchanged_sharepoint_only_path(self):
        payloads = reads()
        render_args, exchange, defender, purview, intune, teams, sharepoint = entra_api.prepare_mixed_sharepoint_export(
            "Combined baseline", "Synthetic Client", json.dumps(["defaults", "policies", *SHAREPOINT]), snapshot(),
            None, json.dumps(payloads["sharePointReads"]))
        self.assertEqual(len(render_args[4]), 2)
        self.assertEqual((exchange, defender, purview, intune, teams), (None,) * 5)
        self.assertEqual(sharepoint.verified_operator_id, UUID(OPERATOR))
        alone = entra_api.prepare_mixed_sharepoint_export(
            "Combined baseline", "Synthetic Client", json.dumps(SHAREPOINT), snapshot(rows=False), None,
            json.dumps(payloads["sharePointReads"]))
        direct = entra_api.prepare_sharepoint_export("Combined baseline", "Synthetic Client", json.dumps(SHAREPOINT),
                                                     snapshot(rows=False), None, json.dumps(payloads["sharePointReads"]))
        self.assertEqual(alone[-1], direct[1])
        self.assertEqual(alone[1:6], (None,) * 5)
        # Other reads without other selected categories are refused, as in the SharePoint-only export.
        with self.assertRaises(HTTPException) as caught:
            entra_api.prepare_mixed_sharepoint_export(
                "Combined baseline", "Synthetic Client", json.dumps(SHAREPOINT), snapshot(rows=False), None,
                json.dumps(payloads["sharePointReads"]), json.dumps(payloads["teamsReads"]))
        self.assertEqual(caught.exception.status_code, 400)


class IdentityBinding(unittest.TestCase):
    def test_operator_tenant_and_capture_time_must_match_across_every_service(self):
        cases = {
            "sharepoint operator": ("sharePointReads", "verifiedOperatorId", OTHER),
            "sharepoint tenant": ("sharePointReads", "verifiedTenantId", OTHER),
            "sharepoint capture": ("sharePointReads", "capturedAt", "2026-12-05T00:00:00+00:00"),
            "teams operator": ("teamsReads", "verifiedOperatorId", OTHER),
            "intune operator": ("intuneReads", "verifiedOperatorId", OTHER),
            "purview operator": ("purviewReads", "verifiedOperatorId", OTHER),
            "defender operator": ("defenderReads", "verifiedOperatorId", OTHER),
            "exchange operator": ("exchangeReads", "operatorId", OTHER),
            "exchange tenant": ("exchangeReads", "tenant", OTHER),
        }
        for name, (field, key, value) in cases.items():
            with self.subTest(case=name):
                payloads = reads()
                payloads[field][key] = value
                with self.assertRaises(HTTPException) as caught:
                    prepare(AllSevenServices.ALL, payloads=payloads)
                self.assertEqual(caught.exception.status_code, 400)

    def test_selection_and_reads_must_agree(self):
        payloads = reads()
        for selected in (AllSevenServices.ALL[:-1] + ["teams:unknown"], ENTRA + SHAREPOINT + ["sharepoint:unknown"],
                         ENTRA + ["sharepoint:active-sites"] * 2):
            with self.subTest(selected=selected[-1]), self.assertRaises(HTTPException) as caught:
                prepare(selected, payloads=payloads)
            self.assertEqual(caught.exception.status_code, 400)


class RecordLimits(unittest.TestCase):
    @staticmethod
    def sections(**counts):
        records = lambda count: tuple({} for _ in range(count))
        made = {}
        if "exchange" in counts:
            made["exchange"] = SimpleNamespace(results=[SimpleNamespace(records=records(counts["exchange"]))])
        if "teams" in counts:
            made["teams"] = SimpleNamespace(sources=[SimpleNamespace(records=records(counts["teams"]))])
        if "intune" in counts:
            made["intune"] = SimpleNamespace(sources=[SimpleNamespace(records=records(counts["intune"]))])
        if "purview" in counts:
            made["purview"] = SimpleNamespace(results=[SimpleNamespace(records=records(counts["purview"]),
                                                                       invalid_records=0)])
        return made

    def test_each_service_keeps_its_own_2000_record_limit(self):
        render_args = (None, None, TENANT, STAMP, [("Users", "", {})] * 2000, None)
        entra_api.enforce_record_limits(render_args, **self.sections(exchange=2000, teams=2000, intune=2000))
        for service, name in (("exchange", "Exchange Online"), ("teams", "Microsoft Teams"),
                              ("intune", "Microsoft Intune")):
            with self.subTest(service=service), self.assertRaises(HTTPException) as caught:
                entra_api.enforce_record_limits(render_args, **self.sections(**{service: 2001}))
            self.assertEqual(caught.exception.status_code, 413)
            self.assertIn(name, caught.exception.detail)

    def test_the_aggregate_safety_limit_is_explicit(self):
        render_args = (None, None, TENANT, STAMP, [("Users", "", {})] * 2000, None)
        entra_api.enforce_record_limits(render_args, **self.sections(exchange=2000, teams=2000, intune=2000,
                                                                     purview=2000))
        with self.assertRaises(HTTPException) as caught:
            entra_api.enforce_record_limits(render_args, **self.sections(exchange=2000, teams=2000, intune=2000,
                                                                         purview=2000), defender=SimpleNamespace(
                results=[SimpleNamespace(records=({},))]))
        self.assertEqual(caught.exception.status_code, 413)
        self.assertIn("combined limit of 10,000 records", caught.exception.detail)

    def test_workbook_limit_is_16_and_is_never_silently_exceeded(self):
        self.assertEqual(m365_docx.MAX_EMBEDDED_WORKBOOKS, 16)
        blocks = []
        for index in range(16):
            blocks += [agents.ReportTable([(str(row), "Value") for row in range(90)], ("Row", "Value"),
                                          kind="inventory"),
                       agents.ReportParagraph(f"Table {index + 1}. Synthetic inventory {index + 1}", style="Caption")]
        _, workbooks = m365_docx.prepare_embedded_tables(blocks)
        self.assertEqual(len(workbooks), 16)
        with self.assertRaisesRegex(ValueError, "embedded workbook limit"):
            m365_docx.prepare_embedded_tables(blocks, reserved=1)


class PartialFailures(OfflineStorage):
    def test_failures_are_parsed_strictly(self):
        good = json.dumps([{"service": "teams", "reason": "time_limit", "categories": ["teams:guest-access"]}])
        self.assertEqual(entra_api.parse_service_failures(good, set())[0].labels(), ["Guest Access"])
        for raw, verified in (
                (good, {"teams"}),
                (json.dumps([{"service": "teams", "reason": "identity_mismatch", "categories": ["teams:guest-access"]}]),
                 set()),
                # Only a service that never started because the collection budget expired is partial.
                (json.dumps([{"service": "teams", "reason": "timeout", "categories": ["teams:guest-access"]}]),
                 set()),
                (json.dumps([{"service": "teams", "reason": "worker_failed", "categories": ["teams:guest-access"]}]),
                 set()),
                (json.dumps([{"service": "teams", "reason": "time_limit", "categories": ["sharepoint:sharing"]}]), set()),
                (json.dumps([{"service": "entra", "reason": "time_limit", "categories": ["defaults"]}]), set()),
                (json.dumps([{"service": "teams", "reason": "time_limit", "categories": []}]), set()),
                (json.dumps([{"service": "teams", "reason": "time_limit", "categories": ["teams:guest-access"],
                              "message": "x"}]), set()),
                (json.dumps([]), set()), ("not json", set())):
            with self.subTest(raw=raw[:60], verified=verified), self.assertRaises((ValueError, TypeError)):
                entra_api.parse_service_failures(raw, verified)

    def test_sharepoint_browser_omission_requires_stage_c_and_cannot_claim_denial(self):
        item = {"service": "sharepoint", "reason": "authorization_unavailable", "categories": ["sharepoint:sharing"]}
        raw = json.dumps([item])
        failure = entra_api.parse_service_failures(raw, set(), stage_c=True)[0]
        self.assertEqual(failure.labels(), ["Sharing Policies"])
        self.assertEqual(entra_api.failure_summary((failure,))[0]["reason"], "authorization_unavailable")
        self.assertEqual(entra_api.safe_failures(entra_api.failure_summary((failure,)))[0]["reason"],
                         "authorization_unavailable")
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(raw, set())
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(raw, {"sharepoint"}, stage_c=True)
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(json.dumps([{**item, "reason": "permission_denied"}]), set(), stage_c=True)

    def test_intune_service_refusal_requires_stage_c_and_only_the_unavailable_reason(self):
        item = {"service": "intune", "reason": "authorization_unavailable", "categories": ["intune:device-compliance"]}
        raw = json.dumps([item])
        failure = entra_api.parse_service_failures(raw, set(), stage_c=True)[0]
        self.assertEqual(entra_api.safe_failures(entra_api.failure_summary((failure,))),
                         [{"service": "intune", "name": "Microsoft Intune", "reason": "authorization_unavailable"}])
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(raw, set())
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(raw, {"intune"}, stage_c=True)
        for reason in ("access_denied", "permission_denied", "retrieval_failed"):
            with self.subTest(reason=reason), self.assertRaises(ValueError):
                entra_api.parse_service_failures(json.dumps([{**item, "reason": reason}]), set(), stage_c=True)

    def test_teams_access_denial_requires_stage_c_and_only_that_reason(self):
        item = {"service": "teams", "reason": "access_denied", "categories": ["teams:meeting-policies"]}
        raw = json.dumps([item])
        failure = entra_api.parse_service_failures(raw, set(), stage_c=True)[0]
        self.assertEqual(failure.labels(), ["Meeting Policies"])
        self.assertEqual(entra_api.safe_failures(entra_api.failure_summary((failure,))),
                         [{"service": "teams", "name": "Microsoft Teams", "reason": "access_denied"}])
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(raw, set())
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(raw, {"teams"}, stage_c=True)
        for reason in ("authorization_unavailable", "permission_denied", "retrieval_failed"):
            with self.subTest(reason=reason), self.assertRaises(ValueError):
                entra_api.parse_service_failures(json.dumps([{**item, "reason": reason}]), set(), stage_c=True)
        # The one denial reason belongs to its own service: SharePoint cannot claim it, nor Teams the SharePoint reason.
        with self.assertRaises(ValueError):
            entra_api.parse_service_failures(json.dumps([{**item, "service": "sharepoint",
                                                          "categories": ["sharepoint:sharing"]}]), set(), stage_c=True)
        # A stored summary never carries a reason it was not saved with.
        self.assertEqual(entra_api.safe_failures([{"service": "teams", "reason": "<script>"}]),
                         [{"service": "teams", "name": "Microsoft Teams"}])

    def test_failed_service_keeps_its_section_marked_not_available(self):
        selected = ENTRA + EXCHANGE + INTUNE + SHAREPOINT
        payloads = reads()
        render_args, exchange, defender, purview, intune, teams, sharepoint = entra_api.prepare_mixed_sharepoint_export(
            "Combined baseline", "Synthetic Client", json.dumps(selected), snapshot(), None,
            json.dumps(payloads["sharePointReads"]), None, json.dumps(payloads["intuneReads"]), None, None,
            json.dumps(payloads["exchangeReads"]))
        failures = entra_api.parse_service_failures(json.dumps([
            {"service": "teams", "reason": "time_limit", "categories": ["teams:messaging-policies", "teams:guest-access"]},
            {"service": "defender", "reason": "time_limit", "categories": ["defender:dkim"]}]),
            {"exchange", "intune", "sharepoint"})
        document = self.render(render_args, labels_for(render_args, (exchange, None, None, intune, None, sharepoint)),
                               failures=failures, exchange=exchange, intune=intune, sharepoint=sharepoint)
        self.assertEqual(service_headings(document), SERVICE_HEADINGS[:3] + SERVICE_HEADINGS[4:])
        text = "\n".join(p.text for p in document.paragraphs)
        self.assertIn("The Microsoft Teams configuration was not available when this document was generated. "
                      "The selected categories are shown as Not available.", text)
        self.assertIn("The Microsoft Defender for Office 365 configuration was not available", text)
        # The failure reason classes stay internal: only the plain client-facing sentence appears.
        # The body headings (the last occurrences; the first are contents entries).
        failed_sections = text[text.rindex("8 Microsoft Teams"):] + text[text.rindex("5 Microsoft Defender"):
                                                                          text.rindex("6 Microsoft Intune")]
        for term in ("timeout", "time limit", "worker", "collect", "Appendix"):
            self.assertNotIn(term, failed_sections.lower() if term.islower() else failed_sections)
        # Each selected category of a failed service is a heading followed by its own Status | Not available table.
        blocks = agents.report_blocks("Combined baseline", "Synthetic Client", TENANT, [
            agents.unavailable_service_section(failure.service, failure.name, failure.labels())
            for failure in failures])
        for label in ("Messaging Policies", "Guest Access", "DKIM Configuration"):
            index = next(i for i, block in enumerate(blocks) if isinstance(block, agents.ReportParagraph)
                         and block.level == 2 and block.value.endswith(" " + label))
            self.assertEqual((blocks[index + 1].kind, blocks[index + 1].headers), ("status", ("Status", "Not available")))
        record = next(iter(self.metadata.items.values()))
        result = entra_api.history_result(record | {"serviceFailures": entra_api.failure_summary(failures)})
        self.assertEqual(result["completeness"], "partial")
        self.assertEqual(result["service_failures"], [{"service": "teams", "name": "Microsoft Teams"},
                                                      {"service": "defender",
                                                       "name": "Microsoft Defender for Office 365"}])
        self.assertEqual(entra_api.task_result(entra_api.EntraTask("operator", 0, service_failures=[
            {"service": "teams", "name": "Microsoft Teams"}]))["completeness"], "partial")
        self.assertEqual(entra_api.history_result({"state": "saved", "serviceFailures": [
            {"service": "unknown", "name": "<script>"}]})["service_failures"], [])


class GenerateEndpoint(unittest.TestCase):
    """The FastAPI endpoint with the authenticated proxy's headers and the in-memory task metadata."""

    def setUp(self):
        self.app = FastAPI()
        self.app.include_router(entra_api.router)
        self.metadata, self.blobs = harness.InMemoryMetadata(), harness.InMemoryBlobs()
        for item in (patch.dict("os.environ", {"ENTRA_RENDER_SECRET": SECRET}),
                     patch("entra_api.entra_storage", return_value=(self.metadata, self.blobs)),
                     patch("entra_api.build_task_document"),
                     patch.object(entra_api, "os", OperatingSystem("nt"))):  # Never rename the real os.
            item.start()
            self.addCleanup(item.stop)
        entra_api._tasks.clear()
        self.addCleanup(entra_api._tasks.clear)

    def post(self, form, headers, owner="operator"):
        boundary = "combined-test-multipart"
        body = ("".join(f'--{boundary}\r\nContent-Disposition: form-data; name="{name}"\r\n\r\n{value}\r\n'
                        for name, value in form.items()) + f"--{boundary}--\r\n").encode()
        sent = []

        async def receive():
            return {"type": "http.request", "body": body, "more_body": False}

        async def send(message):
            sent.append(message)

        asyncio.run(self.app({"type": "http", "http_version": "1.1", "method": "POST", "scheme": "http",
                              "path": "/api/m365/entra/generate", "root_path": "", "query_string": b"",
                              "headers": [(b"content-type", f"multipart/form-data; boundary={boundary}".encode()),
                                          (b"authorization", f"Bearer {SECRET}".encode()),
                                          (b"x-entra-owner", owner.encode()),
                                          *((name.encode(), value.encode()) for name, value in (
                                              headers.items() if isinstance(headers, dict)
                                              else ((name, "1") for name in headers)))]}, receive, send))
        return sent[0]["status"], json.loads(sent[-1]["body"] or b"{}")

    def read_task(self, path="", binding=None, owner="operator", query=b"", method="GET", shared=False):
        sent = []

        async def receive():
            return {"type": "http.request", "body": b"", "more_body": False}

        async def send(message):
            sent.append(message)

        headers = [(b"authorization", f"Bearer {SECRET}".encode()), (b"x-entra-owner", owner.encode())]
        if binding is not None:
            headers.append((b"x-m365-verified-binding", json.dumps(binding).encode()))
        if shared:
            headers.append((b"x-shared-history", b"1"))
        asyncio.run(self.app({"type": "http", "http_version": "1.1", "method": method, "scheme": "http",
                              "path": f"/api/m365/entra/tasks{path}", "root_path": "", "query_string": query,
                              "headers": headers}, receive, send))
        return sent[0]["status"], sent[-1]["body"]

    def form(self, selected, rows=True, **extra):
        return {"projectTitle": "Combined baseline", "clientName": "Synthetic Client",
                "selected": json.dumps(selected), "snapshot": snapshot(rows), **extra}

    def test_all_seven_services_are_accepted_with_sharepoint(self):
        payloads = {key: json.dumps(value) for key, value in reads().items()}
        status, body = self.post(self.form(AllSevenServices.ALL, **payloads), [
            "x-m365-verified-exchange", "x-m365-verified-defender", "x-m365-verified-purview",
            "x-m365-verified-intune", "x-m365-verified-teams", "x-m365-verified-sharepoint"])
        self.assertEqual(status, 202, body)
        call = entra_api.build_task_document.call_args
        self.assertTrue(all(call.kwargs[name] is not None for name in
                            ("exchange", "defender", "purview", "intune", "teams", "sharepoint")))
        self.assertEqual(call.kwargs["failures"], ())
        record = next(iter(self.metadata.items.values()))
        self.assertEqual((record["completeness"], record["serviceFailures"]), ("complete", []))

    def test_snapshot_collects_all_seven_and_stores_actual_authorized_scope(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        payloads = {key: json.dumps(value) for key, value in reads().items()}
        headers = {"x-m365-verified-binding": json.dumps(binding), **dict.fromkeys((
            "x-m365-verified-exchange", "x-m365-verified-defender", "x-m365-verified-purview",
            "x-m365-verified-intune", "x-m365-verified-teams", "x-m365-verified-sharepoint"), "1")}
        status, body = self.post(self.form(AllSevenServices.ALL, **payloads), headers)
        self.assertEqual(status, 202, body)
        record = self.metadata.items[(body["task_id"], body["task_id"])]
        provenance = record["snapshotAuthorization"]
        self.assertEqual({key: provenance[key] for key in ("tenant", "operator")}, binding)
        self.assertEqual(provenance["owner"], "operator")
        self.assertEqual(provenance["collectedAt"], STAMP.isoformat())
        self.assertEqual({entry["category"] for entry in provenance["scope"]}, set(AllSevenServices.ALL))
        self.assertTrue(any(entry["recordCount"] > 0 and entry.get("recordsDigest") for entry in provenance["scope"]))
        self.assertNotIn("Require MFA for administrators", json.dumps(provenance))
        self.assertNotIn(b"snapshotAuthorization", self.read_task("/" + body["task_id"], binding)[1])

    def test_saved_snapshot_requires_current_binding_and_never_requires_resource_reauthorization(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        headers = {"x-m365-verified-binding": json.dumps(binding)}
        status, result = self.post(self.form(ENTRA), headers)
        self.assertEqual(status, 202, result)
        task = result["task_id"]
        path = "/" + task
        self.assertEqual(self.read_task(path, binding)[0], 200)  # Pending task uses the same binding.
        self.assertEqual(self.read_task(path)[0], 404)
        self.assertEqual(self.read_task(path, binding, owner="another-user")[0], 404)
        self.assertEqual(self.read_task(path, {**binding, "tenant": OTHER})[0], 404)
        self.assertEqual(self.read_task(path, {**binding, "operator": OTHER})[0], 404)
        entra_api._tasks.clear()
        self.metadata.items[(task, task)]["state"] = "saved"
        self.blobs.files[entra_api.document_path(task)] = b"existing document"
        self.assertEqual(self.read_task(path, binding, query=b"document=true"), (200, b"existing document"))
        self.assertEqual(self.read_task(path, query=b"document=true")[0], 404)
        self.assertEqual(self.read_task(path, binding, owner="another-user", query=b"document=true")[0], 404)
        self.assertEqual(self.read_task(path, {**binding, "operator": OTHER}, method="DELETE")[0], 404)
        self.assertEqual(self.read_task(path, binding, method="POST")[0], 200)
        self.assertEqual([row["id"] for row in json.loads(self.read_task(binding=binding)[1])["data"]], [task])

    def test_legacy_records_require_trusted_operator_provenance(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        legacy = "entra-" + "f" * 32
        trusted = "entra-" + "e" * 32
        for task, evidence in ((legacy, {}), (trusted, {"verifiedScope": {
            "version": 1, **binding, "resources": [{"category": "defaults"}],
        }})):
            self.metadata.create_item({"id": task, "taskId": task, "owner": "operator", "tenantId": TENANT,
                                       "documentType": entra_api.ENTRA_DOCUMENT_TYPE, "state": "saved",
                                       "environment": "production", **evidence})
        self.assertEqual(self.read_task("/" + trusted, binding)[0], 200)
        self.assertEqual(self.read_task("/" + trusted)[0], 404)
        self.assertEqual(self.read_task("/" + legacy, binding)[0], 404)
        self.assertEqual(self.read_task("/" + legacy)[0], 200)  # Stage B retains access to its own records.
        self.assertEqual([row["id"] for row in json.loads(self.read_task(binding=binding)[1])["data"]], [trusted])

    def test_stage_c_refuses_a_wrong_workload_identity_or_reports_with_only_denials(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        headers = {"x-m365-verified-binding": json.dumps(binding), "x-m365-verified-exchange": "1"}
        result = reads(operator=OTHER)["exchangeReads"]
        self.assertEqual(self.post(self.form(ENTRA + EXCHANGE, exchangeReads=json.dumps(result)), headers)[0], 403)
        payload = json.loads(snapshot(rows=False))
        payload["rows"] = [{"category": "defaults", "result": {"status": "permission_denied"}}]
        form = self.form(["defaults"], snapshot=json.dumps(payload))
        self.assertEqual(self.post(form, {"x-m365-verified-binding": json.dumps(binding)})[0], 403)
        self.assertEqual(self.post(form, {"x-m365-verified-scope": "{}"})[0], 403)
        self.assertFalse(self.metadata.items)

    def test_snapshot_with_a_partially_allowed_selection_preserves_permission_denial(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        payload = json.loads(snapshot())
        payload["rows"][1] = {"category": "policies", "result": {"status": "permission_denied"}}
        status, result = self.post(self.form(ENTRA, snapshot=json.dumps(payload)),
                                   {"x-m365-verified-binding": json.dumps(binding)})
        self.assertEqual(status, 202, result)
        record = self.metadata.items[(result["task_id"], result["task_id"])]
        scope = record["snapshotAuthorization"]["scope"]
        self.assertEqual([item["status"] for item in scope], ["captured", "permission_denied"])
        self.assertEqual(record["completeness"], "partial")
        public = json.loads(self.read_task("/" + result["task_id"], binding)[1])
        self.assertEqual(public["completeness"], "partial")
        self.assertEqual(public["excluded_categories"], ["Conditional Access Policies"])

    def test_snapshot_keeps_accepted_optional_gaps_and_successful_empty_results_out_of_exclusions(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        payload = json.loads(snapshot())
        payload["rows"][1] = {"category": "sspr", "result": {"status": "partial",
                             "data": {"Administrators can use SSPR": False}}}
        payload["rows"].append({"category": "deleted", "result": {"status": "empty"}})
        status, result = self.post(self.form(["defaults", "sspr", "deleted"], snapshot=json.dumps(payload)),
                                   {"x-m365-verified-binding": json.dumps(binding)})
        self.assertEqual(status, 202, result)
        record = self.metadata.items[(result["task_id"], result["task_id"])]
        self.assertEqual(record["completeness"], "limited")
        public = json.loads(self.read_task("/" + result["task_id"], binding)[1])
        self.assertEqual(public["completeness"], "limited")
        self.assertEqual(public["excluded_categories"], [])
        self.assertEqual({item["status"] for item in record["snapshotAuthorization"]["scope"]},
                         {"captured", "partial", "empty"})

    def test_coverage_details_remain_available_when_one_source_for_a_category_succeeds(self):
        record = {"state": "saved", "completeness": "limited", "snapshotAuthorization": {"scope": [
            {"category": "teams:external-access", "status": "empty", "recordCount": 0},
            {"category": "teams:external-access", "status": "permission_denied", "recordCount": 0},
            {"category": "teams:meeting-policies", "status": "retrieval_failed", "recordCount": 0},
        ]}}
        result = entra_api.history_result(record)
        self.assertEqual(result["completeness"], "partial")
        self.assertEqual(result["excluded_categories"], ["Meeting Policies"])

    def test_stage_c_sharepoint_omission_is_saved_without_sharepoint_configuration_scope(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        form = self.form(ENTRA, serviceFailures=json.dumps([
            {"service": "sharepoint", "reason": "authorization_unavailable", "categories": SHAREPOINT},
        ]))
        flags = {"x-m365-service-failures": "1"}
        self.assertEqual(self.post(form, flags)[0], 400)
        status, result = self.post(form, {**flags, "x-m365-verified-binding": json.dumps(binding)})
        self.assertEqual(status, 202)
        record = self.metadata.items[(result["task_id"], result["task_id"])]
        self.assertTrue(record["snapshotAuthorization"]["scope"])
        self.assertFalse(any(item["category"].startswith("sharepoint:") for item in record["snapshotAuthorization"]["scope"]))
        public = json.loads(self.read_task("/" + result["task_id"], binding)[1])
        self.assertEqual(public["completeness"], "partial")
        self.assertEqual(public["service_failures"], [
            {"service": "sharepoint", "name": "SharePoint & OneDrive", "reason": "authorization_unavailable"},
        ])

    def test_stage_c_teams_access_denial_is_saved_without_teams_configuration_scope(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        form = self.form(ENTRA, serviceFailures=json.dumps([
            {"service": "teams", "reason": "access_denied", "categories": TEAMS},
        ]))
        flags = {"x-m365-service-failures": "1"}
        self.assertEqual(self.post(form, flags)[0], 400)
        status, result = self.post(form, {**flags, "x-m365-verified-binding": json.dumps(binding)})
        self.assertEqual(status, 202)
        record = self.metadata.items[(result["task_id"], result["task_id"])]
        self.assertTrue(record["snapshotAuthorization"]["scope"])
        self.assertFalse(any(item["category"].startswith("teams:") for item in record["snapshotAuthorization"]["scope"]))
        public = json.loads(self.read_task("/" + result["task_id"], binding)[1])
        self.assertEqual(public["completeness"], "partial")
        self.assertEqual(public["service_failures"], [
            {"service": "teams", "name": "Microsoft Teams", "reason": "access_denied"},
        ])

    def test_stage_c_refused_exchange_defender_and_purview_sessions_are_saved_as_unavailable_categories(self):
        """A refused Exchange Online or Security & Compliance connection is sent as per-category refusals with empty
        sources. The document keeps every other service and marks only those categories as not available."""
        binding = {"tenant": TENANT, "operator": OPERATOR}
        stamp = STAMP.isoformat()
        denied = "permission_denied"
        groups = ["Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup"]
        exchange = {"tenant": TENANT, "operatorId": OPERATOR, "transport": denied, "organization": denied,
                    "mailboxes": denied, "groups": {command: denied for command in groups}, "alertPolicies": denied,
                    "sources": {
                        **{command: {"capturedAt": stamp, "properties": None}
                           for command in ("Get-TransportConfig", "Get-OrganizationConfig")},
                        "Get-EXOMailbox": {"capturedAt": stamp, "records": []},
                        **{command: {"capturedAt": stamp, "records": []} for command in groups},
                        "Get-ProtectionAlert": {"capturedAt": stamp, "records": [], "policiesRead": 0,
                                                "excluded": {"otherCategory": 0, "disabled": 0, "unclassified": 0}}}}
        defender = {"verifiedTenantId": TENANT, "verifiedOperatorId": OPERATOR, "payload": {
            "serviceId": "defender", "results": [
                {"categoryId": category, "command": command, "capturedAt": stamp, "status": status, "records": []}
                for category, command, status in (
                    ("defender:anti-spam", "Get-HostedContentFilterPolicy", denied),
                    ("defender:anti-spam", "Get-HostedContentFilterRule", denied),
                    ("defender:dkim", "Get-DkimSigningConfig", "retrieval_failed"))]}}
        purview = {"verifiedTenantId": TENANT, "verifiedOperatorId": OPERATOR,
                   "payload": purview_body({"purview:sensitivity-labels": denied})}
        selected = ENTRA + ["exchange:mail-flow", "exchange:mailboxes", "exchange:groups", "exchange:alert-policies"] \
            + DEFENDER + PURVIEW
        form = self.form(selected, exchangeReads=json.dumps(exchange), defenderReads=json.dumps(defender),
                         purviewReads=json.dumps(purview))
        status, result = self.post(form, {"x-m365-verified-binding": json.dumps(binding), "x-m365-verified-exchange": "1",
                                          "x-m365-verified-defender": "1", "x-m365-verified-purview": "1"})
        self.assertEqual(status, 202, result)
        public = json.loads(self.read_task("/" + result["task_id"], binding)[1])
        self.assertEqual(public["completeness"], "partial")
        self.assertEqual(public["service_failures"], [])
        for label in ("Mail Flow Settings", "All Mailboxes", "Groups", "Alert Policies", "Inbound Anti-Spam",
                      "DKIM Configuration", "Sensitivity Labels"):
            self.assertIn(label, public["excluded_categories"])
        # The whole refused services are still in the document: nothing is dropped and nothing is invented.
        call = entra_api.build_task_document.call_args
        self.assertTrue(all(call.kwargs[name] is not None for name in ("exchange", "defender", "purview")))

    def test_partial_generation_is_recorded_and_failed_services_alone_never_render(self):
        failures = json.dumps([{"service": "teams", "reason": "time_limit", "categories": TEAMS}])
        payloads = {key: json.dumps(value) for key, value in reads().items()}
        status, body = self.post(self.form(ENTRA + SHAREPOINT, sharePointReads=payloads["sharePointReads"],
                                           serviceFailures=failures),
                                 ["x-m365-verified-sharepoint", "x-m365-service-failures"])
        self.assertEqual(status, 202, body)
        self.assertEqual(entra_api.build_task_document.call_args.kwargs["failures"][0].service, "teams")
        record = next(iter(self.metadata.items.values()))
        self.assertEqual(record["serviceFailures"], [{"service": "teams", "name": "Microsoft Teams"}])
        self.assertEqual(record["completeness"], "partial")
        entra_api.build_task_document.reset_mock()
        # Nothing collected at all: no document. The empty selection is refused by the snapshot check first...
        status, body = self.post(self.form([], rows=False, serviceFailures=failures), ["x-m365-service-failures"])
        self.assertEqual((status, body["detail"]), (400, "The Entra configuration snapshot or selection is invalid."))
        entra_api.build_task_document.assert_not_called()
        # ...and the guard refuses failed services alone even when an empty snapshot is accepted.
        with patch.object(entra_api, "prepare_snapshot", return_value=("P", "C", TENANT, STAMP, (), None)):
            status, body = self.post(self.form(ENTRA, serviceFailures=failures), ["x-m365-service-failures"])
        self.assertEqual((status, body["detail"]), (400, "No selected Microsoft 365 service could be collected."))
        entra_api.build_task_document.assert_not_called()
        self.assertEqual(len(self.metadata.items), 1)
        # A collected service can never also be reported as failed.
        status, _ = self.post(self.form(SHAREPOINT, rows=False, sharePointReads=payloads["sharePointReads"],
                                        serviceFailures=json.dumps([{"service": "sharepoint", "reason": "time_limit",
                                                                     "categories": ["sharepoint:sharing"]}])),
                              ["x-m365-verified-sharepoint", "x-m365-service-failures"])
        self.assertEqual(status, 400)
        entra_api.build_task_document.assert_not_called()


class OperatingSystem:
    """``os`` as entra_api sees it, under another platform name. The process-wide module is untouched."""

    def __init__(self, name):
        self.name = name

    def __getattr__(self, attribute):
        return getattr(os, attribute)


class RendererRuntime(unittest.TestCase):
    """ENTRA_ALLOW_LINUX_RENDERING: Windows needs no setting, another system refuses Intune, Teams and SharePoint
    data unless it is exactly "1", and enabling it changes no other check. Linux is simulated."""

    SETTING = "ENTRA_ALLOW_LINUX_RENDERING"
    VERIFIED = tuple(f"x-m365-verified-{service}" for service in
                     ("exchange", "defender", "purview", "intune", "teams", "sharepoint"))
    post = GenerateEndpoint.post
    read_task = GenerateEndpoint.read_task
    form = GenerateEndpoint.form

    def setUp(self):
        GenerateEndpoint.setUp(self)

    @contextmanager
    def runtime(self, name, setting=None):
        with patch.dict("os.environ"), patch.object(entra_api, "os", OperatingSystem(name)):
            os.environ.pop(self.SETTING, None)
            if setting is not None:
                os.environ[self.SETTING] = setting
            yield

    def wire(self):
        return {key: json.dumps(value) for key, value in reads().items()}

    def requests(self):
        """Each of the seven services on its own, then all of them together."""
        wire = self.wire()
        cases = [("entra", self.form(ENTRA), [])]
        for service, selected, field in (
                ("exchange", EXCHANGE, "exchangeReads"), ("defender", DEFENDER, "defenderReads"),
                ("purview", PURVIEW, "purviewReads"), ("intune", INTUNE, "intuneReads"),
                ("teams", TEAMS, "teamsReads"), ("sharepoint", SHAREPOINT, "sharePointReads")):
            cases.append((service, self.form(selected, rows=False, **{field: wire[field]}),
                          [f"x-m365-verified-{service}"]))
        cases.append(("all seven", self.form(AllSevenServices.ALL, **wire), list(self.VERIFIED)))
        return cases

    def accept(self, name, form, headers):
        entra_api._tasks.clear()
        status, body = self.post(form, headers)
        self.assertEqual(status, 202, (name, body))

    def test_windows_accepts_every_service_without_the_setting(self):
        for setting in (None, "0", "1"):
            with self.runtime("nt", setting):
                for case in self.requests():
                    with self.subTest(setting=setting, service=case[0]):
                        self.accept(*case)

    def test_other_systems_refuse_windows_collected_services_unless_exactly_enabled(self):
        refused = {"intune": "Intune", "teams": "Teams", "sharepoint": "SharePoint", "all seven": "Intune"}
        for setting in (None, "", "0", "true", "yes", "11"):
            with self.runtime("posix", setting):
                for name, form, headers in self.requests():
                    with self.subTest(setting=setting, service=name):
                        if name not in refused:
                            self.accept(name, form, headers)  # Unchanged: these never depended on the system.
                            continue
                        entra_api.build_task_document.reset_mock()
                        self.metadata.items.clear()
                        status, body = self.post(form, headers)
                        self.assertEqual((status, body["detail"]), (
                            404, f"{refused[name]} collection requires the approved local Windows runtime."))
                        entra_api.build_task_document.assert_not_called()
                        self.assertFalse(self.metadata.items)

    def test_enabled_linux_renderer_accepts_each_service_and_all_seven(self):
        with self.runtime("posix", "1"):
            for case in self.requests():
                with self.subTest(service=case[0]):
                    self.accept(*case)
        call = entra_api.build_task_document.call_args  # The combined request is last.
        self.assertTrue(all(call.kwargs[name] is not None for name in
                            ("exchange", "defender", "purview", "intune", "teams", "sharepoint")))

    def test_enabled_linux_renderer_builds_combined_document_and_keeps_ownership(self):
        binding = {"tenant": TENANT, "operator": OPERATOR}
        headers = {**{name: "1" for name in self.VERIFIED}, "x-m365-verified-binding": json.dumps(binding)}
        with self.runtime("posix", "1"), patch.object(entra_api, "build_task_document", BUILD_TASK_DOCUMENT), \
                patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime")), \
                patch.multiple(agents, AGENT_OPENAI_ENDPOINT="", AGENT_OPENAI_KEY=""):
            status, body = self.post(self.form(AllSevenServices.ALL, **self.wire()), headers)
            self.assertEqual(status, 202, body)
            path = f"/{body['task_id']}"
            status, content = self.read_task(path, binding, query=b"document=true")
            self.assertEqual(status, 200)
            self.assertEqual(service_headings(Document(BytesIO(content))), SERVICE_HEADINGS)
            for method in ("GET", "DELETE"):
                for label, owner, proof in (("another application user", "someone-else", binding),
                                            ("another operator", "operator", {**binding, "operator": OTHER}),
                                            ("another tenant", "operator", {**binding, "tenant": OTHER}),
                                            ("no binding", "operator", None)):
                    with self.subTest(method=method, caller=label):
                        self.assertEqual(self.read_task(path, proof, owner=owner, method=method)[0], 404)
                        # Shared History opens the saved document for each of them.
                        if method == "GET":
                            self.assertEqual(self.read_task(path, proof, owner=owner, shared=True)[0], 200)
            # It also lets each of them delete it, without the connection it was made with.
            self.assertEqual(self.read_task(path, None, owner="visitor", method="DELETE", shared=True)[0], 200)
            self.assertEqual(self.read_task(path, binding, query=b"document=true")[0], 404)

    def test_enabling_linux_rendering_keeps_every_other_check(self):
        wire = self.wire()
        form = self.form(AllSevenServices.ALL, **wire)
        headers = {name: "1" for name in self.VERIFIED}
        credential = json.loads(snapshot())
        credential["rows"][0]["result"]["data"]["accessToken"] = "value"
        binding = lambda **values: {**headers, "x-m365-verified-binding": json.dumps(values)}
        with self.runtime("posix", "1"):
            for label, secret, expected in (("renderer not configured", "", 503),
                                            ("wrong renderer secret", "another-renderer-credential-value", 403)):
                with self.subTest(label), patch.dict("os.environ", {"ENTRA_RENDER_SECRET": secret}):
                    self.assertEqual(self.post(form, headers)[0], expected)
            with self.subTest("no application owner"):
                self.assertEqual(self.post(form, headers, owner="")[0], 403)
            for label, request_form, request_headers, expected in (
                    ("browser-supplied scope", form, {**headers, "x-m365-verified-scope": "{}"}, 403),
                    ("malformed binding", form, binding(tenant=TENANT), 403),
                    ("reads by another operator", form, binding(tenant=TENANT, operator=OTHER), 403),
                    ("reads for another tenant", form, binding(tenant=OTHER, operator=OPERATOR), 403),
                    # A missing payload is refused with the same status as an oversized one.
                    ("claimed reads missing", self.form(INTUNE, rows=False), {"x-m365-verified-intune": "1"}, 413),
                    ("reads without the proxy's claim", self.form(INTUNE, rows=False, intuneReads=wire["intuneReads"]),
                     {}, 400),
                    ("credential field in the snapshot", {**form, "snapshot": json.dumps(credential)}, headers, 400)):
                with self.subTest(label):
                    status, body = self.post(request_form, request_headers)
                    self.assertEqual(status, expected, body)
        entra_api.build_task_document.assert_not_called()
        self.assertFalse(self.metadata.items)


class OverviewRequests(unittest.TestCase):
    def test_single_service_documents_still_make_one_request_with_the_same_labels(self):
        for labels in (("Security Defaults",), ("Guest Access", "Meeting Policies"), ("Sharing Policies",)):
            with self.subTest(labels=labels):
                self.assertEqual(entra_api.overview_request_groups(labels), [entra_api.overview_labels(labels)])

    def test_one_request_per_service_with_independent_fallback(self):
        labels = ("Security Defaults", "Mail Flow Settings", "Guest Access", "Sharing Policies")
        groups = entra_api.overview_request_groups(labels)
        self.assertEqual(groups, [("Executive Summary", "Document Objective", "Microsoft Entra ID",
                                   "Security Defaults"), ("Exchange Online", "Mail Flow Settings"),
                                  ("Microsoft Teams", "Guest Access"), ("SharePoint & OneDrive", "Sharing Policies")])
        self.assertEqual(sorted(label for group in groups for label in group),
                         sorted(entra_api.overview_labels(labels)))

        def fake(request_labels):
            if "Microsoft Teams" in request_labels:
                raise RuntimeError("synthetic provider failure")
            prose = {label: f"{label} is described for administrators." for label in request_labels}
            return (agents.Overviews(prose, agents.overview_diagnostics("ok", request_labels, prose)),
                    {"llm_tokens_prompt": 10, "llm_tokens_completion": 5}, True)

        with patch.object(entra_api, "request_m365_overviews", side_effect=fake) as requested:
            overviews, metrics, standard = entra_api.generate_entra_overviews(labels)
        self.assertEqual(requested.call_count, 4)
        self.assertNotIn("Microsoft Teams", overviews)
        self.assertNotIn("Guest Access", overviews)
        self.assertIn("Sharing Policies", overviews)
        self.assertEqual(metrics, {"llm_tokens_prompt": 30, "llm_tokens_completion": 15})
        self.assertTrue(standard)
        self.assertEqual(overviews.diagnostics["state"], "mixed")
        self.assertEqual(entra_api.overview_status(overviews, entra_api.overview_labels(labels)), "partial")


class BoldNames(unittest.TestCase):
    def test_company_distribution_and_native_bold_in_front_matter(self):
        from docx import Document
        from datetime import date
        from m365_doc_styles import fix_tables, restore_literal
        from m365_final_config_docx import add_cover, add_document_control

        project, client = "Review *2026*", "Example [West] & Co."
        doc = Document()
        anchor = doc.add_paragraph()
        add_cover(anchor, project, client, None)
        _, _, distribution = add_document_control(doc, anchor, date(2026, 12, 17), client, "Example Author")
        fix_tables(doc)
        self.assertEqual([[cell.text for cell in row.cells] for row in distribution.rows], [
            ["Name", "Position / Team"], [client, "IT Team"], ["Enfrasys Solutions Sdn Bhd", "IT Team"],
        ])
        self.assertEqual(distribution.cell(0, 0)._tc.xpath("./w:tcPr/w:shd/@w:fill"), ["4472C4"])
        self.assertTrue(distribution.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
        abstract = next(p for p in doc.paragraphs if p.text.startswith("This document describes"))
        self.assertEqual([run.text for run in abstract.runs if run.bold], [project, client])

        blocks = agents.report_blocks(project, client, "tenant", [])
        for prefix, expected in (("This Final Configuration", [client, project]), ("The objective", [client])):
            block = next(block for block in blocks if isinstance(block, agents.ReportParagraph)
                         and block.value.startswith(prefix))
            # Exercise Word runs with values that would otherwise be interpreted as Markdown.
            paragraph = doc.add_paragraph(block.value)
            restore_literal(paragraph, block.value, block.strong)
            self.assertEqual([run.text for run in paragraph.runs if run.bold], expected)

    def test_named_entities_become_word_bold_runs_without_markdown(self):
        paragraph = agents.emphasized("The Contoso Policy and Contoso Policy Extended apply.", "Contoso Policy",
                                      "Contoso Policy Extended")
        self.assertEqual(paragraph.strong, ((4, 18), (23, 46)))
        self.assertEqual(agents.record_introduction("  Policy   A ").value,
                         "The table below shows the configuration of Policy A.")
        self.assertEqual(agents.record_introduction("Policy A", tables=2).value,
                         "The following tables show the configuration of Policy A.")
        blocks = [agents.ReportParagraph("Heading", level=1), agents.emphasized("Uses *Name* [x] here.", "*Name*")]
        markdown = agents.build_markdown(blocks)
        self.assertNotIn("**", markdown)
        from docx import Document as NewDocument
        document = NewDocument()
        paragraph = document.add_paragraph("Uses *Name* [x] here.")
        import m365_doc_styles
        m365_doc_styles.restore_literal(paragraph, "Uses *Name* [x] here.", blocks[1].strong)
        self.assertEqual([(run.text, bool(run.bold)) for run in paragraph.runs],
                         [("Uses ", False), ("*Name*", True), (" [x] here.", False)])
        with self.assertRaises(ValueError):
            m365_doc_styles.restore_literal(paragraph, "Uses *Name* [x] here.", ((10, 5),))


if __name__ == "__main__":
    unittest.main()
