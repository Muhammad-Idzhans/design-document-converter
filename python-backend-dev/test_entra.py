import test_offline  # noqa: F401  (first: keeps tests offline)
import asyncio
import json
import re
from types import SimpleNamespace
import subprocess
import unittest
import zipfile
import xml.etree.ElementTree as ET
from base64 import b64encode
from contextlib import contextmanager
from dataclasses import dataclass, replace
from datetime import datetime, timedelta, timezone
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from shutil import which
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch
from uuid import UUID

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from fastapi import FastAPI
from PIL import Image

# Import the backend with cloud initialization disabled, including when .env is present.
with patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                               "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import entra_api
    import m365_doc_styles
    import m365_final_config_agents
    import m365_final_config_docx
    import exchange_config
    from entra_api import router
    from task_manager import ENTRA_BLOB_PREFIX, ENTRA_DOCUMENT_TYPE
    from test_group_excel_embed import embedded_workbook, sheet_rows

TENANT = "12345678-0000-0000-0000-000000000000"
POLICY = "12345678-0000-0000-0000-000000000001"
OTHER_POLICY = "12345678-0000-0000-0000-000000000002"
SECRET = "test-only-renderer-credential-value"


def status_values(doc):
    """Values of the | Status | value | rows of the compact status tables, in document order."""
    return [row.cells[1].text for table in doc.tables
            if len(table.columns) == 2 and table.cell(0, 0).text == "Status"
            for row in table.rows if row.cells[0].text == "Status"]


def status_blocks(blocks):
    return [value for block in blocks
            if isinstance(block, m365_final_config_agents.ReportTable) and block.kind == "status"
            for label, value in (block.headers, *block.rows) if label == "Status"]


def after_heading(doc, title):
    """The body element that follows the last paragraph with this text."""
    body = list(doc.iter_inner_content())
    index = max(i for i, element in enumerate(body) if isinstance(element, Paragraph) and element.text == title)
    return body[index + 1]


def representative_rows():
    policy = {
        "id": POLICY, "displayName": "Require MFA for finance",
        "conditions": {"users": {"includeGroups": ["finance", "auditors"], "excludeUsers": ["break-glass"]},
                       "applications": {"includeApplications": ["fixture-app"], "excludeApplications": []},
                       "locations": {"excludeLocations": ["fixture-location"]},
                       "clientAppTypes": ["browser"]},
        "grantControls": {"operator": "OR", "builtInControls": ["mfa"]},
        "sessionControls": {"signInFrequency": {"isEnabled": False, "value": 0}},
        "description": "",
    }
    rows = [
        ("overview", None, [{"displayName": "Example organization", "onPremisesSyncEnabled": None,
                             "verifiedDomains": [{"name": "example.com", "isDefault": True}]}]),
        ("defaults", None, {"isEnabled": False}),
        ("users", POLICY, {"displayName": "Example User Alice", "accountEnabled": True, "assignedLicenses": []}),
        ("users", OTHER_POLICY, {"displayName": "Example User Bob", "accountEnabled": False}),
        ("deleted", POLICY, {"displayName": "Example Removed User", "deletedDateTime": "2026-11-18T00:00:00Z"}),
        ("methods", None, {"authenticationMethodConfigurations": [
            {"id": "MicrosoftAuthenticator", "state": "enabled"},
            {"id": "TemporaryAccessPass", "isUsableOnce": False, "defaultLifetimeInMinutes": 45},
        ]}),
        ("sspr", None, {"Administrators can use SSPR": True}),
        ("policies", POLICY, policy),
        ("policies", OTHER_POLICY, {"displayName": "Block unsupported clients", "sessionControls": None}),
        ("locations", POLICY, {"displayName": "Head Office", "ipRanges": [
            {"cidrAddress": f"192.0.2.{n}/32"} for n in range(1, 92)]}),
        ("domains", "example.com", {"isVerified": True, "Expected service DNS records": [
            {"recordType": "MX", "mailExchange": "example-com.mail.protection.outlook.com"},
            {"recordType": "TXT", "text": "v=spf1 " + "include:spf.protection.outlook.com " * 7},
        ]}),
        ("domains", "example.net", {"isVerified": False, "Expected service DNS records": []}),
    ]
    for category, identifier, data in rows:
        row = {"category": category, "result": {"status": "captured", "data": data}}
        if identifier:
            row["id"] = identifier
            data["id"] = identifier
        if category == "sspr":
            row["result"].update(status="partial", message="General-user reset settings are unavailable.")
        yield row
    yield {"category": "locations", "result": {"status": "retrieval_failed", "message": "A later Graph page failed."}}
    # Supplementary rows read under Organization.Read.All (see lib/entra-final-config.ts supplementary()).
    yield {"category": "overview", "result": {"status": "captured", "data": {"License subscriptions": [
        {"skuPartNumber": "FIXTURE_SKU", "capabilityStatus": "Enabled", "consumedUnits": 7,
         "prepaidUnits": {"enabled": 25}, "appliesTo": "User"}]}}}
    yield {"category": "defaults", "result": {"status": "captured", "data": {"Tenant properties": {
        "countryLetterCode": "MY", "preferredLanguage": "en", "technicalNotificationMails": ["it@example.test"]}}}}


def embedded_sheets(docx, filename):
    """Sheet name -> rows (header first) of an embedded workbook, read from the saved DOCX package."""
    namespace = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(BytesIO(docx)) as package,             zipfile.ZipFile(BytesIO(package.read("word/embeddings/" + filename))) as workbook:
        names = [sheet.get("name") for sheet in ET.fromstring(workbook.read("xl/workbook.xml")).findall(".//s:sheet", namespace)]
        strings = ["".join(node.itertext()) for node in
                   ET.fromstring(workbook.read("xl/sharedStrings.xml")).findall("s:si", namespace)]             if "xl/sharedStrings.xml" in workbook.namelist() else []
        sheets = {}
        for index, name in enumerate(names, 1):
            root = ET.fromstring(workbook.read(f"xl/worksheets/sheet{index}.xml"))
            rows = []
            for row in root.findall(".//s:sheetData/s:row", namespace):
                values = []
                for cell in row.findall("s:c", namespace):
                    if cell.find("s:f", namespace) is not None:
                        raise AssertionError("formula cell in embedded workbook")
                    value = cell.find("s:v", namespace)
                    values.append(strings[int(value.text)] if value is not None and cell.get("t") == "s"
                                  else value.text if value is not None else "")
                rows.append(tuple(values))
            sheets[name] = rows
        return sheets


MAIL_FLOW = "exchange:mail-flow"
MAILBOXES = "exchange:mailboxes"
GROUPS = "exchange:groups"
ALERTS = "exchange:alert-policies"


def exchange_result(category, command, status, *records, captured_at="2026-11-19T16:30:00+08:00"):
    return dict(categoryId=category, command=command, status=status, records=list(records), capturedAt=captured_at)


def exchange_fixture_results():
    return [
        exchange_result(ALERTS, "Get-ProtectionAlert", "partial", {
            "id": "alert-one", "name": "Fixture alert", "disabled": False, "severity": "High",
            "notification": {"enabled": True, "recipients": ["alerts@example.test"]},
        }),
        exchange_result(GROUPS, "Get-UnifiedGroup", "permission_denied"),
        exchange_result(GROUPS, "Get-DistributionGroup", "captured", {
            "id": "group-one", "displayName": "Fixture Group",
            "description": "First line | literal\nSecond line with `backticks`.",
            "emailAddresses": [],
        }),
        exchange_result(MAILBOXES, "Get-EXOMailbox", "captured", {
            "id": "mailbox-one", "displayName": "Fixture | Mailbox", "primarySmtpAddress": "mailbox@example.test",
            "recipientTypeDetails": "SharedMailbox", "archiveStatus": None,
        }, {
            "id": "mailbox-two", "displayName": "Fixture | Mailbox", "primarySmtpAddress": "other@example.test",
            "recipientTypeDetails": "UserMailbox", "archiveStatus": "",
        }),
        exchange_result(MAIL_FLOW, "Get-OrganizationConfig", "unavailable"),
        exchange_result(MAIL_FLOW, "Get-TransportConfig", "partial", {
            "id": "fixture-settings", "smtpClientAuthenticationDisabled": True,
            "replyAllStormProtection": {"enabled": True, "minimumReplies": 12},
        }, captured_at="2026-11-19T08:29:59Z"),
        exchange_result(GROUPS, "Get-DynamicDistributionGroup", "empty"),
    ]


def exchange_payload(results):
    return json.dumps({"serviceId": "exchange", "results": results}).encode("utf-8")


def run_exchange_worker_fixture(powershell, fixtures, data, timeout=20):
    source = Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts"
    worker = source.read_text(encoding="utf-8").split("const mailFlowScript = String.raw`", 1)[1].split("`;", 1)[0]
    with TemporaryDirectory() as directory:
        script = Path(directory) / "exchange-fixture.ps1"
        script.write_text(fixtures + worker, encoding="utf-8")
        path = str(script).replace("'", "''")
        # Keep the expanded mock off the Windows command line, leaving stdin for input.
        command = f"& ([ScriptBlock]::Create([IO.File]::ReadAllText('{path}')))"
        encoded = b64encode(command.encode("utf-16le")).decode("ascii")
        return subprocess.run([powershell, "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
                              input=json.dumps(data).encode("utf-8"), capture_output=True, check=True, timeout=timeout)


class AzureProxyLogSafety(unittest.TestCase):
    def test_subscription_proxy_keeps_token_out_of_logs(self):
        import app_dev

        token = "Bearer synthetic-sensitive-access-token"
        subscriptions = [{"subscriptionId": "synthetic", "displayName": "Synthetic", "state": "Enabled"}]
        with patch.object(app_dev, "get_azure_subscriptions", return_value=subscriptions) as fetch, \
                patch("builtins.print") as printed:
            self.assertEqual(asyncio.run(app_dev.api_list_subscriptions(token)), subscriptions)
        fetch.assert_called_once_with(token)
        self.assertNotIn(token, " ".join(str(call) for call in printed.call_args_list))
        self.assertNotIn(token[:20], " ".join(str(call) for call in printed.call_args_list))

    def test_proxy_error_text_cannot_echo_a_secret(self):
        import app_dev
        from fastapi import HTTPException

        secret = "synthetic-sensitive-access-token"
        with patch("builtins.print") as printed, self.assertRaises(HTTPException) as raised:
            app_dev._handle_azure_error(RuntimeError("Upstream text contained " + secret))
        self.assertEqual(raised.exception.status_code, 500)
        self.assertNotIn(secret, raised.exception.detail)
        self.assertNotIn(secret, " ".join(str(call) for call in printed.call_args_list))

    def test_proxy_authentication_failure_keeps_existing_401(self):
        import app_dev
        from fastapi import HTTPException

        with patch("builtins.print"), self.assertRaises(HTTPException) as raised:
            app_dev._handle_azure_error(ValueError("Azure API Authentication Error: 401."))
        self.assertEqual(raised.exception.status_code, 401)
        self.assertIn("session has expired", raised.exception.detail)


class ExchangeContract(unittest.TestCase):
    def test_service_category_and_source_contract(self):
        selection = [ALERTS, GROUPS, MAIL_FLOW, MAILBOXES]
        results = exchange_fixture_results()
        snapshot = exchange_config.validate_exchange_results(selection, exchange_payload(results), verified_tenant_id=UUID(TENANT))
        self.assertEqual(snapshot.service_id, "exchange")
        self.assertEqual(snapshot.verified_tenant_id, UUID(TENANT))
        self.assertEqual(len(snapshot.results), 7)
        self.assertEqual([result.command for result in snapshot.results], [
            "Get-TransportConfig", "Get-OrganizationConfig", "Get-EXOMailbox",
            "Get-DistributionGroup", "Get-UnifiedGroup", "Get-DynamicDistributionGroup", "Get-ProtectionAlert",
        ])
        transport, organization, mailbox, distribution, unified, dynamic, alerts = snapshot.results
        self.assertEqual(transport.captured_at, datetime(2026, 11, 19, 8, 29, 59, tzinfo=timezone.utc))
        self.assertEqual(mailbox.captured_at, datetime(2026, 11, 19, 8, 30, tzinfo=timezone.utc))
        self.assertEqual(transport.records[0]["replyAllStormProtection"], {"enabled": True, "minimumReplies": 12})
        self.assertEqual(transport.error_code, "incomplete_result")
        self.assertEqual(organization.error_code, "source_unavailable")
        self.assertEqual(mailbox.records, tuple(results[3]["records"]))
        self.assertEqual(distribution.records, tuple(results[2]["records"]))
        self.assertEqual(unified.error_code, "access_denied")
        self.assertEqual(dynamic.status, "empty")
        self.assertEqual(alerts.source, exchange_config.SYNTHETIC_ALERT_SOURCE)
        self.assertEqual(mailbox.source, exchange_config.SYNTHETIC_SOURCE)
        section = exchange_config.build_exchange_section(snapshot)
        self.assertEqual([category.key for category in section.categories], [MAIL_FLOW, MAILBOXES, GROUPS, ALERTS])
        self.assertEqual([result["status"] for _, result in section.categories[2].results],
                         ["captured", "permission_denied", "empty"])

    def test_empty_failed_and_unsupported_coverage(self):
        results = [
            exchange_result(GROUPS, "Get-DistributionGroup", "empty"),
            exchange_result(GROUPS, "Get-UnifiedGroup", "retrieval_failed"),
            exchange_result(GROUPS, "Get-DynamicDistributionGroup", "unavailable"),
            exchange_result(ALERTS, "Get-ProtectionAlert", "unsupported"),
        ]
        snapshot = exchange_config.validate_exchange_results([GROUPS, ALERTS], exchange_payload(results))
        self.assertIsNone(snapshot.verified_tenant_id)
        self.assertEqual([result.error_code for result in snapshot.results],
                         [None, "source_failed", "source_unavailable", "unsupported_scope"])
        section = exchange_config.build_exchange_section(snapshot)
        blocks = m365_final_config_agents.report_blocks("Fixture Project", "Fixture Client", TENANT, [section])
        values = [block.value for block in blocks if isinstance(block, m365_final_config_agents.ReportParagraph)]
        for message in ("No records", "Not available", "Not supported"):
            self.assertIn(message, status_blocks(blocks))
        # Appendix A was removed on 2026-12-16 (owner decision): coverage counts and source notes are not printed.
        for internal in ("Appendix", "Groups: empty (1)", "Alert Policies: unsupported (1)",
                         "The command completed in the fixture and returned no records. Fixture records: 0."):
            self.assertFalse(any(internal in value for value in values), internal)
        self.assertFalse(any(isinstance(block, m365_final_config_agents.ReportTable) and block.kind != "status"
                             for block in blocks))

    def test_rejects_untrusted_claims_invalid_envelopes_and_statuses(self):
        result = exchange_result(MAILBOXES, "Get-EXOMailbox", "empty")
        for selection in ([], ["users"], ["exchange:mailboxes/fixture"], [MAILBOXES, MAILBOXES], [[MAILBOXES]]):
            with self.subTest(selection=selection), self.assertRaisesRegex(exchange_config.ExchangeValidationError, "category IDs"):
                exchange_config.validate_exchange_selection(selection)
        cases = [
            ("result envelope", b'{"serviceId":"exchange","tenantId":"tenant","results":[]}'),
            ("result envelope", b'{"serviceId":"entra","results":[]}'),
            ("Duplicate JSON property", b'{"serviceId":"exchange","serviceId":"entra","results":[]}'),
            ("Invalid Exchange Online result JSON", b"\xff"),
            ("every selected", exchange_payload([])),
            ("every selected", exchange_payload([result, result])),
            ("command result", exchange_payload([{**result, "source": "Live"}])),
            ("command result", exchange_payload([{**result, "error": "Raw worker output"}])),
            ("command result", exchange_payload([{**result, "command": "Get-MessageTraceV2"}])),
            ("invalid collection error information", exchange_payload([{**result, "errorCode": "command_timeout"}])),
            ("invalid collection error information", exchange_payload([{
                **result, "status": "retrieval_failed", "errorCode": "raw fixture diagnostic",
            }])),
            ("explicit time zone", exchange_payload([{**result, "capturedAt": "2026-11-19T16:30:00"}])),
            ("collection coverage", exchange_payload([{**result, "status": "ok"}])),
            ("collection status", exchange_payload([{**result, "status": "captured"}])),
            ("collection status", exchange_payload([{**result, "records": [{"id": "one", "displayName": "Fixture"}]}])),
        ]
        for message, payload in cases:
            with self.subTest(message=message), self.assertRaisesRegex(exchange_config.ExchangeValidationError, message):
                exchange_config.validate_exchange_results([MAILBOXES], payload)
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "trusted caller"):
            exchange_config.validate_exchange_results([MAILBOXES], exchange_payload([result]), verified_tenant_id=TENANT)

    def test_allowlists_types_and_safe_errors(self):
        for field, value, error in (
            ("attachments", ["test-only-content"], "allowlist"),
            ("messages", ["test-only-content"], "allowlist"),
            ("accessToken", "test-only-content", "allowlist"),
            ("password", "test-only-content", "allowlist"),
            ("emailAddresses", [{"invalid": "test-only-content"}], "invalid configuration"),
            ("displayName", "password=test-only-content", "invalid configuration"),
            ("displayName", "Bearer test-only-content", "invalid configuration"),
            ("displayName", "name\u0000invalid", "invalid configuration"),
            ("displayName", False, "invalid configuration"),
        ):
            with self.subTest(field=field, error=error):
                payload = exchange_payload([exchange_result(MAILBOXES, "Get-EXOMailbox", "captured", {
                    "id": "mailbox", field: value,
                })])
                with self.assertRaisesRegex(exchange_config.ExchangeValidationError, error) as raised:
                    exchange_config.validate_exchange_results([MAILBOXES], payload)
                self.assertNotIn("test-only-content", str(raised.exception))
        for nested, error in (({"password": "test-only-content"}, "allowlist"), ({"minimumReplies": True}, "invalid configuration"),
                              ({"minimumReplies": -1}, "invalid configuration"), ([], "invalid configuration")):
            payload = exchange_payload([
                exchange_result(MAIL_FLOW, "Get-TransportConfig", "captured", {"id": "config", "replyAllStormProtection": nested}),
                exchange_result(MAIL_FLOW, "Get-OrganizationConfig", "empty"),
            ])
            with self.subTest(error=error), self.assertRaisesRegex(exchange_config.ExchangeValidationError, error):
                exchange_config.validate_exchange_results([MAIL_FLOW], payload)

    def test_duplicate_records_and_independent_organization_settings(self):
        first = exchange_result(GROUPS, "Get-DistributionGroup", "captured", {"id": "group-one", "displayName": "First"})
        second = exchange_result(GROUPS, "Get-UnifiedGroup", "captured", {"id": "GROUP-ONE", "displayName": "Second"})
        dynamic = exchange_result(GROUPS, "Get-DynamicDistributionGroup", "empty")
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "duplicate record identity"):
            exchange_config.validate_exchange_results([GROUPS], exchange_payload([first, second, dynamic]))
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "duplicate Exchange Online command result"):
            exchange_config.validate_exchange_results([GROUPS], exchange_payload([first, first, dynamic]))
        both_org_sources = [
            exchange_result(MAIL_FLOW, "Get-TransportConfig", "captured", {"id": "config", "allowLegacyTlsClients": False}),
            exchange_result(MAIL_FLOW, "Get-OrganizationConfig", "captured", {"id": "config", "messageRecall": {"enabled": True}}),
        ]
        self.assertEqual(len(exchange_config.validate_exchange_results(
            [MAIL_FLOW], exchange_payload(both_org_sources),
        ).results), 2)

    def test_exchange_collection_limits(self):
        rows = [{"id": f"mailbox-{i}", "displayName": "Fixture"} for i in range(2000)]
        payload = exchange_payload([exchange_result(MAILBOXES, "Get-EXOMailbox", "captured", *rows)])
        exact_limit = payload.ljust(7 * 1024 * 1024, b" ")
        checked = exchange_config.validate_exchange_results([MAILBOXES], exact_limit)
        self.assertEqual(len(checked.results[0].records), 2000)
        self.assertEqual(checked.results[0].records[-1]["id"], "mailbox-1999")
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "All Mailboxes.*7 MiB payload limit"):
            exchange_config.validate_exchange_results([MAILBOXES], exact_limit + b" ")
        payload = exchange_payload([exchange_result(MAILBOXES, "Get-EXOMailbox", "captured", *rows,
                                                    {"id": "one-too-many", "displayName": "Fixture"})])
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "All Mailboxes.*2,000 records"):
            exchange_config.validate_exchange_results([MAILBOXES], payload)
        payload = exchange_payload([exchange_result(MAILBOXES, "Get-EXOMailbox", "captured", {
            "id": "one", "emailAddresses": ["fixture@example.test"] * exchange_config.MAX_PROPERTY_VALUES,
        })])
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "All Mailboxes.*configuration value limit"):
            exchange_config.validate_exchange_results([MAILBOXES], payload)


async def request(app, method, path, form=None, authorization=None, owner=None, query=b"", verified_exchange=False,
                  verified_defender=False, public_dns=False, author=None, extra=()):
    sent = []
    body = b""
    headers = []
    if form:
        boundary = "entra-test-multipart"
        headers = [(b"content-type", f"multipart/form-data; boundary={boundary}".encode())]
        parts = [f'--{boundary}\r\nContent-Disposition: form-data; name="{name}"\r\n\r\n{value}\r\n'
                 for name, value in form.items()]
        body = ("".join(parts) + f"--{boundary}--\r\n").encode()

    if authorization:
        headers.append((b"authorization", authorization.encode()))

    if owner:
        headers.append((b"x-entra-owner", owner.encode()))
    if author is not None:
        headers.append((b"x-entra-author", author.encode()))
    if verified_exchange:
        headers.append((b"x-m365-verified-exchange", b"1"))
    if verified_defender:
        headers.append((b"x-m365-verified-defender", b"1"))
    if public_dns:
        headers.append((b"x-m365-public-dns", b"1"))
    headers += extra

    async def receive():
        return {"type": "http.request", "body": body, "more_body": False}

    async def send(message):
        sent.append(message)

    await app({"type": "http", "http_version": "1.1", "method": method, "scheme": "http",
               "path": "/api/m365/entra/" + path, "root_path": "",
               "query_string": query, "headers": headers}, receive, send)
    return sent[0]["status"], sent[-1]["body"], dict(sent[0]["headers"])


@dataclass(frozen=True)
class FixtureCommandResult:
    records: tuple[dict, ...] = ()
    partial: bool = False


class FixtureSessionExpired(Exception):
    """Simulate an expired session during fixture collection."""


class FixtureSessionError(RuntimeError):
    """Report a safe fixture session error."""


def read_exchange_fixture(session, category, command, captured_at):
    error_code = None
    records = ()
    try:
        response = session.read(command)
    except FixtureSessionExpired:
        status, error_code = "unavailable", "session_expired"
    except TimeoutError:
        status, error_code = "retrieval_failed", "command_timeout"
    except PermissionError:
        status = "permission_denied"
    except Exception:
        status = "retrieval_failed"
    else:
        if not isinstance(response, FixtureCommandResult):
            raise FixtureSessionError("Invalid fixture command response.")
        records = response.records
        status = "partial" if response.partial else "captured" if records else "empty"
    result = exchange_result(category, command, status, *records, captured_at=captured_at)
    if error_code:
        result["errorCode"] = error_code
    return result


def collect_exchange_fixture(selected, *, open_session, expected_identity, captured_at):
    """Drive synthetic reads through the Exchange snapshot validator."""
    categories = exchange_config.validate_exchange_selection(selected)
    if ALERTS in categories:
        raise FixtureSessionError("Alert Policies are deferred in collection fixtures.")
    if open_session is None:
        raise FixtureSessionError("Collection requires a mocked session.")

    results = []
    expired = False
    try:
        with open_session() as session:
            if session.identity != expected_identity:
                raise FixtureSessionError("Fixture session tenant or operator mismatch.")
            for category in categories:
                for command in exchange_config.CATEGORIES[category][1]:
                    if expired:
                        result = exchange_result(category, command, "unavailable", captured_at=captured_at)
                        result["errorCode"] = "session_expired"
                    else:
                        result = read_exchange_fixture(session, category, command, captured_at)
                        expired = result.get("errorCode") == "session_expired"
                    results.append(result)
    except FixtureSessionError:
        raise
    except Exception:
        raise FixtureSessionError("The fixture session could not be opened or cleaned up.") from None
    return exchange_config.validate_exchange_results(categories, exchange_payload(results))


class ExchangeCollectionFixtures(unittest.TestCase):
    def setUp(self):
        self.now = datetime(2026, 11, 22, 8, tzinfo=timezone.utc)
        self.identity = (UUID(TENANT), UUID(POLICY))
        record = FixtureCommandResult
        self.responses = {
            "Get-TransportConfig": record(({"id": "fixture-org", "smtpClientAuthenticationDisabled": True},)),
            "Get-OrganizationConfig": record(({"id": "fixture-org", "messageRecall": {"enabled": False}},)),
            "Get-EXOMailbox": record(({"id": "pilot-mailbox", "primarySmtpAddress": "pilot@example.test"},)),
            "Get-DistributionGroup": record(({"id": "pilot-distribution", "displayName": "Pilot Distribution Group"},)),
            "Get-UnifiedGroup": record(({"id": "pilot-unified", "displayName": "Pilot Unified Group"},)),
            "Get-DynamicDistributionGroup": record(({"id": "pilot-dynamic", "displayName": "Pilot Dynamic Group"},)),
        }
        self.session = Mock(identity=self.identity)
        self.session.read.side_effect = self.read_fixture
        self.disconnect = Mock()
        self.open_session = Mock(side_effect=self.open_fixture_session)

    def read_fixture(self, command):
        result = self.responses[command]
        if isinstance(result, Exception):
            raise result
        return result

    @contextmanager
    def open_fixture_session(self):
        try:
            yield self.session
        finally:
            self.disconnect()

    def collect(self, selected=(MAIL_FLOW, MAILBOXES, GROUPS), **overrides):
        options = {
            "open_session": self.open_session, "expected_identity": self.identity, "captured_at": self.now.isoformat(),
        }
        return collect_exchange_fixture(selected, **(options | overrides))

    def test_collection_requires_mocked_session_and_keeps_alert_policies_deferred(self):
        with self.assertRaisesRegex(FixtureSessionError, "requires a mocked session"):
            self.collect(open_session=None)
        with self.assertRaisesRegex(FixtureSessionError, "Alert Policies are deferred"):
            self.collect((ALERTS,))
        self.open_session.assert_not_called()
        self.session.read.assert_not_called()

    def test_collection_reads_only_selected_sources_and_preserves_fixture_provenance(self):
        with patch("socket.socket") as connect, patch("subprocess.Popen") as spawn:
            snapshot = self.collect((GROUPS, MAIL_FLOW, MAILBOXES))
        connect.assert_not_called()
        spawn.assert_not_called()
        self.open_session.assert_called_once_with()
        self.disconnect.assert_called_once_with()
        self.assertEqual([call.args[0] for call in self.session.read.call_args_list], list(self.responses))
        self.assertEqual([result.command for result in snapshot.results], list(self.responses))
        self.assertTrue(all(result.status == "captured" for result in snapshot.results))
        self.assertTrue(all(result.source == exchange_config.SYNTHETIC_SOURCE for result in snapshot.results))
        self.assertTrue(all(result.captured_at == self.now for result in snapshot.results))
        self.assertIsNone(snapshot.verified_tenant_id)
        self.assertEqual(snapshot.results[1].records[0]["messageRecall"], {"enabled": False})
        self.session.read.reset_mock()
        self.assertEqual(len(self.collect((MAILBOXES,)).results), 1)
        self.session.read.assert_called_once_with("Get-EXOMailbox")

    def test_collection_preserves_partial_results_and_reports_independent_failures(self):
        self.responses["Get-TransportConfig"] = replace(self.responses["Get-TransportConfig"], partial=True)
        self.responses["Get-OrganizationConfig"] = PermissionError("private denied diagnostic")
        self.responses["Get-EXOMailbox"] = FixtureCommandResult()
        self.responses["Get-DistributionGroup"] = TimeoutError("private timeout diagnostic")
        self.responses["Get-UnifiedGroup"] = RuntimeError("private command diagnostic")
        snapshot = self.collect()
        self.assertEqual([result.status for result in snapshot.results], [
            "partial", "permission_denied", "empty", "retrieval_failed", "retrieval_failed", "captured",
        ])
        self.assertEqual([result.error_code for result in snapshot.results], [
            "incomplete_result", "access_denied", None, "command_timeout", "source_failed", None,
        ])
        self.assertTrue(snapshot.results[0].records[0]["smtpClientAuthenticationDisabled"])
        self.assertNotIn("private", repr(snapshot))
        self.assertIn("command timeout", snapshot.results[3].coverage)
        self.disconnect.assert_called_once_with()

    def test_collection_rejects_mismatched_session_and_checks_cleanup(self):
        for identity in ((UUID(OTHER_POLICY), UUID(POLICY)), (UUID(TENANT), UUID(OTHER_POLICY))):
            with self.subTest(identity=identity):
                self.disconnect.reset_mock()
                self.session.identity = identity
                with self.assertRaisesRegex(FixtureSessionError, "tenant or operator mismatch"):
                    self.collect()
                self.session.read.assert_not_called()
                self.disconnect.assert_called_once_with()
        self.session.identity = self.identity
        self.disconnect.side_effect = RuntimeError("private cleanup diagnostic")
        with self.assertRaisesRegex(FixtureSessionError, "could not be opened or cleaned up") as raised:
            self.collect()
        self.assertNotIn("private cleanup diagnostic", str(raised.exception))
        self.assertEqual(self.disconnect.call_count, 2)

    def test_collection_expired_session_keeps_completed_results_and_stops_further_reads(self):
        self.responses["Get-OrganizationConfig"] = FixtureSessionExpired("private session diagnostic")
        snapshot = self.collect()
        self.assertEqual([call.args[0] for call in self.session.read.call_args_list],
                         ["Get-TransportConfig", "Get-OrganizationConfig"])
        self.assertEqual([result.status for result in snapshot.results], ["captured"] + ["unavailable"] * 5)
        self.assertTrue(snapshot.results[0].records)
        self.assertTrue(all(result.error_code == "session_expired" for result in snapshot.results[1:]))
        self.disconnect.assert_called_once_with()

    def test_collection_contract_rejects_invalid_oversized_and_duplicate_results_after_cleanup(self):
        response = FixtureCommandResult
        cases = (
            (response(({"id": "one", "messages": []},)), "outside the approved allowlist"),
            (response(({"id": "one", "displayName": "One"}, {"id": "ONE", "displayName": "Two"})),
             "duplicate record identity"),
            (response(tuple({"id": f"row-{i}", "displayName": "Fixture"} for i in range(exchange_config.MAX_RECORDS + 1))),
             "2,000 records"),
            (response(tuple({"id": f"row-{i}", "displayName": "x" * 16_000} for i in range(470))),
             "7 MiB payload limit"),
        )
        for result, error in cases:
            with self.subTest(error=error):
                self.disconnect.reset_mock()
                self.responses["Get-EXOMailbox"] = result
                with self.assertRaisesRegex(exchange_config.ExchangeValidationError, error):
                    self.collect((MAILBOXES,))
                self.disconnect.assert_called_once_with()
        self.responses["Get-EXOMailbox"] = {"records": []}
        with self.assertRaisesRegex(FixtureSessionError, "Invalid fixture command response"):
            self.collect((MAILBOXES,))
        self.assertEqual(self.disconnect.call_count, 2)

    def test_collection_renders_exchange_only_and_mixed_reports(self):
        self.responses["Get-DistributionGroup"] = TimeoutError("nonpublic worker diagnostic")
        exchange = exchange_config.build_exchange_section(self.collect())
        entra = m365_final_config_agents.entra_service_section("Fixture Client", self.now, [
            ("Security Defaults", "", {"status": "captured", "data": {"isEnabled": False}}),
        ])
        for services, title in (
            ([exchange], "Exchange Online Final Configuration"),
            ([entra, exchange], "Microsoft 365 Final Configuration"),
        ):
            with self.subTest(title=title):
                doc = Document(BytesIO(m365_final_config_docx.build_m365_report("Fixture Project", "Fixture Client",
                                                                       "Synthetic tenant", services)))
                self.assertEqual(doc.core_properties.title, title)
                paragraphs = "\n".join(paragraph.text for paragraph in doc.paragraphs)
                # Appendix A was removed on 2026-12-16 (owner decision): the source, its notes and coverage are not printed.
                for internal in (exchange_config.SYNTHETIC_SOURCE, "The fixture simulates a command timeout",
                                 "Groups: retrieval failed (1), captured (2)", "Appendix"):
                    self.assertNotIn(internal, paragraphs)
                self.assertNotIn("nonpublic worker diagnostic", paragraphs)
                self.assertEqual("Microsoft Entra ID" in paragraphs, len(services) == 2)
                self.assertNotIn("Get-ProtectionAlert", paragraphs)
                cells = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
                self.assertIn("Pilot Unified Group", cells)
                self.assertIn("pilot@example.test", cells)


class MailFlowNormalization(unittest.TestCase):
    def setUp(self):
        self.captured = datetime(2026, 11, 22, 16, tzinfo=timezone(timedelta(hours=8)))
        self.transport = exchange_config.MailFlowRead("Get-TransportConfig", self.captured, "captured", {
            "SmtpClientAuthenticationDisabled": False,
            "AllowLegacyTLSClients": True,
            "ReplyAllStormProtectionEnabled": False,
            "ReplyAllStormDetectionMinimumRecipients": 100,
            "ReplyAllStormDetectionMinimumReplies": 10,
            "ReplyAllStormBlockDurationHours": 6,
        })
        self.organization = exchange_config.MailFlowRead("Get-OrganizationConfig", self.captured, "captured", {
            "DisablePlusAddressInRecipients": True,
            "SendFromAliasEnabled": False,
            "MessageRecallEnabled": None,
            "RecallReadMessagesEnabled": None,
            "MessageRecallAlertRecipientsEnabled": False,
            "MessageRecallAlertRecipientsReadMessagesOnlyEnabled": True,
            "MessageRecallMaxRecallableAge": "030.01:02:03.0000001",
        })
        self.operator = exchange_config.VerifiedExchangeOperator(UUID(TENANT), UUID(POLICY))

    def normalize(self, *, operator=None):
        return exchange_config.normalize_mail_flow_results(
            [self.organization, self.transport], verified_operator=operator,
        )

    def test_all_fields_types_and_utc_timestamp(self):
        transport, organization = self.normalize().results
        self.assertEqual(transport.command, "Get-TransportConfig")
        self.assertEqual(organization.command, "Get-OrganizationConfig")
        for result in (transport, organization):
            self.assertEqual(result.status, "captured")
            self.assertEqual(result.captured_at, datetime(2026, 11, 22, 8, tzinfo=timezone.utc))
        self.assertEqual(transport.records, ({
            "id": "transport-config", "smtpClientAuthenticationDisabled": False, "allowLegacyTlsClients": True,
            "replyAllStormProtection": {"enabled": False, "minimumRecipients": 100, "minimumReplies": 10,
                                        "blockDurationHours": 6},
        },))
        self.assertIs(transport.records[0]["smtpClientAuthenticationDisabled"], False)
        self.assertEqual(organization.records, ({
            "id": "organization-config", "disablePlusAddressInRecipients": True, "sendFromAliasEnabled": False,
            "messageRecall": {"enabled": None, "recallReadMessagesEnabled": None, "alertRecipientsEnabled": False,
                              "alertRecipientsReadMessagesOnlyEnabled": True,
                              "maximumRecallableAge": "30.01:02:03.0000001"},
        },))

    def test_absent_null_and_unsupported_properties_remain_distinct(self):
        self.organization.properties.pop("RecallReadMessagesEnabled")
        self.organization.properties["UnapprovedProperty"] = "internal fixture diagnostic"
        organization = self.normalize().results[1]
        self.assertEqual(organization.status, "partial")
        self.assertIn("Missing properties: RecallReadMessagesEnabled.", organization.coverage)
        self.assertNotIn("internal fixture diagnostic", repr(organization))
        recall = organization.records[0]["messageRecall"]
        self.assertNotIn("recallReadMessagesEnabled", recall)
        self.assertIsNone(recall["enabled"])
        self.organization.properties["MessageRecallEnabled"] = False
        self.assertIs(self.normalize().results[1].records[0]["messageRecall"]["enabled"], False)

    def test_duration_is_invariant_and_invalid_values_are_omitted(self):
        for raw, expected in (
            (timedelta(days=1, seconds=2, microseconds=30), "1.00:00:02.0000300"),
            ("0002.03:04:05", "2.03:04:05"),
            ("00:05:00", "00:05:00"),
            ("00:05:00.0000000", "00:05:00"),
            (None, None),
        ):
            with self.subTest(duration=raw):
                self.organization.properties["MessageRecallMaxRecallableAge"] = raw
                self.assertEqual(self.normalize().results[1].records[0]["messageRecall"]["maximumRecallableAge"], expected)
        self.transport.properties["ReplyAllStormDetectionMinimumReplies"] = True
        self.transport.properties["ReplyAllStormBlockDurationHours"] = -1
        self.organization.properties["MessageRecallEnabled"] = "False"
        for raw in ("00:05:00,5", "", "24:00:00", {"Ticks": 3000000000}):
            with self.subTest(duration=raw):
                self.organization.properties["MessageRecallMaxRecallableAge"] = raw
                transport, organization = self.normalize().results
                self.assertEqual(transport.status, "partial")
                self.assertEqual(organization.status, "partial")
                self.assertIn("Invalid properties: MessageRecallEnabled, MessageRecallMaxRecallableAge.", organization.coverage)
                self.assertNotIn("enabled", organization.records[0]["messageRecall"])
                self.assertNotIn("minimumReplies", transport.records[0]["replyAllStormProtection"])
                self.assertNotIn("blockDurationHours", transport.records[0]["replyAllStormProtection"])

    def test_command_coverage_is_independent(self):
        for status in ("permission_denied", "retrieval_failed", "unsupported", "unavailable", "empty"):
            with self.subTest(status=status):
                self.organization = replace(self.organization, status=status, properties=None)
                transport, organization = self.normalize(operator=self.operator).results
                self.assertEqual(transport.status, "captured")
                self.assertTrue(transport.records)
                self.assertEqual(organization.status, status)
                self.assertEqual(organization.records, ())
                if status == "permission_denied":
                    self.assertEqual(organization.error_code, "access_denied")
        for properties, status in (({}, "unavailable"), ({"MessageRecallEnabled": ""}, "retrieval_failed")):
            with self.subTest(status=status):
                self.organization = replace(self.organization, status="captured", properties=properties)
                organization = self.normalize().results[1]
                self.assertEqual(organization.status, status)
                self.assertEqual(organization.records, ())

    def test_enforces_results_and_payload_limits(self):
        for reads in ([], [self.transport, self.transport], [self.transport, {}]):
            with self.subTest(reads=len(reads)), self.assertRaises(exchange_config.ExchangeValidationError):
                exchange_config.normalize_mail_flow_results(reads)
        self.organization = replace(self.organization, captured_at=self.captured.replace(tzinfo=None))
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "explicit time zone"):
            self.normalize()
        self.organization = replace(self.organization, captured_at=self.captured)
        with patch.object(exchange_config, "MAX_PAYLOAD_BYTES", 32):
            with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "7 MiB payload limit"):
                self.normalize()
        with patch.object(exchange_config, "MAX_RECORDS", 1):
            with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "2,000 records"):
                self.normalize()

    def test_only_trusted_context_sets_live_provenance(self):
        self.assertIsNone(self.normalize().verified_operator_id)
        for operator in ({"tenant_id": TENANT, "operator_id": POLICY},
                         exchange_config.VerifiedExchangeOperator(UUID(TENANT), POLICY)):
            with self.subTest(operator_type=type(operator)), self.assertRaisesRegex(
                exchange_config.ExchangeValidationError, "verified delegated operator context",
            ):
                self.normalize(operator=operator)

        fixture = self.normalize()
        wire_results = [
            exchange_result(MAIL_FLOW, result.command, result.status, *result.records)
            for result in fixture.results
        ]
        wire_snapshot = exchange_config.validate_exchange_results(
            [MAIL_FLOW], exchange_payload(wire_results), verified_tenant_id=UUID(TENANT),
        )
        self.assertIsNone(wire_snapshot.verified_operator_id)
        self.assertEqual(wire_snapshot.results[0].source, exchange_config.SYNTHETIC_SOURCE)
        wire_results[0]["source"] = exchange_config.LIVE_MAIL_FLOW_SOURCE
        with self.assertRaisesRegex(exchange_config.ExchangeValidationError, "Invalid Exchange Online command result"):
            exchange_config.validate_exchange_results([MAIL_FLOW], exchange_payload(wire_results))

        live = self.normalize(operator=self.operator)
        self.assertEqual(live.verified_tenant_id, self.operator.tenant_id)
        self.assertEqual(live.verified_operator_id, self.operator.operator_id)
        for result in live.results:
            self.assertEqual(result.source, exchange_config.LIVE_MAIL_FLOW_SOURCE)
            self.assertNotIn("fixture", result.coverage.lower())
        live_section = exchange_config.build_exchange_section(live)
        _, organization_row = live_section.categories[0].results[1]
        recall = organization_row["data"][0]["messageRecall"]
        for field in ("enabled", "recallReadMessagesEnabled"):
            self.assertIsNone(recall[field])

    def test_normalized_mail_flow_renders_exchange_and_mixed_docx(self):
        self.organization.properties.pop("RecallReadMessagesEnabled")
        exchange = exchange_config.build_exchange_section(self.normalize(operator=self.operator))
        entra = m365_final_config_agents.entra_service_section("Fixture Client", self.captured, [
            ("Security Defaults", "", {"status": "captured", "data": {"isEnabled": False}}),
        ])
        for services in ([exchange], [entra, exchange]):
            with self.subTest(service_count=len(services)), patch(
                "m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture")
            ):
                report = m365_final_config_docx.build_m365_report("Fixture Project", "Fixture Client", "Example", services)
                doc = Document(BytesIO(report))
                paragraphs = "\n".join(paragraph.text for paragraph in doc.paragraphs)
                # Appendix A was removed on 2026-12-16 (owner decision): the whole document is client-facing.
                main = paragraphs
                for name in ("Get-TransportConfig", "Get-OrganizationConfig", "transport-config", "organization-config"):
                    self.assertNotIn(name, main)
                self.assertIn("Reply All Storm Protection", main)
                self.assertIn("Message Recall", main)
                for internal in (exchange_config.LIVE_MAIL_FLOW_SOURCE, "collection timestamp", "Missing properties:"):
                    self.assertNotIn(internal, paragraphs)
                self.assertNotIn(exchange_config.SYNTHETIC_SOURCE, paragraphs)
                self.assertNotIn(POLICY, paragraphs)
                self.assertEqual("Microsoft Entra ID" in paragraphs, len(services) == 2)
                cells = [cell.text for table in doc.tables for row in table.rows for cell in row.cells]
                self.assertIn("transport-config", cells)
                self.assertIn("organization-config", cells)
                self.assertIn("Not set", cells)
                self.assertIn("30.01:02:03.0000001", cells)


class InMemoryMetadata:
    def __init__(self):
        self.items = {}

    def create_item(self, record):
        record = {**record, "_etag": "1"}
        self.items[record["taskId"], record["id"]] = record
        return dict(record)

    def read_item(self, item, partition_key):
        if (partition_key, item) not in self.items:
            raise entra_api.CosmosResourceNotFoundError(message="Fixture missing")
        return dict(self.items[partition_key, item])

    def replace_item(self, item, body, *, etag, match_condition):
        key = (body["taskId"], item)
        if self.items[key]["_etag"] != etag:
            raise RuntimeError("Concurrent fixture write")
        record = {**body, "_etag": str(int(etag) + 1)}
        self.items[key] = record
        return dict(record)

    def delete_item(self, item, partition_key, *, etag, match_condition):
        existing = self.read_item(item, partition_key)
        if existing["_etag"] != etag:
            raise RuntimeError("Concurrent fixture write")
        del self.items[partition_key, item]

    def query_items(self, *, query, parameters, enable_cross_partition_query):
        assert enable_cross_partition_query
        filters = {parameter["name"]: parameter["value"] for parameter in parameters}
        return [dict(row) for row in self.items.values()
                if row.get("owner") == filters["@owner"] and row.get("documentType") == filters["@type"]
                and row["state"] in {"saved", "saving", "deleting"}]


class InMemoryBlobs:
    def __init__(self):
        self.files = {}
        self.fail_upload = self.fail_delete = False

    def get_blob_client(self, key):
        store = self

        class Blob:
            def upload_blob(self, data, **kwargs):
                if store.fail_upload:
                    raise OSError("Fixture upload failed")
                if key in store.files:
                    raise entra_api.ResourceExistsError()
                store.files[key] = bytes(data)

            def exists(self):
                return key in store.files

            def download_blob(self):
                if not self.exists():
                    raise entra_api.ResourceNotFoundError()
                return Mock(readall=lambda: store.files[key])

            def delete_blob(self, **kwargs):
                if store.fail_delete:
                    raise OSError("Fixture deletion failed")
                if not self.exists():
                    raise entra_api.ResourceNotFoundError()
                del store.files[key]

        return Blob()


class SharedStorage(unittest.TestCase):
    def test_preflight_checks_existing_private_container_and_task_partition(self):
        metadata = Mock()
        metadata.read.return_value = {"partitionKey": {"paths": ["/taskId"]}}
        service = Mock()
        blobs = service.from_connection_string.return_value.get_container_client.return_value
        blobs.get_container_properties.return_value = {"public_access": None}
        with patch.multiple(entra_api, cosmos_tasks_container=metadata, BlobServiceClient=service), \
             patch.dict("os.environ", {"AZURE_STORAGE_CONNECTION_STRING": "fixture"}):
            self.assertEqual(entra_api.entra_storage(preflight=True), (metadata, blobs))
            service.from_connection_string.return_value.get_container_client.assert_called_once_with(
                entra_api.AZURE_BLOB_CONTAINER_NAME
            )
            for partition, access in [("/owner", None), ("/taskId", "blob")]:
                with self.subTest(partition=partition, access=access):
                    metadata.read.return_value = {"partitionKey": {"paths": [partition]}}
                    blobs.get_container_properties.return_value = {"public_access": access}
                    with self.assertRaises(entra_api.HTTPException) as error:
                        entra_api.entra_storage(preflight=True)
                    self.assertEqual(error.exception.status_code, 503)

    def test_legacy_lookup_preserves_azure_and_excludes_entra_metadata(self):
        import task_manager

        legacy = {"id": "legacy", "taskId": "legacy", "status": "completed"}
        metadata = Mock()
        with patch.multiple(task_manager, load_tasks=Mock(return_value={}), cosmos_tasks_container=metadata):
            self.assertIsNone(task_manager.get_task("entra-task"))
            metadata.read_item.assert_not_called()
            metadata.read_item.return_value = {**legacy, "documentType": ENTRA_DOCUMENT_TYPE}
            self.assertIsNone(task_manager.get_task("legacy"))
            metadata.read_item.return_value = legacy
            self.assertEqual(task_manager.get_task("legacy"), legacy)
            metadata.read_item.assert_called_with(item="legacy", partition_key="legacy")

    def test_legacy_delete_and_download_do_not_reach_entra_storage(self):
        import app_dev

        metadata, blobs = Mock(), Mock()
        with patch.multiple(app_dev, cosmos_tasks_container=metadata, BlobServiceClient=blobs):
            with self.assertRaises(entra_api.HTTPException) as error:
                asyncio.run(app_dev.delete_task_endpoint(ENTRA_BLOB_PREFIX.rstrip("/")))
            self.assertEqual(error.exception.status_code, 404)
            metadata.read_item.assert_not_called()

            metadata.read_item.return_value = {"documentType": ENTRA_DOCUMENT_TYPE}
            with self.assertRaises(entra_api.HTTPException) as error:
                asyncio.run(app_dev.delete_task_endpoint("abcdef012345", "synthetic-user"))
            self.assertEqual(error.exception.status_code, 404)
            metadata.upsert_item.assert_not_called()

            with patch.object(app_dev, "get_task", return_value={
                    "owner": "synthetic-user", "environment": "production", "blobPath": ENTRA_BLOB_PREFIX + "fixture.docx"}):
                with self.assertRaises(entra_api.HTTPException) as error:
                    asyncio.run(app_dev.download_doc("abcdef012345", owner="synthetic-user"))
            self.assertEqual(error.exception.status_code, 404)
            blobs.from_connection_string.assert_not_called()


class EntraIntegration(unittest.TestCase):
    def setUp(self):
        self.app = FastAPI()
        self.app.include_router(router)
        env = patch.dict("os.environ", {"ENTRA_RENDER_SECRET": SECRET})
        env.start()
        self.addCleanup(env.stop)
        backend = patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="", AGENT_OPENAI_KEY="")
        backend.start()
        self.addCleanup(backend.stop)
        self.metadata = InMemoryMetadata()
        self.blobs = InMemoryBlobs()
        storage = patch("entra_api.entra_storage", return_value=(self.metadata, self.blobs))
        self.storage = storage.start()
        self.addCleanup(storage.stop)
        entra_api._tasks.clear()
        self.addCleanup(entra_api._tasks.clear)
        pagination = patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture"))
        pagination.start()
        self.addCleanup(pagination.stop)

    def export(self, selected, rows, authorization="Bearer " + SECRET, owner="operator"):
        status, body, _ = asyncio.run(request(self.app, "POST", "generate", authorization=authorization, owner=owner, form={
            "projectTitle": "Configuration baseline", "clientName": "Client",
            "selected": json.dumps(selected),
            "snapshot": json.dumps({"tenant": TENANT, "captured": "2026-11-19T08:00:00Z", "rows": rows}),
        }))
        return status, body

    def read(self, task_id, owner="operator", query=b"", authorization="Bearer " + SECRET, method="GET", headers=()):
        path = "tasks/" + task_id if task_id else "tasks"
        return asyncio.run(request(self.app, method, path, authorization=authorization, owner=owner, query=query, extra=headers))

    def test_direct_renderer_request_requires_server_credential(self):
        for authorization in (None, "Bearer graph-token"):
            status, _ = self.export(["defaults"], [], authorization)
            self.assertEqual(status, 403)

    def test_change_record_author_is_the_verified_operator_name_from_the_proxy(self):
        from urllib.parse import quote
        row = {"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}
        form = {"projectTitle": "Configuration baseline", "clientName": "Client", "selected": json.dumps(["defaults"]),
                "snapshot": json.dumps({"tenant": TENANT, "captured": "2026-11-19T08:00:00Z", "rows": [row]})}
        for header, expected in ((quote("Zo\u00eb  O'Brien"), "Zo\u00eb O'Brien"), (None, "Not recorded"),
                                 ("%E0%A4%A", "Not recorded"), (quote("Ada\u0007"), "Not recorded")):
            with self.subTest(header=header):
                status, body, _ = asyncio.run(request(self.app, "POST", "generate", authorization="Bearer " + SECRET,
                                                      owner="operator", form=form, author=header))
                self.assertEqual(status, 202)
                doc = Document(BytesIO(self.read(json.loads(body)["task_id"], query=b"document=true")[1]))
                self.assertEqual([cell.text for cell in doc.tables[0].rows[1].cells][1:],
                                 [expected, "1.0", "Initial generation of this file"])

    def test_report_author_accepts_only_a_bounded_printable_name(self):
        from urllib.parse import quote
        self.assertEqual(entra_api.report_author("Synthetic%20Operator"), "Synthetic Operator")
        self.assertEqual(entra_api.report_author(quote("  \u5c71\u7530\u3000\u592a\u90ce  ")), "\u5c71\u7530 \u592a\u90ce")
        self.assertEqual(entra_api.report_author(quote("x" * 256)), "x" * 256)
        for value in (None, "", 7, b"name", quote("   "), quote("x" * 257), quote("Ada\u0000"), quote("Ada\u007f"),
                      quote("Ada\u009b"), "Ada%ED%A0%80", "%C3%28", "%FF", "x" * 3073):
            with self.subTest(value=value):
                self.assertIsNone(entra_api.report_author(value))

    def export_mail_flow(self, *, mixed=False, verified=True, authorized=True, tenant=TENANT):
        captured = "2026-11-25T08:00:00Z"
        rows = [{"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}] if mixed else []
        return asyncio.run(request(self.app, "POST", "generate", owner="operator", verified_exchange=verified,
            authorization="Bearer " + (SECRET if authorized else "fixture-exchange-token"), form={
                "projectTitle": "Mail Flow baseline", "clientName": "Client",
                "selected": json.dumps((["defaults"] if mixed else []) + [MAIL_FLOW]),
                "snapshot": json.dumps({"tenant": TENANT, "captured": captured, "rows": rows}),
                "exchangeReads": json.dumps({"tenant": tenant, "operatorId": POLICY, "transport": "ok",
                    "organization": "permission_denied", "sources": {
                        "Get-TransportConfig": {"capturedAt": captured, "properties": {
                            "SmtpClientAuthenticationDisabled": False, "AllowLegacyTLSClients": None,
                        }},
                        "Get-OrganizationConfig": {"capturedAt": captured, "properties": None},
                    }}),
            }))

    def test_verified_mail_flow_post_creates_exchange_only_and_mixed_history(self):
        for mixed in (False, True):
            with self.subTest(mixed=mixed), patch("entra_api.generate_entra_overviews",
                    return_value=({"Mail Flow Settings": "Fixture mail flow overview."}, None, False)) as overviews:
                status, body, _ = self.export_mail_flow(mixed=mixed)
                self.assertEqual(status, 202)
                task_id = json.loads(body)["task_id"]
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                status, body, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(status, 200)
                doc = Document(BytesIO(body))
                paragraphs = "\n".join(p.text for p in doc.paragraphs)
                cells = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
                # The validated AI category overview replaces the fixed "Below are..." introduction.
                self.assertNotIn("Below are the mail flow settings for Client.", paragraphs)
                self.assertIn("Mail Flow Settings\nFixture mail flow overview.\n", paragraphs)
                # Appendix A was removed on 2026-12-16 (owner decision): source notes are not printed.
                self.assertNotIn("The selected operator lacks access to this command.", paragraphs)
                self.assertNotIn("Missing properties:", paragraphs)
                self.assertIn("Not set", cells)
                self.assertIn("False", cells)
                self.assertEqual("Microsoft Entra ID" in paragraphs, mixed)
                overviews.assert_called_once_with((("Security Defaults",) if mixed else ()) + ("Mail Flow Settings",))

    def defender_export_form(self, *, anti=True, dkim=True, entra=False, exchange=False,
                             connection=False, outbound=False):
        captured = "2026-11-30T08:00:00Z"
        selected = (["defaults"] if entra else []) + ([MAIL_FLOW] if exchange else [])
        selected += (["defender:anti-spam"] if anti else [])
        selected += (["defender:connection-filter"] if connection else [])
        selected += (["defender:outbound-anti-spam"] if outbound else [])
        selected += (["defender:dkim"] if dkim else [])
        rows = [{"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}] if entra else []
        results = []
        if anti:
            results.extend([
                {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterPolicy",
                 "capturedAt": captured, "status": "captured", "records": [{
                     "id": "policy-default", "Name": "Default", "IsDefault": True,
                     "BulkThreshold": 7, "RegionBlockList": [], "Enabled": None,
                 }]},
                {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterRule",
                 "capturedAt": captured, "status": "empty", "records": []},
            ])
        if dkim:
            results.append({"categoryId": "defender:dkim", "command": "Get-DkimSigningConfig",
                            "capturedAt": captured, "status": "empty", "records": []})
        if connection:
            results.append({"categoryId": "defender:connection-filter", "command": "Get-HostedConnectionFilterPolicy",
                            "capturedAt": captured, "status": "captured", "records": [{
                                "id": "connection-default", "Name": "Fixture Connection", "IsDefault": True,
                                "IPAllowList": [], "IPBlockList": ["192.0.2.1"], "EnableSafeList": False}]})
        if outbound:
            results.extend([
                {"categoryId": "defender:outbound-anti-spam", "command": "Get-HostedOutboundSpamFilterPolicy",
                 "capturedAt": captured, "status": "captured", "records": [{
                     "id": "outbound-default", "Name": "Fixture Outbound", "IsDefault": True,
                     "AutoForwardingMode": "Automatic", "RecipientLimitPerDay": 4_294_967_295}]},
                {"categoryId": "defender:outbound-anti-spam", "command": "Get-HostedOutboundSpamFilterRule",
                 "capturedAt": captured, "status": "empty", "records": []},
            ])
        form = {"projectTitle": "Defender baseline", "clientName": "Client", "selected": json.dumps(selected),
                "snapshot": json.dumps({"tenant": TENANT, "captured": captured, "rows": rows}),
                "defenderReads": json.dumps({"verifiedTenantId": TENANT, "verifiedOperatorId": POLICY,
                                             "payload": {"serviceId": "defender", "results": results}})}
        if exchange:
            form["exchangeReads"] = json.dumps({"tenant": TENANT, "operatorId": POLICY,
                "transport": "empty", "organization": "empty", "sources": {
                    "Get-TransportConfig": {"capturedAt": captured, "properties": None},
                    "Get-OrganizationConfig": {"capturedAt": captured, "properties": None},
                }})
        return form

    def post_defender(self, form, *, exchange=False, verified=True):
        return asyncio.run(request(self.app, "POST", "generate", owner="operator",
                                   verified_exchange=exchange, verified_defender=verified,
                                   authorization="Bearer " + SECRET, form=form))

    def test_defender_selected_sources_generate_shared_document_and_history(self):
        scenarios = ((True, False, False, False), (False, True, False, False),
                     (True, True, False, False), (True, False, True, False),
                     (False, True, False, True), (True, True, True, True))
        for anti, dkim, entra, exchange in scenarios:
            with self.subTest(anti=anti, dkim=dkim, entra=entra, exchange=exchange), \
                    patch("entra_api.generate_entra_overviews", return_value=({}, None, False)) as ai:
                status, body, _ = self.post_defender(self.defender_export_form(
                    anti=anti, dkim=dkim, entra=entra, exchange=exchange), exchange=exchange)
                self.assertEqual(status, 202)
                task_id = json.loads(body)["task_id"]
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                status, document, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(status, 200)
                doc = Document(BytesIO(document))
                text = "\n".join(p.text for p in doc.paragraphs)
                headings = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading")]
                tables = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
                self.assertIn("Microsoft Defender for Office 365", text)
                self.assertEqual(any(h.endswith("Inbound Anti-Spam") for h in headings), anti)
                self.assertEqual(any(h.endswith("Email Authentication Setting (DKIM)") for h in headings), dkim)
                self.assertEqual(any(h.endswith("Microsoft Entra ID") for h in headings), entra)
                self.assertEqual(any(h.endswith("Exchange Online") for h in headings), exchange)
                if anti:
                    self.assertIn("Bulk email threshold", tables)
                    # Microsoft: the default anti-spam policy cannot be turned off, so an unset Enabled is shown as on.
                    self.assertIn("True", tables)
                self.assertEqual(self.read(task_id, query=b"document=true")[1], document)
                ai.assert_called_once_with(tuple((["Security Defaults"] if entra else [])
                                                 + (["Mail Flow Settings"] if exchange else [])
                                                 + (["Inbound Anti-Spam"] if anti else [])
                                                 + (["DKIM Configuration"] if dkim else [])))

    def test_prepared_defender_categories_use_existing_generation_and_history(self):
        scenarios = ((False, True, False, False, False, False),
                     (False, False, True, False, False, False),
                     (False, True, True, False, False, False),
                     (True, True, True, True, False, False),
                     (False, True, True, False, True, False),
                     (False, True, True, False, False, True))
        for anti, connection, outbound, dkim, entra, exchange in scenarios:
            with self.subTest(anti=anti, connection=connection, outbound=outbound,
                              dkim=dkim, entra=entra, exchange=exchange), \
                    patch("entra_api.generate_entra_overviews", return_value=({}, None, False)) as ai:
                form = self.defender_export_form(anti=anti, connection=connection, outbound=outbound,
                                                dkim=dkim, entra=entra, exchange=exchange)
                status, body, _ = self.post_defender(form, exchange=exchange)
                self.assertEqual(status, 202)
                task_id = json.loads(body)["task_id"]
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                status, document, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(status, 200)
                doc = Document(BytesIO(document))
                headings = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading")]
                tables = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
                self.assertEqual(any(h.endswith("Inbound Anti-Spam") for h in headings), anti)
                self.assertEqual(any(h.endswith("Connection filter policy (Default)") for h in headings), connection)
                self.assertEqual(any(h.endswith("Anti-Spam outbound policy (Default)") for h in headings), outbound)
                self.assertEqual(any(h.endswith("Email Authentication Setting (DKIM)") for h in headings), dkim)
                self.assertEqual(any(h.endswith("Microsoft Entra ID") for h in headings), entra)
                self.assertEqual(any(h.endswith("Exchange Online") for h in headings), exchange)
                if connection:
                    self.assertIn("IP Block List", tables)
                    self.assertIn("192.0.2.1", tables)
                if outbound:
                    self.assertIn("Automatic", tables)
                    self.assertIn("4294967295", tables)
                toc = [p for p in doc.paragraphs if p.style.name.lower().startswith("toc")]
                self.assertTrue(any(p._p.xpath(".//w:hyperlink") for p in toc))
                self.assertEqual(self.read(task_id, query=b"document=true")[1], document)
                ai.assert_called_once_with(tuple((["Security Defaults"] if entra else [])
                                                 + (["Mail Flow Settings"] if exchange else [])
                                                 + (["Inbound Anti-Spam"] if anti else [])
                                                 + (["DKIM Configuration"] if dkim else [])
                                                 + (["Connection Filtering"] if connection else [])
                                                 + (["Outbound Anti-Spam"] if outbound else [])))

    def test_defender_export_rejects_unverified_or_mismatched_collection(self):
        form = self.defender_export_form()
        self.assertEqual(self.post_defender(form, verified=False)[0], 400)
        wrong = json.loads(form["defenderReads"])
        wrong["verifiedTenantId"] = OTHER_POLICY
        self.assertEqual(self.post_defender(dict(form, defenderReads=json.dumps(wrong)))[0], 400)
        wrong = json.loads(form["defenderReads"])
        wrong["verifiedOperatorId"] = "invalid"
        self.assertEqual(self.post_defender(dict(form, defenderReads=json.dumps(wrong)))[0], 400)
        self.assertFalse(self.metadata.items)

    def test_defender_partial_denied_and_limits_preserve_available_policy(self):
        form = self.defender_export_form()
        reads = json.loads(form["defenderReads"])
        sources = reads["payload"]["results"]
        sources[0]["status"] = "partial"
        sources[1]["status"] = "permission_denied"
        with patch("entra_api.generate_entra_overviews", return_value=({}, None, False)):
            status, body, _ = self.post_defender(dict(form, defenderReads=json.dumps(reads)))
        self.assertEqual(status, 202)
        task_id = json.loads(body)["task_id"]
        doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
        text = "\n".join(p.text for p in doc.paragraphs)
        tables = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
        self.assertIn("Bulk email threshold", tables)
        # Appendix A was removed on 2026-12-16 (owner decision): the denied and partial sources are described in the body only.
        self.assertNotIn("The selected operator was denied access to this source.", text)
        self.assertNotIn("source coverage is incomplete", text)
        self.assertIn("Some configuration information is not available.", text)
        reads["payload"]["results"][0]["records"][0]["unapproved"] = "value"
        self.assertEqual(self.post_defender(dict(form, defenderReads=json.dumps(reads)))[0], 400)
        del reads["payload"]["results"][0]["records"][0]["unapproved"]
        sources[0]["records"] = [{"id": f"policy-{i}", "Name": f"Policy {i}"} for i in range(2001)]
        self.assertEqual(self.post_defender(dict(form, defenderReads=json.dumps(reads)))[0], 413)
        self.assertEqual(self.post_defender(dict(form, defenderReads="x" * (7 * 1024 * 1024 + 1)))[0], 413)

    def test_mail_flow_post_rejects_unverified_and_wrong_tenant_inputs(self):
        self.assertEqual(self.export_mail_flow(verified=False)[0], 400)
        self.assertEqual(self.export_mail_flow(authorized=False)[0], 403)
        self.assertEqual(self.export_mail_flow(tenant=OTHER_POLICY)[0], 400)
        self.assertFalse(self.metadata.items)
        self.assertFalse(self.blobs.files)

    def mailbox_export_form(self, records, *, status="ok", mixed=False, mail_flow=False):
        captured = "2026-11-26T08:00:00Z"
        selected = (["defaults"] if mixed else []) + ([MAIL_FLOW] if mail_flow else []) + [MAILBOXES]
        rows = [{"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}] if mixed else []
        reads = {"tenant": TENANT, "operatorId": POLICY, "mailboxes": status,
                 "sources": {"Get-EXOMailbox": {"capturedAt": captured, "records": records}}}
        if mail_flow:
            reads.update(transport="ok", organization="permission_denied")
            reads["sources"].update({
                "Get-TransportConfig": {"capturedAt": captured, "properties": {"AllowLegacyTLSClients": False}},
                "Get-OrganizationConfig": {"capturedAt": captured, "properties": None},
            })
        return {"projectTitle": "Mailbox baseline", "clientName": "Client", "selected": json.dumps(selected),
                "snapshot": json.dumps({"tenant": TENANT, "captured": captured, "rows": rows}),
                "exchangeReads": json.dumps(reads, ensure_ascii=False)}

    def post_mailboxes(self, form, *, verified=True):
        return asyncio.run(request(self.app, "POST", "generate", owner="operator", verified_exchange=verified,
                                   authorization="Bearer " + SECRET, form=form))

    def group_export_form(self, *, mailboxes=False, mail_flow=False, mixed=False):
        form = self.mailbox_export_form([{"DisplayName": "Fixture mailbox",
                                        "WhenChangedUTC": "2025-09-30T06:17:49Z"}], mixed=mixed, mail_flow=mail_flow)
        reads = json.loads(form["exchangeReads"])
        selected = json.loads(form["selected"])
        if not mailboxes:
            selected.remove(MAILBOXES)
            del reads["mailboxes"]
            del reads["sources"]["Get-EXOMailbox"]
        selected.append(GROUPS)
        distribution, unified, dynamic = exchange_config.GROUP_COMMANDS
        reads["groups"] = {command: "ok" for command in exchange_config.GROUP_COMMANDS}
        common = {"DisplayName": "Shared name", "Alias": "group", "PrimarySmtpAddress": "group@example.test",
                  "IsDirSynced": False, "EmailAddresses": ["SMTP:group@example.test", "smtp:alias@example.test"],
                  "WhenCreatedUTC": "2025-01-02T03:04:05.0123456Z"}
        records = {
            distribution: [dict(common, ExternalDirectoryObjectId=POLICY, Description=None,
                                RecipientTypeDetails="MailUniversalDistributionGroup"),
                           dict(common, ExternalDirectoryObjectId=OTHER_POLICY, Description="Security group",
                                RecipientTypeDetails="MailUniversalSecurityGroup")],
            unified: [dict(common, ExternalDirectoryObjectId=POLICY, Notes="Duplicate provider ID", AccessType="Public",
                           ResourceProvisioningOptions=[]),
                      dict(common, ExternalDirectoryObjectId=TENANT, Notes="Microsoft 365 description", AccessType="Private",
                           ResourceProvisioningOptions=["Team"])],
            dynamic: [dict(common, ExternalDirectoryObjectId=None, Guid=str(UUID(int=17)),
                           Notes="Dynamic group description", RecipientTypeDetails="DynamicDistributionGroup")],
        }
        reads["sources"].update({command: {"capturedAt": "2026-11-26T08:00:00Z", "records": group_records}
                                 for command, group_records in records.items()})
        form.update(projectTitle="Configuration baseline", selected=json.dumps(selected), exchangeReads=json.dumps(reads))
        return form

    def test_groups_report_selection_combinations_and_history(self):
        usage = {"llm_tokens_prompt": 100, "llm_tokens_completion": 25}
        cost = {"total_usd": .001, "total_myr": .004, "exchange_rate": 4}
        for mailboxes, mail_flow, mixed in ((False, False, False), (True, False, False), (False, True, False),
                                            (True, True, False), (True, True, True)):
            with self.subTest(mailboxes=mailboxes, mail_flow=mail_flow, mixed=mixed), patch(
                "m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture")
            ), patch("entra_api.generate_entra_overviews", return_value=({"Groups": "Fixture overview."}, usage, True)) as ai, \
                    patch("entra_api.lock_entra_cost", return_value=cost):
                status, payload, _ = self.post_mailboxes(self.group_export_form(
                    mailboxes=mailboxes, mail_flow=mail_flow, mixed=mixed))
                self.assertEqual(status, 202)
                task_id = json.loads(payload)["task_id"]
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                saved = json.loads(self.read(task_id)[1])
                self.assertEqual((saved["cost_metrics"], saved["cost_summary"]), (usage, cost))
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                code, docx, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(code, 200)
                self.assertEqual(self.blobs.files[self.metadata.items[task_id, task_id]["blobPath"]], docx)
                with zipfile.ZipFile(BytesIO(docx)) as archive:
                    self.assertIn("word/embeddings/Groups.xlsx", archive.namelist())
                    self.assertIn("word/media/groups_excel_icon.emf", archive.namelist())
                    self.assertNotIn("exel test.xlsx".encode("utf-16le"),
                                     archive.read("word/media/groups_excel_icon.emf"))
                    with zipfile.ZipFile(BytesIO(archive.read("word/embeddings/Groups.xlsx"))) as workbook:
                        self.assertFalse(any("vbaProject" in name or "externalLink" in name
                                             for name in workbook.namelist()))
                        shared = workbook.read("xl/sharedStrings.xml")
                        self.assertIn(b"Shared name", shared)
                        self.assertIn(b"Dynamic group description", shared)
                        self.assertIn(b"True", shared)
                doc = Document(BytesIO(docx))
                # Appendix A was removed on 2026-12-16 (owner decision): the whole document is client-facing.
                main = "\n".join(p.text for p in doc.paragraphs)
                self.assertNotIn("Below are the groups for Client.", main)
                self.assertIn("Fixture overview.\nThe available group information is in the embedded workbook.", main)
                self.assertIn("provides an overview of the Microsoft 365 environment for", main)
                self.assertIn("This document supports ongoing administration, troubleshooting, maintenance", main)
                self.assertEqual("Microsoft Entra ID" in main, mixed)
                self.assertEqual("All Mailboxes" in main, mailboxes)
                self.assertEqual("Mail Flow Settings" in main, mail_flow)
                self.assertIn("Some configuration information is not available.", main)
                for command in exchange_config.GROUP_COMMANDS:
                    self.assertNotIn(command, main)
                self.assertNotIn("Duplicate group records omitted", main)
                self.assertNotIn("Records:", main)
                self.assertFalse(any(t.cell(0, 0).text in ("Group name", "Group") for t in doc.tables))
                self.assertFalse(any("Groups inventory" in p.text or "Group properties" in p.text
                                     for p in doc.paragraphs if p.style.name == "Caption"))
                self.assertIn("The available group information is in the embedded workbook.", main)
                self.assertIn("Detailed Group Inventory", main)
                self.assertNotIn("Double-click the Groups.xlsx icon", main)
                self.assertNotIn("Download the DOCX", main)
                self.assertTrue(any("Groups" in link.xpath(".//w:t/text()")[0]
                                    for link in doc.element.body.xpath("./w:p/w:hyperlink") if link.xpath(".//w:t/text()")))
                if mailboxes:
                    self.assertFalse(any(t.cell(0, 0).text == "Display name" for t in doc.tables))
                    mailbox_rows = sheet_rows(embedded_workbook(docx, "All_Mailboxes.xlsx"))
                    self.assertEqual(mailbox_rows[1][-1], "2025-09-30T06:17:49Z")
                self.assertIn("Groups", ai.call_args.args[0])
                ai.assert_called_once()

    def test_a_gpt56_deployment_locks_its_own_cost_and_keeps_the_usage_by_deployment(self):
        # Microsoft 365 end to end with the AI provider replaced: the stored record is what the history page reads.
        usage = {"llm_tokens_prompt": 415, "llm_tokens_completion": 158}
        by_deployment = {"gpt-5.6-luna": {"requests": 1, "prompt_tokens": 415, "cached_tokens": 128, "cache_write_tokens": 64,
                                          "completion_tokens": 158, "reasoning_tokens": 0}}
        overviews = m365_final_config_agents.Overviews({"Groups": "Fixture overview."}, {"state": "ok", "reasons": {}, "requested": 1,
                                                                        "accepted": 1, "rejected": 0, "missing": 0,
                                                                        "unexpected": 0})
        overviews.llm_usage = by_deployment
        settings = {"exchangeRate": 4.45, "llmInput": 2.0, "llmCompletion": 8.0}  # no GPT-4.1 attestation needed
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture")), \
                patch("entra_api.generate_entra_overviews", return_value=(overviews, usage, False)), \
                patch("entra_api.load_pricing_settings", return_value=settings), \
                patch("entra_api.WRITER_DEPLOYMENT", "gpt-5.6-luna"):
            status, payload, _ = self.post_mailboxes(self.group_export_form(mailboxes=False, mail_flow=False, mixed=False))
            self.assertEqual(status, 202)
            task_id = json.loads(payload)["task_id"]
            saved = json.loads(self.read(task_id)[1])
        self.assertEqual(saved["cost_metrics"], usage)  # the stored token totals keep their existing shape
        summary = saved["cost_summary"]
        expected = (223 * 0.20 + 128 * 0.02 + 64 * 0.25 + 158 * 1.20) / 1e6
        self.assertAlmostEqual(summary["total_usd"], expected, places=6)
        self.assertEqual((summary["exchange_rate"], summary["deployment"]), (4.45, "gpt-5.6-luna"))
        self.assertEqual(summary["llm_models"][0]["rates"]["input"], 0.20)  # the applied rates are locked with the cost
        self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")

    def test_groups_coverage_status_and_limits_at_export_boundary(self):
        form = self.group_export_form()
        reads = json.loads(form["exchangeReads"])
        distribution, unified, dynamic = exchange_config.GROUP_COMMANDS
        for command, state in ((distribution, "empty"), (unified, "permission_denied"), (dynamic, "failed")):
            reads["sources"][command]["records"] = []
            reads["groups"][command] = state
        form["exchangeReads"] = json.dumps(reads)
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture")):
            status, payload, _ = self.post_mailboxes(form)
        self.assertEqual(status, 202)
        doc = Document(BytesIO(self.read(json.loads(payload)["task_id"], query=b"document=true")[1]))
        self.assertEqual(len(doc.tables), 3)  # Front matter and one compact status table.
        # Appendix A was removed on 2026-12-16 (owner decision): the whole document is client-facing.
        main = "\n".join(p.text for p in doc.paragraphs)
        # Adjacent statuses share one compact table, one | Status | value | row each.
        self.assertEqual([[cell.text for cell in row.cells] for row in doc.tables[2].rows],
                         [["Status", "No records"], ["Status", "Not available"], ["Status", "Not available"]])
        self.assertNotIn("Groups: empty (1)", main)

        form = self.group_export_form(mailboxes=True, mail_flow=True)
        reads = json.loads(form["exchangeReads"])
        with patch.object(entra_api, "MAX_EXCHANGE_RECORDS", 5):
            self.assertEqual(self.post_mailboxes(form)[0], 413)
        with patch.object(entra_api, "MAX_EXCHANGE_BYTES", 128):
            self.assertEqual(self.post_mailboxes(form)[0], 413)
        self.assertEqual(self.post_mailboxes(form, verified=False)[0], 400)
        reads["tenant"] = OTHER_POLICY
        self.assertEqual(self.post_mailboxes(dict(form, exchangeReads=json.dumps(reads)))[0], 400)
        reads["tenant"] = TENANT
        reads["sources"][distribution]["records"][0]["Members"] = ["fixture"]
        self.assertEqual(self.post_mailboxes(dict(form, exchangeReads=json.dumps(reads)))[0], 400)

    def alert_export_form(self, records=None, *, state="ok", excluded=None, others=(), mixed=False):
        """Live Alert Policies payload as the Next.js proxy forwards it after the verified IPPS read."""
        captured = "2026-12-09T07:11:32.3549500Z"
        if records is None:
            records = [
                {"Guid": "aaaaaaaa-0000-4000-8000-00000000000a", "Name": "Reply-all storm detected", "Category": "MailFlow",
                 "Severity": "Low", "Disabled": False, "IsSystemRule": True, "ThreatType": "MailFlow", "Comment": "",
                 "Filter": None, "Operation": ["ReplyAllStorm"], "AggregationType": "None", "Threshold": None,
                 "TimeWindow": None, "NotificationEnabled": False, "NotifyUser": ["TenantAdmins"],
                 "WhenChangedUTC": "2025-09-30T06:17:49.0000000Z"},
                {"Guid": "bbbbbbbb-0000-4000-8000-00000000000b", "Name": "Messages have been delayed", "Category": "MailFlow",
                 "Severity": "High", "Disabled": False, "IsSystemRule": False, "ThreatType": "MailFlow",
                 "Comment": "Custom delay notice", "Filter": "Fixture filter", "Operation": [], "AggregationType": "SimpleAggregation",
                 "Threshold": 100, "TimeWindow": 60, "NotificationEnabled": True,
                 "NotifyUser": ["alerts@example.test", "ops@example.test"], "WhenChangedUTC": "2026-01-02T03:04:05Z"},
            ]
        excluded = excluded or {"otherCategory": 90, "disabled": 1, "unclassified": 0}
        selected = (["defaults"] if mixed else []) + list(others) + [ALERTS]
        rows = [{"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}] if mixed else []
        reads = {"tenant": TENANT, "operatorId": POLICY, "alertPolicies": state, "sources": {"Get-ProtectionAlert": {
            "capturedAt": captured, "records": records, "policiesRead": len(records) + sum(excluded.values()),
            "excluded": excluded}}}
        if MAIL_FLOW in others:
            reads.update(transport="ok", organization="permission_denied")
            reads["sources"].update({
                "Get-TransportConfig": {"capturedAt": captured, "properties": {"AllowLegacyTLSClients": False}},
                "Get-OrganizationConfig": {"capturedAt": captured, "properties": None},
            })
        if MAILBOXES in others:
            reads["mailboxes"] = "ok"
            reads["sources"]["Get-EXOMailbox"] = {"capturedAt": captured, "records": [
                {"DisplayName": "Fixture mailbox", "WhenChangedUTC": "2025-09-30T06:17:49Z"}]}
        return {"projectTitle": "Alert baseline", "clientName": "Client", "selected": json.dumps(selected),
                "snapshot": json.dumps({"tenant": TENANT, "captured": captured, "rows": rows}),
                "exchangeReads": json.dumps(reads, ensure_ascii=False)}

    def test_alert_policies_live_report_selection_combinations(self):
        usage = {"llm_tokens_prompt": 100, "llm_tokens_completion": 25}
        cost = {"total_usd": .001, "total_myr": .004, "exchange_rate": 4}
        for others, mixed in (((), False), ((MAIL_FLOW,), False), ((MAILBOXES, MAIL_FLOW), False),
                              ((MAILBOXES, MAIL_FLOW), True)):
            with self.subTest(others=others, mixed=mixed), patch(
                "m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture")
            ), patch("entra_api.generate_entra_overviews", return_value=({}, usage, True)) as ai, \
                    patch("entra_api.lock_entra_cost", return_value=cost):
                status, payload, _ = self.post_mailboxes(self.alert_export_form(others=others, mixed=mixed))
                self.assertEqual(status, 202)
                task_id = json.loads(payload)["task_id"]
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                code, docx, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(code, 200)
                self.assertIn("Alert Policies", ai.call_args.args[0])
                doc = Document(BytesIO(docx))
                table = next(t for t in doc.tables if t.cell(0, 0).text == "Alert name")
                self.assertEqual([tuple(c.text for c in row.cells) for row in table.rows], [
                    ("Alert name", "Severity", "Status", "Type", "Last modified"),
                    ("Reply-all storm detected", "Low", "Active", "System", "30 Sep 2025, 06:17:49 UTC"),
                    ("Messages have been delayed", "High", "Active", "Custom", "02 Jan 2026, 03:04:05 UTC"),
                ])
                self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
                self.assertIsNotNone(table._tbl.tblPr.find(qn("w:tblBorders")))
                self.assertEqual(table.rows[0].cells[0]._tc.xpath("./w:tcPr/w:shd/@w:fill"), ["4472C4"])
                headings = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading")]
                exchange = [h.split(" ", 1)[1] for h in headings if h.split(" ", 1)[0].startswith(("3.", "4."))]
                expected = [label for key, label in ((MAILBOXES, "All Mailboxes"), (ALERTS, "Alert Policies"))
                            if key in (*others, ALERTS)]
                self.assertEqual([h for h in exchange if h in ("All Mailboxes", "Alert Policies", "Mail Flow Settings")],
                                 expected + (["Mail Flow Settings"] if MAIL_FLOW in others else []))
                # Policies are numbered Heading 3 subsections of Alert Policies, numbered from the selection, and appear
                # in the clickable TOC. Notification stays an unnumbered Heading 5 outside the TOC.
                prefix = f"{4 if mixed else 3}.{2 if MAILBOXES in others else 1}"
                self.assertIn(f"{prefix} Alert Policies", headings)
                policy_paragraphs = [p for p in doc.paragraphs if p.style.name.startswith("Heading") and p.text.endswith((" Reply-all storm detected",
                                                                                   " Messages have been delayed"))]
                self.assertEqual([(p.text, p.style.name) for p in policy_paragraphs], [
                    (f"{prefix}.1 Reply-all storm detected", "Heading 3"), (f"{prefix}.2 Messages have been delayed", "Heading 3")])
                links = doc.element.body.xpath("./w:p/w:hyperlink")
                toc = {"".join(link.xpath(".//w:t/text()")): link.get(qn("w:anchor")) for link in links}
                for paragraph in policy_paragraphs:
                    self.assertEqual(toc[paragraph.text], paragraph._p.xpath("./w:bookmarkStart/@w:name")[0])
                self.assertEqual({p.style.name for p in doc.paragraphs if p.text == "Notification"}, {"Heading 5"})
                self.assertFalse(any("Notification" in label for label in toc))
                self.assertEqual(list(toc), [p.text for p in doc.paragraphs if p.style.name in ("Heading 1", "Heading 2", "Heading 3")])
                details = [tuple(c.text for c in row.cells) for t in doc.tables for row in t.rows]
                # Policy status and notification status stay separate settings.
                self.assertIn(("Disabled", "False"), details)
                self.assertIn(("Enabled", "True"), details)
                self.assertIn(("Enabled", "False"), details)
                self.assertEqual(headings.count("Notification"), 2)
                for row in (("Policy Type", "Custom"), ("Condition", "Fixture filter"), ("Condition", "Not set"),
                            ("Time Window Minutes", "60"), ("Threshold", "Not set"), ("Recipients", "ops@example.test"),
                            ("Operations", "None"), ("Comment", "None"), ("Category", "Mail flow"), ("Threat Type", "Mail flow"),
                            ("Aggregation Type", "When the activity reaches the threshold in the time window"),
                            ("Last Modified Time", "30 Sep 2025, 06:17:49 UTC"),
                            # Not described by Microsoft: shown as returned.
                            ("Recipients", "TenantAdmins")):
                    self.assertIn(row, details)
                cells = [c.text for t in doc.tables for row in t.rows for c in row.cells]
                self.assertNotIn("aaaaaaaa-0000-4000-8000-00000000000a", cells)
                self.assertNotIn("Description", [row[0] for row in details])
                # Appendix A was removed on 2026-12-16 (owner decision): the scope is stated in the client-facing introduction;
                # the source, timestamp and selection notes are not printed.
                main = "\n".join(p.text for p in doc.paragraphs)
                self.assertEqual("Microsoft Entra ID" in main, mixed)
                self.assertIn("Below are the active Mail Flow alert policies for Client.", main)
                self.assertNotIn("Get-ProtectionAlert", main)
                for internal in ("Delegated Security & Compliance PowerShell", "The command returned 93 alert policies",
                                 "IsSystemRule", "WhenChangedUTC", "Appendix"):
                    self.assertNotIn(internal, main)

    def test_alert_policies_live_scope_states_and_limits(self):
        operator = exchange_config.VerifiedExchangeOperator(UUID(TENANT), UUID(POLICY))
        excluded = {"otherCategory": 3, "disabled": 0, "unclassified": 0}

        def source(records, **counts):
            values = dict(excluded, **counts)
            return {"capturedAt": "2026-12-09T07:11:32Z", "records": records,
                    "policiesRead": len(records) + sum(values.values()), "excluded": values}

        def normalize(records, status="captured", **counts):
            return exchange_config.normalize_alert_policy_result(source(records, **counts), status,
                                                                 verified_operator=operator).results[0]

        active = {"Guid": "aaaaaaaa-0000-4000-8000-00000000000a", "Name": "Active", "Category": "MailFlow", "Disabled": False}
        # Disabled MailFlow policies and other categories are never accepted as report records.
        for record in (dict(active, Disabled=True), dict(active, Category="ThreatManagement"), dict(active, Disabled=None),
                       dict(active, Category=None), {k: v for k, v in active.items() if k != "Category"},
                       dict(active, Description="unmapped"), dict(active, CreatedBy="unmapped")):
            with self.subTest(record=record), self.assertRaises(exchange_config.ExchangeValidationError):
                normalize([record])
        # Empty: no active MailFlow policy among the policies read.
        empty = normalize([], disabled=2)
        self.assertEqual((empty.status, empty.records), ("empty", ()))
        self.assertIn("returned 5 alert policies. None is an active MailFlow policy. "
                      "Excluded: 3 in other categories, 2 disabled MailFlow policies.", empty.coverage)
        self.assertEqual(normalize([], "empty", otherCategory=0).status, "empty")
        # Missing and null properties stay distinct; missing makes the result partial.
        partial = normalize([dict(active, Severity=None, WhenChangedUTC=None, NotifyUser=None, Threshold="3")])
        self.assertEqual(partial.status, "partial")
        record = partial.records[0]
        self.assertIsNone(record["severity"])
        self.assertIsNone(record["lastModifiedTime"])
        self.assertEqual(record["notification"], {"recipients": None})
        self.assertNotIn("threshold", record)
        self.assertNotIn("comment", record)
        self.assertIn("Missing properties: AggregationType (1)", partial.coverage)
        self.assertIn("Invalid properties: Threshold (1).", partial.coverage)
        unclassified = normalize([dict(active, **{name: None for name in exchange_config.ALERT_WIRE_FIELDS
                                                  if name not in ("Category", "Disabled")})], unclassified=1)
        self.assertEqual(unclassified.status, "partial")
        self.assertIn("Policies whose Category or Disabled value could not be classified: 1.", unclassified.coverage)
        for status in ("permission_denied", "unavailable", "retrieval_failed"):
            with self.subTest(status=status):
                result = normalize([], status, otherCategory=0)
                self.assertEqual((result.status, result.records), (status, ()))
                self.assertNotIn("Excluded:", result.coverage)
        with self.assertRaises(exchange_config.ExchangeValidationError):
            normalize([active], "permission_denied")
        stopped = normalize([active], "partial")
        self.assertEqual((stopped.status, len(stopped.records)), ("partial", 1))
        self.assertIn("Collection coverage is incomplete.", stopped.coverage)
        broken = source([active])
        broken["policiesRead"] += 1
        with self.assertRaises(exchange_config.ExchangeValidationError):
            exchange_config.normalize_alert_policy_result(broken, "captured", verified_operator=operator)

        # Export boundary: record limit, payload limit, unverified and wrong-tenant requests.
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture")):
            status, payload, _ = self.post_mailboxes(self.alert_export_form([], state="permission_denied",
                                                                            excluded={"otherCategory": 0, "disabled": 0,
                                                                                      "unclassified": 0}))
        self.assertEqual(status, 202)
        doc = Document(BytesIO(self.read(json.loads(payload)["task_id"], query=b"document=true")[1]))
        self.assertFalse(any(t.cell(0, 0).text == "Alert name" for t in doc.tables))
        self.assertIn("Not available", status_values(doc))
        form = self.alert_export_form(others=(MAILBOXES,))
        with patch.object(entra_api, "MAX_EXCHANGE_RECORDS", 2):
            status, body, _ = self.post_mailboxes(form)
            self.assertEqual(status, 413)
            self.assertIn(b"Alert Policies", body)
        with patch.object(entra_api, "MAX_EXCHANGE_BYTES", 128):
            self.assertEqual(self.post_mailboxes(form)[0], 413)
        self.assertEqual(self.post_mailboxes(form, verified=False)[0], 400)
        reads = json.loads(form["exchangeReads"])
        reads["tenant"] = OTHER_POLICY
        self.assertEqual(self.post_mailboxes(dict(form, exchangeReads=json.dumps(reads)))[0], 400)
        reads["tenant"] = TENANT
        del reads["alertPolicies"]
        self.assertEqual(self.post_mailboxes(dict(form, exchangeReads=json.dumps(reads)))[0], 400)

    def test_groups_windows_worker_uses_read_only_commands_and_verified_session(self):
        powershell = which("powershell.exe")
        if not powershell:
            self.skipTest("Windows PowerShell worker is unavailable.")
        fixtures = r"""
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline {
    param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting)
    if ($AccessToken -cne 'fixture-bearer' -or $UserPrincipalName -cne 'fixture@example.test' -or
        ($CommandName -join ',') -cne 'Get-DistributionGroup,Get-UnifiedGroup,Get-DynamicDistributionGroup') {
        throw 'Unexpected read scope.'
    }
    $script:connected = $true
}
function Get-ConnectionInformation {
    if ($script:connected) {
        $tenant = if ($pilot.mode -eq 'wrong-tenant') { 'other' } else { $pilot.tenant }
        [pscustomobject]@{State='Connected'; TokenStatus='Active'; IsEopSession=$false;
            CertificateAuthentication=$false; TenantID=$tenant}
    }
}
function Disconnect-ExchangeOnline { param([switch]$Confirm) $script:connected = $false }
function Get-DistributionGroup {
    [CmdletBinding()] param([int]$ResultSize)
    if ($ResultSize -ne 2001) { throw 'Missing record-shape guard.' }
    if ($pilot.mode -eq 'limit') {
        for ($i = 0; $i -lt 2001; $i++) { [pscustomobject]@{DisplayName="Fixture group $i"} }
        return
    }
    if ($pilot.mode -eq 'description') {
        # Get-DistributionGroup documents Description as a multi-valued string property.
        $lines = [Collections.ArrayList]::new(); [void]$lines.Add('Line one'); [void]$lines.Add('Line two')
        $single = [Collections.Generic.List[string]]::new(); $single.Add('Only line')
        $mixed = [Collections.ArrayList]::new(); [void]$mixed.Add('Text'); [void]$mixed.Add(5)
        foreach ($value in @($lines, $single, [Collections.ArrayList]::new(), $mixed)) {
            [pscustomobject]@{DisplayName='Description fixture'; Description=$value}
        }
        return
    }
    [pscustomobject]@{DisplayName='Distribution fixture'; IsDirSynced=$false; Description=$null;
        RecipientTypeDetails='MailUniversalDistributionGroup'; PrimarySmtpAddress='fixture@example.test';
        EmailAddresses=@('SMTP:fixture@example.test','smtp:alias@example.test','X500:fixture');
        WhenCreatedUTC=[datetime]::new(2025, 1, 2, 3, 4, 5); Members=@('omitted-member')}
    if ($pilot.mode -eq 'partial') { throw 'private interruption' }
}
function Get-UnifiedGroup {
    [CmdletBinding()] param([int]$ResultSize)
    if ($ResultSize -ne 2001) { throw 'Missing record-shape guard.' }
    if ($pilot.mode -eq 'partial') {
        $errorRecord = [Management.Automation.ErrorRecord]::new([UnauthorizedAccessException]::new('private denial'),
            'Fixture', [Management.Automation.ErrorCategory]::PermissionDenied, $null)
        $PSCmdlet.ThrowTerminatingError($errorRecord)
    }
    $options = [Collections.ArrayList]::new()
    [void]$options.Add('Team')
    if ($pilot.mode -eq 'dynamic') {
        foreach ($value in @($true, $false, $null, 'True', 1)) {
            [pscustomobject]@{DisplayName='Dynamic value fixture'; IsMembershipDynamic=$value}
        }
        [pscustomobject]@{DisplayName='Missing dynamic fixture'}
        return
    }
    [pscustomobject]@{DisplayName='Unified fixture'; AccessType='Private'; Notes='Description fixture';
        ResourceProvisioningOptions=$options; IsMembershipDynamic=$false}
}
function Get-DynamicDistributionGroup {
    [CmdletBinding()] param([int]$ResultSize)
    if ($ResultSize -ne 2001) { throw 'Missing record-shape guard.' }
    if ($pilot.mode -eq 'partial') { return }
    [pscustomobject]@{DisplayName='Dynamic fixture'; Notes='Dynamic description'}
}
"""
        distribution, unified, dynamic = exchange_config.GROUP_COMMANDS
        for mode in ("ok", "partial", "wrong-tenant", "limit", "description", "dynamic"):
            with self.subTest(mode=mode):
                proc = run_exchange_worker_fixture(powershell, fixtures, {
                    "token": "fixture-bearer", "tenant": TENANT, "operator": "fixture@example.test",
                    "categories": [GROUPS], "mode": mode,
                })
                self.assertNotRegex(proc.stdout + proc.stderr, rb"fixture-bearer|private (interruption|denial)|omitted-member")
                result = json.loads(proc.stdout.decode("utf-8-sig"))
                self.assertTrue(result["disconnected"])
                if mode == "wrong-tenant":
                    self.assertFalse(result["tenantMatch"])
                    self.assertEqual(result["reads"], {})
                    continue
                expected = {"ok": ["ok", "ok", "ok"], "partial": ["partial", "permission_denied", "empty"],
                            "limit": ["limit_exceeded", "ok", "ok"], "description": ["ok", "ok", "ok"],
                            "dynamic": ["ok", "ok", "ok"]}
                self.assertEqual([result["groups"][command] for command in exchange_config.GROUP_COMMANDS], expected[mode])
                if mode == "description":
                    self.assertEqual([row["Description"] for row in result["reads"][distribution]["records"]],
                                     [["Line one", "Line two"], ["Only line"], [], {"invalidType": True}])
                    continue
                if mode == "dynamic":
                    rows = result["reads"][unified]["records"]
                    # The actual Boolean is projected; null stays null, other types are invalid, absence stays absent.
                    self.assertEqual([row.get("IsMembershipDynamic", "absent") for row in rows],
                                     [True, False, None, "True", {"invalidType": True}, "absent"])
                    self.assertNotIn("IsMembershipDynamic", result["reads"][distribution]["records"][0])
                    self.assertNotIn("IsMembershipDynamic", result["reads"][dynamic]["records"][0])
                    continue
                if mode == "limit":
                    self.assertEqual(result["reads"][distribution]["records"], [])
                    continue
                row, = result["reads"][distribution]["records"]
                self.assertFalse(row["IsDirSynced"])
                self.assertIsNone(row["Description"])
                self.assertNotIn("Alias", row)
                self.assertEqual(row["EmailAddresses"], ["SMTP:fixture@example.test", "smtp:alias@example.test"])
                self.assertEqual(row["WhenCreatedUTC"], "2025-01-02T03:04:05.0000000Z")
                if mode == "ok":
                    self.assertEqual(result["reads"][unified]["records"][0]["AccessType"], "Private")
                    self.assertEqual(result["reads"][unified]["records"][0]["ResourceProvisioningOptions"], ["Team"])
                    self.assertIs(result["reads"][unified]["records"][0]["IsMembershipDynamic"], False)
                    self.assertEqual(result["reads"][dynamic]["records"][0]["DisplayName"], "Dynamic fixture")

    def test_mailbox_inventory_docx_and_history(self):
        records = [{"ExternalDirectoryObjectId": str(UUID(int=i + 1)), "DisplayName": f"Mailbox {i} \u6771",
                    "PrimarySmtpAddress": f"mailbox{i}@example.test", "RecipientTypeDetails": "UserMailbox",
                    "ArchiveStatus": "Active", "WhenChangedUTC": "2025-09-30T06:17:49.1234567Z"} for i in range(140)]
        records[0].update(DisplayName="", ArchiveStatus=None, WhenChangedUTC=None)
        del records[0]["RecipientTypeDetails"]
        del records[1]["WhenChangedUTC"]
        for index, invalid in enumerate(("2025-02-30T06:17:49Z", "2025-09-30T06:17:49", "2025-09-30T06:17:49+02:00",
                                         {"invalidType": True}), 2):
            records[index]["WhenChangedUTC"] = invalid
        records[6]["WhenChangedUTC"] = "2025-10-01T15:30:45+00:00"
        records.append(records[6].copy())
        metrics = {"llm_tokens_prompt": 100, "llm_tokens_completion": 25}
        summary = {"total_usd": .001, "total_myr": .004, "exchange_rate": 4}
        for mixed, mail_flow in ((False, False), (True, True)):
            with self.subTest(mixed=mixed), patch("entra_api.generate_entra_overviews",
                    return_value=({"All Mailboxes": "Fixture mailbox overview."}, metrics, True)) as ai, \
                    patch("entra_api.lock_entra_cost", return_value=summary):
                status, body, _ = self.post_mailboxes(self.mailbox_export_form(records, status="partial", mixed=mixed, mail_flow=mail_flow))
                self.assertEqual(status, 202)
                task_id = json.loads(body)["task_id"]
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                self.assertEqual(json.loads(self.read(task_id)[1])["cost_summary"], summary)
                status, docx, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(status, 200)
                doc = Document(BytesIO(docx))
                headings = ["Display name", "Email address", "Recipient type", "Archive status", "Last modified time"]
                # Every record is in All_Mailboxes.xlsx; the Word body has no mailbox table.
                self.assertFalse(any(t.rows[0].cells[0].text == "Display name" for t in doc.tables))
                rows = sheet_rows(embedded_workbook(docx, "All_Mailboxes.xlsx"))
                self.assertEqual(rows[0], headings)
                self.assertEqual(len(rows), 141)
                self.assertEqual(rows[1], ["None", "mailbox0@example.test", "Not available", "Not set", "Not available"])
                self.assertEqual([rows[i][-1] for i in range(2, 7)], ["Not available"] * 5)
                self.assertEqual(rows[7][-1], "2025-10-01T15:30:45Z")
                self.assertEqual(rows[-1][0], "Mailbox 139 \u6771")
                self.assertEqual(rows[-1][-1], "2025-09-30T06:17:49Z")
                paragraphs = "\n".join(p.text for p in doc.paragraphs)
                # Appendix A was removed on 2026-12-16 (owner decision): the incomplete inventory is marked in the body;
                # row-level notes and the source timestamp are not printed.
                self.assertIn("Some configuration information is not available.", paragraphs)
                for internal in ("The mailbox read stopped before completion.", "duplicate rows omitted",
                                 "WhenChangedUTC", "Get-EXOMailbox"):
                    self.assertNotIn(internal, paragraphs)
                self.assertEqual("Microsoft Entra ID" in paragraphs, mixed)
                self.assertEqual("Mail Flow Settings" in paragraphs, mail_flow)
                ai.assert_called_once_with((("Security Defaults", "Mail Flow Settings") if mixed else ()) + ("All Mailboxes",))

    def test_mailbox_inventory_denied_empty_and_unavailable(self):
        for state, description in (("permission_denied", "lacks access to this command"),
                                   ("empty", "returned no mailboxes"), ("unavailable", "unavailable in the current session")):
            with self.subTest(state=state):
                status, body, _ = self.post_mailboxes(self.mailbox_export_form([], status=state))
                self.assertEqual(status, 202)
                task_id = json.loads(body)["task_id"]
                doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
                self.assertEqual(len(doc.tables), 3)  # Front matter and one compact status table.
                self.assertEqual(status_values(doc), [{"permission_denied": "Not available", "empty": "No records",
                                                       "unavailable": "Not available"}[state]])
                # Appendix A was removed on 2026-12-16 (owner decision): the status table carries the client-facing state; the source note is not printed.
                self.assertNotIn(description, "\n".join(p.text for p in doc.paragraphs))

    def test_mailbox_worker_preserves_zoned_datetimes_in_export(self):
        powershell = which("powershell.exe")
        if not powershell:
            self.skipTest("Windows PowerShell worker is unavailable.")
        fixtures = r"""
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline {
    param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting)
    if ($AccessToken -cne 'fixture-bearer' -or ($CommandName -join ',') -cne 'Get-EXOMailbox') { throw 'Invalid fixture scope.' }
    $script:connected = $true
}
function Get-ConnectionInformation {
    if ($script:connected) {
        [pscustomobject]@{State='Connected'; TokenStatus='Active'; IsEopSession=$false;
            CertificateAuthentication=$false; TenantID=$pilot.tenant}
    }
}
function Disconnect-ExchangeOnline { param([switch]$Confirm) $script:connected = $false }
function Get-EXOMailbox {
    [CmdletBinding()]param([string[]]$Properties, [int]$ResultSize)
    if (($Properties -join ',') -cne 'ArchiveStatus,WhenChangedUTC' -or $ResultSize -ne 2001) { throw 'Invalid fixture query.' }
    if ($pilot.fixtureShape -eq 'live') {
        $noOffset = [datetime]::ParseExact('2025-09-30T06:17:49.1234567', 'yyyy-MM-ddTHH:mm:ss.fffffff',
            [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::None)
        if ($noOffset.Kind -ne [DateTimeKind]::Unspecified) { throw 'Invalid fixture kind.' }
        for ($i = 0; $i -lt 19; $i++) {
            $stamp = if ($i -lt 10) { $noOffset.AddSeconds($i) } else { $null }
            [pscustomobject]@{PrimarySmtpAddress="row$i@example.test"; WhenChangedUTC=$stamp}
        }
        return
    }
    # The installed EXO converter can emit this kind after parsing a zoned, whole-second value.
    $localDate = [datetimeoffset]::Parse('2025-09-30T14:17:49+08:00').LocalDateTime
    $utcDate = [datetime]::new(2025, 9, 30, 6, 17, 50, [DateTimeKind]::Utc).AddTicks(1234567)
    [pscustomobject]@{PrimarySmtpAddress='local@example.test'; WhenChangedUTC=$localDate}
    [pscustomobject]@{PrimarySmtpAddress='utc@example.test'; WhenChangedUTC=$utcDate}
    [pscustomobject]@{PrimarySmtpAddress='null@example.test'; WhenChangedUTC=$null}
    [pscustomobject]@{PrimarySmtpAddress='absent@example.test'}
    [pscustomobject]@{PrimarySmtpAddress='invalid@example.test'; WhenChangedUTC='invalid date'}
}
"""
        for shape, mixed in (("live", False), ("edges", True)):
            with self.subTest(shape=shape):
                proc = run_exchange_worker_fixture(powershell, fixtures, {
                    "token": "fixture-bearer", "tenant": TENANT, "operator": "operator@example.test",
                    "categories": [MAILBOXES], "fixtureShape": shape,
                }, timeout=15)
                self.assertNotIn(b"fixture-bearer", proc.stdout + proc.stderr)
                result = json.loads(proc.stdout.decode("utf-8-sig"))
                self.assertEqual(result["mailboxes"], "ok")
                self.assertTrue(result["disconnected"])
                self.assertNotIn("timestampDiagnostics", result)
                records = result["reads"]["Get-EXOMailbox"]["records"]
                if shape == "live":
                    utc_clocks = [f"2025-09-30T06:17:{seconds}" for seconds in range(49, 59)]
                    self.assertEqual([row["WhenChangedUTC"] for row in records],
                                     [clock + ".1234567Z" for clock in utc_clocks] + [None] * 9)
                    expected_cells = [clock + "Z" for clock in utc_clocks] + ["Not available"] * 9
                else:
                    self.assertEqual(records[0]["WhenChangedUTC"], "2025-09-30T06:17:49.0000000Z")
                    self.assertEqual(records[1]["WhenChangedUTC"], "2025-09-30T06:17:50.1234567Z")
                    self.assertIsNone(records[2]["WhenChangedUTC"])
                    self.assertNotIn("WhenChangedUTC", records[3])
                    self.assertEqual(records[4]["WhenChangedUTC"], {"invalidType": True})
                    expected_cells = ["2025-09-30T06:17:49Z", "2025-09-30T06:17:50Z"] + ["Not available"] * 3
                status, body, _ = self.post_mailboxes(self.mailbox_export_form(records, mixed=mixed, mail_flow=mixed))
                self.assertEqual(status, 202)
                task_id = json.loads(body)["task_id"]
                docx = self.read(task_id, query=b"document=true")[1]
                rows = sheet_rows(embedded_workbook(docx, "All_Mailboxes.xlsx"))
                self.assertEqual([row[-1] for row in rows[1:]], expected_cells)

    def test_mailbox_inventory_enforces_limits_scope_and_allowlist(self):
        exact_limit = [{"ExternalDirectoryObjectId": str(UUID(int=i + 1)), "DisplayName": "Mailbox",
                        "WhenChangedUTC": "2025-09-30T06:17:49Z"} for i in range(2000)]
        exact_limit[0]["WhenChangedUTC"] = None
        form = self.mailbox_export_form(exact_limit)
        _, snapshot = entra_api.prepare_exchange_export(form["projectTitle"], form["clientName"], form["selected"],
                                                        form["snapshot"], None, form["exchangeReads"])
        self.assertEqual(len(snapshot.results[0].records), 2000)
        self.assertIsNone(snapshot.results[0].records[0]["lastModifiedTime"])
        for records, mail_flow in ((exact_limit + [{"DisplayName": "Extra"}], False), (exact_limit, True)):
            status, body, _ = self.post_mailboxes(self.mailbox_export_form(records, mail_flow=mail_flow))
            self.assertEqual(status, 413)
            self.assertIn(b"All Mailboxes", body)
        self.assertEqual(self.post_mailboxes(self.mailbox_export_form([{"DisplayName": "Fixture", "Subject": "extra"}]))[0], 400)
        self.assertEqual(self.post_mailboxes(self.mailbox_export_form([{"DisplayName": "Fixture"}]), verified=False)[0], 400)
        wrong_scope = self.mailbox_export_form([])
        wrong_scope["selected"] = json.dumps([MAILBOXES, ALERTS])
        self.assertEqual(self.post_mailboxes(wrong_scope)[0], 400)
        with patch.object(entra_api, "MAX_EXCHANGE_BYTES", 64):
            self.assertEqual(self.post_mailboxes(self.mailbox_export_form([]))[0], 413)
        self.assertFalse(self.metadata.items)

    def test_shared_task_renders_exchange_only_and_mixed_reports(self):
        captured = datetime(2026, 11, 25, tzinfo=timezone.utc)
        exchange = exchange_config.normalize_mail_flow_results([
            exchange_config.MailFlowRead("Get-TransportConfig", captured, "captured", {
                "SmtpClientAuthenticationDisabled": False, "AllowLegacyTLSClients": True,
            }),
            exchange_config.MailFlowRead("Get-OrganizationConfig", captured, "permission_denied"),
        ], verified_operator=exchange_config.VerifiedExchangeOperator(UUID(TENANT), UUID(POLICY)))
        entra = [("Security Defaults", "", {"status": "captured", "data": {"isEnabled": False}})]
        for index, sections in enumerate(([], entra), 1):
            with self.subTest(services=index):
                task_id = f"entra-{index:032x}"
                self.metadata.create_item({
                    "id": task_id, "taskId": task_id, "owner": "operator", "tenantId": TENANT,
                    "documentType": ENTRA_DOCUMENT_TYPE, "state": "pending", "ttl": -1, "environment": "production",
                    "filename": "Configuration baseline", "createdAt": captured.isoformat(),
                })
                entra_api._tasks[task_id] = entra_api.EntraTask("operator", entra_api.time.monotonic() + 60)
                labels = ("Security Defaults",) if sections else ()
                entra_api.build_task_document(task_id, ("Configuration baseline", "Client", TENANT,
                    captured, sections, None), labels, (self.metadata, self.blobs), exchange=exchange)
                status, body, _ = self.read(task_id, query=b"document=true")
                self.assertEqual(status, 200)
                self.assertEqual(self.read(task_id, owner="other", query=b"document=true")[0], 404)
                self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
                doc = Document(BytesIO(body))
                paragraphs = "\n".join(p.text for p in doc.paragraphs)
                # Appendix A was removed on 2026-12-16 (owner decision): the source and its notes are not printed.
                self.assertNotIn(exchange_config.LIVE_MAIL_FLOW_SOURCE, paragraphs)
                self.assertNotIn("The selected operator lacks access to this command.", paragraphs)
                self.assertEqual("Microsoft Entra ID" in paragraphs, bool(sections))
                self.assertTrue(any("Smtp Client Authentication Disabled" in cell.text
                                    for table in doc.tables for row in table.rows for cell in row.cells))

    def test_shared_task_rejects_unverified_or_wrong_tenant_exchange(self):
        captured = datetime(2026, 11, 25, tzinfo=timezone.utc)
        reads = [
            exchange_config.MailFlowRead("Get-TransportConfig", captured, "permission_denied"),
            exchange_config.MailFlowRead("Get-OrganizationConfig", captured, "permission_denied"),
        ]
        for operator in (None, exchange_config.VerifiedExchangeOperator(UUID(OTHER_POLICY), UUID(POLICY))):
            with self.subTest(operator=operator):
                exchange = exchange_config.normalize_mail_flow_results(reads, verified_operator=operator)
                task_id = "entra-" + "f" * 32
                entra_api._tasks[task_id] = entra_api.EntraTask("operator", entra_api.time.monotonic() + 60)
                with patch("entra_api.build_m365_report") as render:
                    entra_api.build_task_document(task_id, ("Configuration baseline", "Client", TENANT,
                        captured, [], None), (), (self.metadata, self.blobs), exchange=exchange)
                    render.assert_not_called()
                self.assertEqual(entra_api._tasks[task_id].status, "failed")
                self.assertFalse(self.blobs.files)

    def test_export_selected_policy_and_partial_domain(self):
        rows = [
            {"category": "policies", "id": POLICY,
             "result": {"status": "captured", "data": {"id": POLICY, "displayName": "Selected policy",
                        "conditions": {"users": {"excludeUsers": ["abc"]}}, "grantControls": {"operator": "OR"}}}},
            {"category": "domains", "id": "example.com",
             "result": {"status": "partial", "message": "DNS records denied.",
                        "data": {"id": "example.com", "isVerified": True}}},
        ]
        status, content = self.export(["policies/" + POLICY, "domains"], rows)
        self.assertEqual(status, 202)
        task_id = json.loads(content)["task_id"]
        self.assertRegex(task_id, r"^entra-[a-f0-9]{32}$")
        self.assertEqual(json.loads(self.read(task_id)[1])["status"], "completed")
        status, content, headers = self.read(task_id, query=b"document=true&filename=Client%20Baseline.docx")
        self.assertEqual(status, 200)
        self.assertIn(b"Client%20Baseline.docx", headers[b"content-disposition"])
        self.assertEqual(headers[b"cache-control"], b"no-store")
        doc = Document(BytesIO(content))
        paras = "\n".join(p.text for p in doc.paragraphs)
        cells = [c.text for table in doc.tables for row in table.rows for c in row.cells]
        self.assertIn("Selected policy", paras)
        # Appendix A was removed on 2026-12-16 (owner decision): the collection method is not printed.
        self.assertNotIn("Configuration was read from Microsoft Graph", paras)
        self.assertNotIn("DNS records denied", paras)  # Appendix A was removed on 2026-12-16 (owner decision): the status message is not printed.
        self.assertIn("3.1.1.5 Grant Access", paras)
        self.assertIn("3.1.1.1.2 Excluded Users", paras)
        self.assertIn("For multiple controls", cells)
        self.assertIn("Require one of the selected controls", cells)
        self.assertIn("abc", cells)
        self.assertIn("Verification status", cells)
        self.assertIn("Verified", cells)
        self.assertNotIn("Security Defaults", paras)

    def test_formatted_output_covers_all_categories_and_preserves_values(self):
        rows = list(representative_rows())
        status, payload = self.export(list(dict.fromkeys(row["category"] for row in rows)), rows)
        self.assertEqual(status, 202)
        task_id = json.loads(payload)["task_id"]
        status, content, _ = self.read(task_id, query=b"document=true")
        self.assertEqual(status, 200)
        doc = Document(BytesIO(content))
        headings = [p.text for p in doc.paragraphs if "Heading" in p.style.name]
        outline = [(p.style.name, p.text) for p in doc.paragraphs
                   if p.style.name in {"Heading 1", "Heading 2", "Heading 3"}]
        self.assertEqual(outline, [
            ("Heading 1", "1 Executive Summary"),
            ("Heading 1", "2 Document Objective"),
            ("Heading 1", "3 Microsoft Entra ID"),
            ("Heading 2", "3.1 Overview"),
            ("Heading 2", "3.2 Properties & Security Defaults"),
            ("Heading 2", "3.3 All Users Information"),
            ("Heading 3", "3.3.1 Deleted Users"),
            ("Heading 2", "3.4 Authentication Methods"),
            ("Heading 3", "3.4.1 Microsoft Authenticator"),
            ("Heading 3", "3.4.2 Temporary Access Pass Settings"),
            ("Heading 2", "3.5 Password Reset Properties"),
            ("Heading 3", "3.5.1 Authentication Method"),
            ("Heading 2", "3.6 Conditional Access Policies"),
            ("Heading 3", "3.6.1 Require MFA for finance"),
            ("Heading 3", "3.6.2 Block unsupported clients"),
            ("Heading 3", "3.6.3 Named Locations"),
            ("Heading 2", "3.7 Domain"),
            ("Heading 3", "3.7.1 DNS Records Status"),
            ("Heading 3", "3.7.2 MX Record Status"),
            ("Heading 3", "3.7.3 DMARC Status"),
        ])  # Appendix A was removed on 2026-12-16 (owner decision).
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertIn("Below are the Microsoft Entra ID configurations for Client.", paragraphs)
        self.assertIn("Below is the tenant overview for Client.", paragraphs)
        self.assertIn("Below are the tenant properties and Security Defaults settings for Client.", paragraphs)
        self.assertIn("Below is the user account and license information for Client.", paragraphs)
        self.assertIn("Below are the authentication method policies for Client.", paragraphs)
        for title in ("Additional Tenant Details", "License Summary", "Tenant Properties", "Security Defaults",
                      "Detailed User Inventory", "3.6.1.1 Users",
                      "3.6.1.1.1 Included Users", "3.6.1.1.2 Excluded Users", "3.6.1.2 Target Resources",
                      "3.6.1.2.1 Include", "3.6.1.2.2 Exclude", "3.6.1.3 Network", "3.6.1.4 Conditions",
                      "3.6.1.5 Grant Access", "3.6.3.1 Head Office"):
            self.assertIn(title, headings)
        # Session is always numbered, as in the reference. A disabled sign-in frequency and null session controls
        # are genuinely unconfigured: one statement, no empty table.
        self.assertNotIn("Administrator Password Reset", headings)
        for title in ("3.6.1.6 Session", "3.6.2.6 Session"):
            self.assertIn(title, headings)
            status = after_heading(doc, title)
            self.assertEqual([[cell.text for cell in row.cells] for row in status.rows], [["Status", "Not configured"]])
        self.assertFalse(any("– Session" in p.text for p in doc.paragraphs if p.style.name == "Caption"))
        # Conditional Access Heading 4 and 5 are numbered in the body; the TOC links only Heading 1-3.
        start = next(i for i, p in enumerate(doc.paragraphs) if p.text == "3.6 Conditional Access Policies"
                     and p.style.name == "Heading 2")
        end = next(i for i, p in enumerate(doc.paragraphs) if p.text == "3.7 Domain" and p.style.name == "Heading 2")
        lower = [p.text for p in doc.paragraphs[start:end] if p.style.name in {"Body Heading 4", "Body Heading 5"}]
        self.assertEqual(lower[0], "Conditional Access Policy Inventory")
        self.assertTrue(lower[1:] and all(re.match(r"3\.6\.\d+(\.\d+){1,2} ", title) for title in lower[1:]))
        self.assertFalse([p.text for p in doc.paragraphs[start:end] if p.style.name in {"Heading 4", "Heading 5"}])
        self.assertEqual(len(doc.element.body.xpath("./w:p/w:hyperlink")), len(outline))
        self.assertEqual([row[0] for row in embedded_sheets(content, "Users.xlsx")["Users"][1:]], [POLICY, OTHER_POLICY])
        self.assertIn("Example User Alice", embedded_sheets(content, "Users.xlsx")["Users"][1])
        cells = [c.text for table in doc.tables for row in table.rows for c in row.cells]
        for value in ("FIXTURE_SKU", "25", "7", "MY", "it@example.test", "Microsoft Authenticator", "Enabled",
                      "example-com.mail.protection.outlook.com", "Not available", "No", "Yes", "None",
                      "45 minutes", "fixture-app", "fixture-location", "finance\nauditors", "break-glass",
                      "Expected record", "MX", "TXT",
                      "v=spf1 " + "include:spf.protection.outlook.com " * 7):
            self.assertIn(value, cells)
        self.assertFalse({"Null", "Empty list", "Empty string", "enabled"} & set(cells))
        self.assertFalse(any(" / " in label or "[1]" in label for table in doc.tables for row in table.rows
                             for label in (row.cells[0].text,)))
        # 91 IP ranges exceed the list threshold: complete in an embedded workbook, not duplicated in Word.
        ranges = embedded_sheets(content, "Named_Location_3_6_3_1_Head_Office.xlsx")["IP Ranges"]
        self.assertEqual(ranges[0], ("No.", "IP range"))
        self.assertEqual([row[1] for row in ranges[1:]], [f"192.0.2.{n}/32" for n in range(1, 92)])
        self.assertNotIn("192.0.2.91/32", cells)
        self.assertIn("91 IP ranges.", [p.text for p in doc.paragraphs])
        notes = [p.text for p in doc.paragraphs]
        # Appendix A was removed on 2026-12-16 (owner decision): status messages and coverage counts are not printed.
        self.assertNotIn("General-user reset settings are unavailable.", notes)
        self.assertNotIn("A later Graph page failed.", notes)
        self.assertFalse(any("retrieval failed (1)" in note for note in notes))
        self.assertEqual([p.text for p in doc.paragraphs if p.paragraph_format.page_break_before],
                         ["Table of Contents", "2 Document Objective", "3 Microsoft Entra ID"])  # Appendix A was removed on 2026-12-16 (owner decision).
        numbered = [table for table in doc.tables[2:] if table.cell(0, 0).text != "Status"]
        for index, table in enumerate(numbered, 1):
            following = table._tbl.getnext()
            self.assertEqual(following.tag, qn("w:p"))
            self.assertEqual(following.pPr.pStyle.val, "Caption")
            self.assertTrue("".join(following.xpath("./w:r/w:t/text()")).startswith(f"Table {index}. "))
            self.assertTrue(all(cell.paragraphs[-1].paragraph_format.keep_with_next
                                for cell in table.rows[-1].cells))
        self.assertFalse(any("Named Locations – Head Office – IP Ranges" in p.text
                             for p in doc.paragraphs if p.style.name == "Caption"))

    def test_consolidated_users_preserve_identities_licenses_and_extra_properties(self):
        plan = "12345678-0000-0000-0000-000000000010"
        literal = "  line | #one\n\n\tline two  "
        users = [
            {"id": POLICY, "displayName": "Same name", "userPrincipalName": "first@example.test",
             "userType": "Member", "accountEnabled": False, "assignedLicenses": [
                 {"skuId": OTHER_POLICY, "disabledPlans": [plan, plan], "details": {"x/y~z": [0, 0]}},
                 {"skuId": OTHER_POLICY, "disabledPlans": []},
             ], "extraField": literal},
            {"id": OTHER_POLICY, "displayName": "Same name", "userPrincipalName": "",
             "accountEnabled": None, "assignedLicenses": []},
            {"displayName": "Record without ID", "userType": "Guest", "accountEnabled": True,
             "description": "Not available", "nullText": "Not set"},
        ]
        rows = [{"category": "users", "result": {"status": "captured", "data": data}} for data in users]
        for row in rows[:2]:
            row["id"] = row["result"]["data"]["id"]
        rows[2]["result"].update(status="partial", message="Graph omitted the identifier.")
        rows.append({"category": "users", "result": {"status": "unsupported"}})
        status, payload = self.export(["users"], rows)
        self.assertEqual(status, 202)
        status, content, _ = self.read(json.loads(payload)["task_id"], query=b"document=true")
        self.assertEqual(status, 200)
        doc = Document(BytesIO(content))
        configuration_tables = doc.tables[2:]
        self.assertEqual(len(configuration_tables), 1)
        counts = dict(tuple(cell.text for cell in row.cells) for row in configuration_tables[0].rows[1:])
        self.assertEqual((counts["Users"], counts["Member users"], counts["Guest users"],
                          counts["Accounts enabled"], counts["Accounts disabled"],
                          counts["Users with unavailable account status"], counts["Users with license assignments"],
                          counts["Users with no license assignments"], counts["Users with unavailable license assignments"]),
                         ("3", "1", "1", "1", "1", "1", "1", "1", "1"))
        texts = [p.text for p in doc.paragraphs]
        self.assertNotIn("ENTRA_USERS_WORKBOOK_OBJECT", texts)
        self.assertNotIn("first@example.test", "\n".join(texts))
        sheets = embedded_sheets(content, "Users.xlsx")
        self.assertEqual(list(sheets), ["Users", "Account Status", "License Assignments", "Additional Details"])
        self.assertEqual(sheets["Users"][0], ("id", "displayName", "userPrincipalName", "userType",
                                              "onPremisesSyncEnabled", "identities", "companyName", "creationType"))
        summary, status, assignments, details = (sheets[name][1:] for name in sheets)
        # The fixture predates the reference columns, so those read Not available; an empty string stays empty.
        self.assertEqual(summary, [
            (POLICY, "Same name", "first@example.test", "Member") + ("Not available",) * 4,
            (OTHER_POLICY, "Same name", "", "Not available") + ("Not available",) * 4,
            ("Not available", "Record without ID", "Not available", "Guest") + ("Not available",) * 4,
        ])
        self.assertEqual(status, [
            (POLICY, "Same name", "False", "2 assignment(s)"),
            (OTHER_POLICY, "Same name", "", "None"),
            ("Record 3", "Record without ID", "True", "Not available"),
        ])
        self.assertEqual(assignments, [
            (POLICY, "1", OTHER_POLICY, f"{plan}\n{plan}"),
            (POLICY, "2", OTHER_POLICY, "None"),
        ])
        self.assertEqual(details, [
            (POLICY, "/assignedLicenses/0/details/x~1y~0z/0", "0"),
            (POLICY, "/assignedLicenses/0/details/x~1y~0z/1", "0"),
            (POLICY, "/extraField", literal),
            ("Record 3", "/description", "Text: Not available"),
            ("Record 3", "/nullText", "Text: Not set"),
        ])
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertIn("Some configuration information is not available.", paragraphs)
        # Appendix A was removed on 2026-12-16 (owner decision): record statuses and source notes are not printed.
        for note in ("Record 3: Collection status: partial.", "Graph omitted the identifier.",
                     "Collection status: unsupported."):
            self.assertNotIn(note, paragraphs)
        for table in doc.tables:
            self.assertIsNotNone(table.rows[0]._tr.find(".//" + qn("w:tblHeader")))
            self.assertFalse(table.autofit)

    def test_cover_and_native_contents_link_only_to_included_outline(self):
        with patch("m365_final_config_docx.datetime", wraps=datetime) as render_clock:
            render_clock.now.return_value = datetime(2026, 11, 22, tzinfo=timezone.utc)
            status, payload = self.export(["domains"], [{
                "category": "domains", "result": {"status": "permission_denied", "message": "DNS access denied."},
            }])
            render_clock.now.assert_called_once_with(timezone.utc)
        self.assertEqual(status, 202)
        doc = Document(BytesIO(self.read(json.loads(payload)["task_id"], query=b"document=true")[1]))
        paragraphs = [p.text for p in doc.paragraphs]
        cover_end = paragraphs.index("Change Record")
        self.assertEqual([value for value in paragraphs[:cover_end] if value][:4],
                         ["CLIENT", "Configuration baseline", "Final Configuration", "Abstract"])
        self.assertIn("This document describes the final configuration of Configuration baseline for Client.",
                      paragraphs[:cover_end])
        self.assertIn("Prepared By", paragraphs[:cover_end])
        for value, size, space, bold in (("CLIENT", 22, 6, True), ("Configuration baseline", 22, 24, True),
                                         ("Final Configuration", 22, 24, False), ("Abstract", 11, 6, True)):
            para = doc.paragraphs[paragraphs.index(value)]
            run = para.runs[0]
            self.assertEqual(para.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
            self.assertEqual(para.paragraph_format.space_before.pt, space)
            self.assertIsNone(para.paragraph_format.space_after)
            self.assertEqual((run.font.name, run.font.size.pt, str(run.font.color.rgb), bool(run.bold)),
                             ("Segoe UI", size, "000000", bold))
        self.assertEqual(doc.element.body.xpath(".//w:pBdr/w:bottom/@w:sz"), ["144", "8"])
        self.assertEqual(doc.paragraphs[paragraphs.index("Abstract") - 1].paragraph_format.space_before.pt, 108)
        self.assertEqual(doc.paragraphs[paragraphs.index("Prepared By")].paragraph_format.space_before.pt, 40)
        self.assertFalse(doc.element.body.xpath('.//w:br[@w:type="page"]'))
        self.assertEqual([p.text for p in doc.paragraphs if p.paragraph_format.page_break_before],
                         ["Table of Contents", "2 Document Objective", "3 Microsoft Entra ID"])  # Appendix A was removed on 2026-12-16 (owner decision).
        summary = next(i for i, p in enumerate(doc.paragraphs) if p.style.name == "Heading 1"
                       and p.text == "1 Executive Summary")
        objective = next(i for i, p in enumerate(doc.paragraphs) if p.style.name == "Heading 1"
                         and p.text == "2 Document Objective")
        self.assertEqual([p.style.name for p in doc.paragraphs[summary + 1:objective]],
                         ["Body Text"] * 3 + ["List Paragraph"])
        self.assertEqual(paragraphs[summary + 1], "This Final Configuration document provides an overview of the "
                         "Microsoft 365 environment for Client as part of Configuration baseline.")
        self.assertEqual(paragraphs[summary + 2], "It documents the relevant service configurations, policies and "
                         "settings, providing a reference for system administration, operational management and future "
                         "configuration reviews.")
        self.assertEqual(paragraphs[summary + 3], "The following Microsoft 365 services are included in this document:")
        self.assertEqual(paragraphs[objective - 1], "Microsoft Entra ID")
        self.assertTrue(doc.paragraphs[objective - 1]._p.xpath("./w:pPr/w:numPr"))
        # Appendix A was removed on 2026-12-16 (owner decision): scope, tenant, timestamps and statuses are not printed.
        for internal in ("Selected scope:", f"Microsoft Entra tenant {TENANT}", "Browser-reported collection start",
                         "Domains and DNS Requirements: permission denied (1)"):
            self.assertFalse(any(internal in paragraph for paragraph in paragraphs), internal)
        self.assertIn("Below is a summary of the Microsoft Entra ID configuration information for Client.", paragraphs)
        self.assertNotIn("Below are the domains and available service DNS requirements for Client.", paragraphs)
        self.assertEqual(paragraphs[objective + 1], "The objective of this document is to provide a reference for "
                         "the Microsoft 365 configurations implemented within Client. This document supports ongoing "
                         "administration, troubleshooting, maintenance and future configuration changes.")
        body_format = doc.styles["Body Text"].paragraph_format
        self.assertEqual(body_format.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertEqual(body_format.space_before.pt, 0)
        self.assertEqual(body_format.space_after.pt, 6)
        self.assertEqual(body_format.line_spacing, 1.15)
        self.assertEqual(doc.styles["Body Text"].font.name, "Segoe UI")
        self.assertEqual(doc.styles["List Paragraph"].paragraph_format.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertEqual(doc.styles["Heading 1"].paragraph_format.alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertNotEqual(doc.styles["Normal"].paragraph_format.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
        self.assertEqual(doc.styles["Caption"].paragraph_format.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        self.assertIn("Not available", status_values(doc))  # The exact status is internal only.
        self.assertNotIn("DNS access denied.", paragraphs)
        self.assertNotIn("Microsoft 365 Configuration", paragraphs)
        self.assertEqual(len(doc.tables), 2 + len(status_values(doc)))
        self.assert_document_control(doc)
        self.assertEqual(doc.tables[0].cell(1, 0).text, "2026-11-22 (UTC)")
        header = doc.sections[0].header.tables[-1]
        self.assertFalse(header.cell(0, 0)._tc.xpath(".//a:blip"))
        self.assertTrue(header.cell(0, 1)._tc.xpath(".//a:blip"))
        self.assertEqual(len(doc.inline_shapes), 1)

        body = doc.element.body
        instructions = body.xpath(".//w:instrText/text()")
        self.assertEqual([item.strip() for item in instructions], [r'TOC \o "1-3" \h \z'])
        self.assertEqual(body.xpath(".//w:fldChar/@w:fldCharType"), ["begin", "separate", "end"])
        self.assertEqual(doc.settings.element.find(qn("w:updateFields")).get(qn("w:val")), "true")
        self.assertEqual(len(doc.sections), 3)
        self.assertEqual([section._sectPr.xpath("./w:pgNumType/@w:fmt")[0] for section in doc.sections],
                         ["decimal", "lowerRoman", "decimal"])
        self.assertEqual(doc.sections[1]._sectPr.xpath("./w:pgNumType/@w:start"), ["1"])
        self.assertFalse(doc.sections[2]._sectPr.xpath("./w:pgNumType/@w:start"))
        for level in range(1, 4):
            style = doc.styles[f"TOC {level}"]
            self.assertNotEqual(style.paragraph_format.alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
            self.assertEqual(style.paragraph_format.left_indent.pt, (level - 1) * 22)
            tab = style.paragraph_format.tab_stops[0]
            self.assertEqual((tab.alignment, tab.leader), (WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS))
        links = body.xpath("./w:p/w:hyperlink")
        headings = [p for p in doc.paragraphs if p.style.name in {"Heading 1", "Heading 2", "Heading 3"}]
        self.assertEqual(len(links), len(headings))
        for link, heading in zip(links, headings):
            bookmark = heading._p.xpath("./w:bookmarkStart")[0]
            self.assertEqual(link.get(qn("w:anchor")), bookmark.get(qn("w:name")))
            self.assertEqual("".join(link.xpath(".//w:t/text()")), heading.text)
        self.assertEqual(headings[-1].text, "3.1 Domain")  # Appendix A was removed on 2026-12-16 (owner decision).
        self.assertNotIn("Exchange Online", "\n".join(paragraphs))

    def test_alert_policy_inventory_and_selection_combinations(self):
        client = "Example Client Company"
        captured = datetime(2026, 11, 27, 2, tzinfo=timezone.utc)
        alert = exchange_result(ALERTS, "Get-ProtectionAlert", "partial", {
            "id": "fixture-system", "name": "Fixture mail delivery policy", "category": "MailFlow",
            "description": "Fixture description of a configured alert.",
            "severity": "High", "disabled": False, "policyType": "System",
            "lastModifiedTime": "2026-10-01T08:00:00Z", "condition": "Fixture policy condition",
            "operations": ["FixtureOperation"], "threshold": 3, "timeWindowMinutes": 10,
            "notification": {"enabled": True, "recipients": ["policy-notice@example.test"]},
        }, {
            "id": "fixture-custom", "name": "Fixture custom mail flow policy", "category": "MailFlow",
            "severity": "Low", "disabled": True, "policyType": "Custom",
            "notification": {"enabled": False, "recipients": []},
        }, {
            "id": "fixture-null", "name": "Fixture policy with null state", "disabled": None, "policyType": None,
        }, {
            "id": "fixture-unknown", "name": "Fixture policy with unclassified origin",
        }, captured_at=captured.isoformat())
        results = [alert, *(result for result in exchange_fixture_results() if result["categoryId"] != ALERTS)]
        entra = m365_final_config_agents.entra_service_section(client, captured, [
            ("Security Defaults", "", {"status": "captured", "data": {"isEnabled": False}}),
        ])
        for other_categories, mixed in (([], False), ([MAILBOXES], False), ([GROUPS], False), ([MAIL_FLOW], False),
                                         ([MAILBOXES, GROUPS, MAIL_FLOW], False),
                                         ([MAILBOXES, GROUPS, MAIL_FLOW], True)):
            selected = [ALERTS, *other_categories]
            with self.subTest(categories=selected, mixed=mixed), patch(
                "m365_final_config_docx._get_soffice", side_effect=RuntimeError("Pagination unavailable in fixture"),
            ):
                snapshot = exchange_config.validate_exchange_results(
                    selected, exchange_payload([result for result in results if result["categoryId"] in selected]),
                )
                exchange = exchange_config.build_exchange_section(snapshot)
                doc = Document(BytesIO(m365_final_config_docx.build_m365_report(
                    "Example Project", client, TENANT, [entra, exchange] if mixed else [exchange],
                )))
                table = next(table for table in doc.tables if table.cell(0, 0).text == "Alert name")
                self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
                self.assertEqual([tuple(c.text for c in row.cells) for row in table.rows], [
                    ("Alert name", "Severity", "Status", "Type", "Last modified"),
                    ("Fixture mail delivery policy", "High", "Active", "System", "01 Oct 2026, 08:00:00 UTC"),
                    ("Fixture custom mail flow policy", "Low", "Disabled", "Custom", "Not available"),
                    ("Fixture policy with null state", "Not available", "Not set", "Not set", "Not available"),
                    ("Fixture policy with unclassified origin", *["Not available"] * 4),
                ])
                cells = [cell.text for t in doc.tables for row in t.rows for cell in row.cells]
                for value in ("Fixture policy condition", "FixtureOperation", "3", "10", "False", "None",
                              "policy-notice@example.test"):
                    self.assertIn(value, cells)
                # Appendix A was removed on 2026-12-16 (owner decision): the whole document is client-facing.
                main = "\n".join(p.text for p in doc.paragraphs)
                self.assertIn(f"Below are the active Mail Flow alert policies for {client}.", main)
                self.assertIn("provides an overview of the Microsoft 365 environment for", main)
                self.assertIn("This document supports ongoing administration, troubleshooting, maintenance", main)
                self.assertIn("Some configuration information is not available.", main)
                self.assertNotIn("Get-ProtectionAlert", main)
                self.assertNotIn("Fixture records:", main)
                for internal in ("fixture timestamp", "No tenant was queried.", "Appendix"):
                    self.assertNotIn(internal, main)
                self.assertTrue(any("Alert policy inventory" in p.text for p in doc.paragraphs if p.style.name == "Caption"))
                self.assertTrue(any(any(label.endswith(" Alert Policies") for label in link.xpath(".//w:t/text()"))
                                    for link in doc.element.body.xpath("./w:p/w:hyperlink")))
                for key in (MAILBOXES, GROUPS, MAIL_FLOW):
                    self.assertEqual(exchange_config.CATEGORIES[key][0] in main, key in selected)

    def test_alert_policy_fixture_coverage_validation_and_limits(self):
        command = "Get-ProtectionAlert"
        for status, message in (
            ("empty", "No records"), ("permission_denied", "Not available"),
            ("unsupported", "Not supported"), ("unavailable", "Not available"),
            ("retrieval_failed", "Not available"), ("partial", "Incomplete"),
        ):
            with self.subTest(status=status):
                fixture = exchange_payload([exchange_result(ALERTS, command, status)])
                service = exchange_config.build_exchange_section(exchange_config.validate_exchange_results([ALERTS], fixture))
                blocks = m365_final_config_agents.report_blocks("Fixture Project", "Fixture Client", TENANT, [service])
                self.assertFalse(any(isinstance(block, m365_final_config_agents.ReportTable) and block.kind != "status"
                                     for block in blocks))
                self.assertEqual(status_blocks(blocks), [message])
                # Appendix A was removed on 2026-12-16 (owner decision): the exact status stays on the validated result.
                self.assertEqual([result["status"] for _, result in service.categories[0].results], [status])
                self.assertFalse(any("Collection status" in block.value for block in blocks
                                     if isinstance(block, m365_final_config_agents.ReportParagraph)))
        for record in ({"disabled": "False"}, {"notification": {"enabled": "True"}}, {"triggeredAlerts": []}):
            with self.subTest(record=record), self.assertRaises(exchange_config.ExchangeValidationError):
                exchange_config.validate_exchange_results([ALERTS], exchange_payload([
                    exchange_result(ALERTS, command, "captured", {"id": "fixture-alert", **record}),
                ]))
        payload = exchange_payload([exchange_result(ALERTS, command, "captured",
            {"id": "fixture-alert-one", "name": "One"}, {"id": "fixture-alert-two", "name": "Two"})])
        with patch.object(exchange_config, "MAX_RECORDS", 1), self.assertRaisesRegex(
            exchange_config.ExchangeValidationError, "record",
        ):
            exchange_config.validate_exchange_results([ALERTS], payload)
        with patch.object(exchange_config, "MAX_PAYLOAD_BYTES", len(payload) - 1), self.assertRaisesRegex(
            exchange_config.ExchangeValidationError, "7 MiB",
        ):
            exchange_config.validate_exchange_results([ALERTS], payload)

    def test_shared_renderer_exchange_only_and_mixed_reports(self):
        client = r"Fixture [West] | **Ops** \ Infrastructure"
        tenant, captured, sections = entra_api.parse_snapshot(json.dumps(list(entra_api.SECTIONS)), json.dumps({
            "tenant": TENANT, "captured": "2026-11-19T08:00:00Z", "rows": list(representative_rows()),
        }))
        entra = m365_final_config_agents.entra_service_section(client, captured, sections, source=m365_final_config_agents.CollectionSource(
            "Synthetic Entra ID fixture", "Entra data in this report is synthetic. No Microsoft Graph request was made.",
        ))
        snapshot = exchange_config.validate_exchange_results(
            [ALERTS, MAILBOXES, GROUPS, MAIL_FLOW], exchange_payload(exchange_fixture_results()),
        )
        exchange = exchange_config.build_exchange_section(snapshot)
        exchange = replace(exchange, categories=tuple(
            replace(category, overview="Fixture overview of the Exchange mailbox inventory.")
            if category.key == MAILBOXES else category for category in exchange.categories
        ))
        reordered = m365_final_config_agents.report_blocks("Fixture Project", client, tenant, [exchange, entra])
        self.assertEqual([block.value for block in reordered
                          if isinstance(block, m365_final_config_agents.ReportParagraph) and block.level == 1][2:4],
                         ["3 Exchange Online", "4 Microsoft Entra ID"])
        for services, title, exchange_number in (
            ([exchange], "Exchange Online Final Configuration", 3),
            ([entra, exchange], "Microsoft 365 Final Configuration", 4),
        ):
            with self.subTest(title=title):
                doc = Document(BytesIO(m365_final_config_docx.build_m365_report(
                    "Fixture Project", client, tenant, services,
                )))
                self.assertEqual(doc.core_properties.title, title)
                self.assertIn(title, doc.sections[0].footer.paragraphs[0].text)
                self.assert_document_control(doc, client)
                paragraphs = [p.text for p in doc.paragraphs]
                headings = [p for p in doc.paragraphs if p.style.name in {"Heading 1", "Heading 2", "Heading 3"}]
                top_level = [p.text for p in headings if p.style.name == "Heading 1"]
                expected_services = [f"{index} {service.name}" for index, service in enumerate(services, 3)]
                self.assertEqual(top_level, ["1 Executive Summary", "2 Document Objective", *expected_services])  # Appendix A was removed on 2026-12-16 (owner decision).
                self.assertEqual(paragraphs.count("Table of Contents"), 1)
                self.assertEqual([p.text for p in headings if p.text.startswith(f"{exchange_number}.")
                                  and p.text.split(" ", 1)[0].count(".") == 1], [
                    f"{exchange_number}.{index} {category.label}"
                    for index, category in enumerate(exchange.categories, 1)
                ])
                # Alert Policies (fourth fixture category) numbers its policies as Heading 3 subsections.
                self.assertEqual([(p.text, p.style.name) for p in headings if p.text.startswith(f"{exchange_number}.4.")],
                                 [(f"{exchange_number}.4.1 Fixture alert", "Heading 3")])
                links = doc.element.body.xpath("./w:p/w:hyperlink")
                self.assertEqual(["".join(link.xpath(".//w:t/text()")) for link in links], [p.text for p in headings])
                self.assertEqual([link.get(qn("w:anchor")) for link in links],
                                 [p._p.xpath("./w:bookmarkStart/@w:name")[0] for p in headings])
                self.assertEqual(len({link.get(qn("w:anchor")) for link in links}), len(links))
                self.assertEqual([p._sectPr.xpath("./w:pgNumType/@w:fmt")[0] for p in doc.sections],
                                 ["decimal", "lowerRoman", "decimal"])
                # Appendix A was removed on 2026-12-16 (owner decision): collection sources, timestamps and fixture notes are not printed.
                for internal in ("Collection source for", "fixture timestamp", "No tenant was queried.",
                                 "The Alert Policies fixture validates report structure only."):
                    self.assertFalse(any(internal in paragraph for paragraph in paragraphs), internal)
                self.assertIn(f"Below are the Microsoft Exchange Online configurations for {client}.", paragraphs)
                # The mailbox category has an AI overview, so its fixed introduction is not repeated.
                self.assertNotIn(f"Below is the mailbox information for {client}.", paragraphs)
                self.assertIn(f"Below are the groups for {client}.", paragraphs)
                self.assertIn(f"Below are the active Mail Flow alert policies for {client}.", paragraphs)
                self.assertIn(f"Below are the mail flow settings for {client}.", paragraphs)
                self.assertNotEqual(paragraphs[paragraphs.index("Fixture overview of the Exchange mailbox inventory.") + 1],
                                    f"Below is the mailbox information for {client}.")
                self.assertNotIn("Overview", paragraphs)
                main = paragraphs  # Appendix A was removed on 2026-12-16 (owner decision): the whole document is client-facing.
                self.assertIn("Some configuration information is not available.", main)
                for command in ("Get-TransportConfig", "Get-OrganizationConfig", "Get-EXOMailbox"):
                    self.assertFalse(any(command in paragraph for paragraph in main))
                self.assertNotIn("mailbox-one", main)
                for note in ("The fixture simulates insufficient permission for this command. Fixture records: 0.",
                             "The command result is unavailable in this fixture. Fixture records: 0.",
                             "The fixture simulates incomplete coverage. Available records are included. Fixture records: 1.",
                             "Alert Policies: partial (1)", "Mail Flow Settings: partial (1), unavailable (1)",
                             "Groups: captured (1), permission denied (1), empty (1)"):
                    self.assertNotIn(note, main)
                if len(services) == 1:
                    self.assertNotIn("Microsoft Entra ID", paragraphs)
                else:
                    for note in ("Exchange Online / Alert Policies: partial (1)",
                                 "Microsoft Entra ID / Password Reset (SSPR): partial (1)",
                                 "Entra data in this report is synthetic. No Microsoft Graph request was made."):
                        self.assertNotIn(note, paragraphs)
                    # Seven categories plus Deleted Users, the primary methods, the SSPR method subsection,
                    # two policies, Named Locations, and the DNS, MX and DMARC subsections.
                    self.assertEqual([p.text for p in headings if p.text.startswith("3.")], [
                        "3.1 Overview", "3.2 Properties & Security Defaults", "3.3 All Users Information",
                        "3.3.1 Deleted Users", "3.4 Authentication Methods", "3.4.1 Microsoft Authenticator",
                        "3.4.2 Temporary Access Pass Settings", "3.5 Password Reset Properties",
                        "3.5.1 Authentication Method", "3.6 Conditional Access Policies",
                        "3.6.1 Require MFA for finance", "3.6.2 Block unsupported clients", "3.6.3 Named Locations",
                        "3.7 Domain", "3.7.1 DNS Records Status", "3.7.2 MX Record Status", "3.7.3 DMARC Status"])
                self.assertNotIn("Browser-reported collection start:", "\n".join(paragraphs))
                cells = [c.text for table in doc.tables for row in table.rows for c in row.cells]
                for value in ("mailbox-one", "mailbox-two", "Fixture | Mailbox", "mailbox@example.test", "SharedMailbox",
                              "other@example.test", "UserMailbox", "Fixture Group",
                              "First line | literal\nSecond line with `backticks`.", "None", "False", "High", "True",
                              "12", "Not set", "alerts@example.test"):
                    self.assertIn(value, cells)
                self.assertEqual(cells.count("Fixture | Mailbox"), 2)
                mailbox_table = next(table for table in doc.tables if ["ID", "mailbox-one"] in
                                     [[cell.text for cell in row.cells] for row in table.rows])
                self.assertTrue(mailbox_table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
                self.assertIsNotNone(mailbox_table._tbl.tblPr.find(qn("w:tblBorders")))
                widths = [column.width for column in mailbox_table.columns]
                self.assertAlmostEqual(widths[0] / sum(widths), 0.35, places=3)
                self.assertEqual(mailbox_table.rows[0].cells[0]._tc.xpath("./w:tcPr/w:shd/@w:fill"), ["4472C4"])
                self.assertEqual(mailbox_table.rows[2].cells[0]._tc.xpath("./w:tcPr/w:shd/@w:fill"), ["D6E4F0"])
                run = mailbox_table.rows[0].cells[0].paragraphs[0].runs[0]
                self.assertEqual((run.font.name, run.font.size.pt, str(run.font.color.rgb), run.bold),
                                 ("Segoe UI", 10, "FFFFFF", True))
                captions = [p.text for p in doc.paragraphs if p.style.name == "Caption"]
                # Every table except the front matter and the compact status tables has a numbered caption.
                self.assertEqual(len(captions), len(doc.tables) - 2 - len([
                    table for table in doc.tables if table.cell(0, 0).text == "Status"]))
                self.assertEqual([caption.split(".", 1)[0] for caption in captions],
                                 [f"Table {number}" for number in range(1, len(captions) + 1)])

    def assert_document_control(self, doc, client="Client"):
        change, distribution = doc.tables[:2]
        self.assertEqual([[cell.text for cell in row.cells] for row in change.rows], [
            ["Date", "Author", "Version", "Change Reference"],
            [change.cell(1, 0).text, "Not recorded", "1.0", "Initial generation of this file"],
        ])
        self.assertRegex(change.cell(1, 0).text, r"^\d{4}-\d{2}-\d{2} \(UTC\)$")
        self.assertEqual([[cell.text for cell in row.cells] for row in distribution.rows], [
            ["Name", "Position / Team"],
            [client, "IT Team"],
            ["Enfrasys Solutions Sdn Bhd", "IT Team"],
        ])
        for table, largest in ((change, .50), (distribution, .65)):
            widths = [column.width for column in table.columns]
            self.assertAlmostEqual(widths[-1] / sum(widths), largest, places=3)
            self.assertFalse(table.autofit)
            self.assertIsNotNone(table._tbl.tblPr.find(qn("w:tblBorders")))
            self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))
            for cell in table.rows[0].cells:
                self.assertNotEqual(cell.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)
                self.assertEqual(cell._tc.xpath("./w:tcPr/w:shd/@w:fill"), ["4472C4"])
                run = cell.paragraphs[0].runs[0]
                self.assertEqual((run.font.name, run.font.size.pt, str(run.font.color.rgb), run.bold),
                                 ("Segoe UI", 10, "FFFFFF", True))
        self.assertTrue(all(not cell._tc.xpath("./w:tcPr/w:shd") for cell in change.rows[1].cells))
        self.assertEqual(change._tbl.getprevious().xpath(".//w:t/text()"), ["Change Record"])
        self.assertEqual(distribution._tbl.getprevious().xpath(".//w:t/text()"), ["Distribution List"])
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertNotIn("No distribution recipients were supplied.", paragraphs)
        self.assertLess(paragraphs.index("Prepared By"), paragraphs.index("Change Record"))
        self.assertLess(paragraphs.index("Distribution List"), paragraphs.index("Table of Contents"))
        legal = doc.paragraphs[paragraphs.index("Distribution List") + 1:paragraphs.index("Table of Contents")]
        self.assertEqual(legal[0]._p.getprevious(), distribution._tbl)
        self.assertEqual(len(legal), 9)
        self.assertEqual([p.text for p in legal[::3]], ["Terms of Use", "Disclaimer", "Trademarks"])
        # Digest of the nine verbatim heading and body paragraphs from the human M365 reference.
        self.assertEqual(sha256("\n".join(p.text for p in legal).encode("utf-8")).hexdigest(),
                         "448b15b6db698bdd26ee11a1175d7058667d8c539900c6cff490adf37c8454b0")
        self.assertNotIn("Internal draft — legal wording pending company approval", paragraphs)
        for index, paragraph in enumerate(legal):
            heading = index % 3 == 0
            fmt = paragraph.paragraph_format
            self.assertEqual(paragraph.style.name, "Normal")
            self.assertEqual(fmt.left_indent.inches, 2.3)
            self.assertEqual(fmt.space_before.pt, 12 if heading else 0)
            self.assertEqual(fmt.line_spacing, 1.0)
            self.assertEqual(paragraph.alignment, WD_ALIGN_PARAGRAPH.LEFT if heading else WD_ALIGN_PARAGRAPH.JUSTIFY)
            run = paragraph.runs[0]
            self.assertEqual((run.font.name, run.font.size.pt, bool(run.bold)), ("Segoe UI", 8, heading))

    def test_cover_and_running_header_share_in_memory_client_logo(self):
        logo = BytesIO()
        Image.new("RGB", (800, 100), "#254b73").save(logo, "PNG")
        doc = Document(BytesIO(entra_api.build_report(
            "Example Project", "Example Client", TENANT, datetime(2026, 11, 19, tzinfo=timezone.utc),
            [("Security Defaults", "", {"status": "captured", "message": None, "data": {"isEnabled": False}})],
            logo,
        )))
        images = [p for p in doc.paragraphs if p._p.xpath(".//a:blip")]
        self.assertEqual(len(images), 2)
        self.assertEqual([p.paragraph_format.space_before.pt for p in images], [40, 10])
        self.assertTrue(all(p.alignment == WD_ALIGN_PARAGRAPH.LEFT for p in images))
        self.assertEqual(doc.inline_shapes[0].width.inches, 3)
        self.assertAlmostEqual(doc.inline_shapes[0].width / doc.inline_shapes[0].height, 8, places=4)
        self.assertEqual(doc.inline_shapes[1].width.inches, 1.5)
        section = doc.sections[0]
        left, right = section.header.tables[-1].rows[0].cells
        expected_image = images[0]._p.xpath(".//a:blip/@r:embed")[0]
        actual_image = left._tc.xpath(".//a:blip/@r:embed")[0]
        self.assertIs(doc.part.related_parts[expected_image], section.header.part.related_parts[actual_image])
        self.assertEqual(left.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.LEFT)
        self.assertEqual(right.paragraphs[0].alignment, WD_ALIGN_PARAGRAPH.RIGHT)
        self.assertTrue(right._tc.xpath(".//a:blip"))
        extent = left._tc.xpath(".//wp:extent")[0]
        self.assertAlmostEqual(int(extent.get("cx")) / int(extent.get("cy")), 8, places=4)
        self.assertTrue(section.different_first_page_header_footer)
        footer = section.footer.paragraphs[0]
        self.assertIn("Example Client | Example Project", footer.text)
        self.assertEqual(footer._p.xpath(".//w:instrText/text()"), ["PAGE"])
        self.assert_document_control(doc, "Example Client")

    def test_independently_selected_child_categories_remain_visible(self):
        status, payload = self.export(["deleted", "locations"], [
            {"category": "deleted", "result": {"status": "empty", "message": "No deleted users returned."}},
            {"category": "locations", "result": {"status": "permission_denied", "message": "Location access denied."}},
        ])
        self.assertEqual(status, 202)
        doc = Document(BytesIO(self.read(json.loads(payload)["task_id"], query=b"document=true")[1]))
        subtitles = [p.text for p in doc.paragraphs if p.style.name == "Heading 2"]
        self.assertEqual(subtitles, ["3.1 Deleted Users", "3.2 Named Locations"])
        # Appendix A was removed on 2026-12-16 (owner decision): the status messages are not printed; the status tables remain.
        self.assertNotIn("No deleted users returned.", [p.text for p in doc.paragraphs])
        self.assertNotIn("Location access denied.", [p.text for p in doc.paragraphs])
        self.assertEqual(sorted(status_values(doc)), ["No records", "Not available"])

    def test_cached_page_labels_preserve_outer_field_and_bookmark_links(self):
        doc = Document(m365_doc_styles.REFERENCE_DOC)
        doc.element.body.clear_content()
        summary = doc.add_heading("1 Executive Summary", 1)
        objective = doc.add_heading("2 Document Objective", 1)
        entries = m365_final_config_docx.add_contents(doc, summary, [(1, summary), (1, objective)])
        m365_final_config_docx.add_cached_toc_labels(entries, ["3", "4"])
        self.assertEqual([entry.text for entry, *_ in entries], ["1 Executive Summary\t3", "2 Document Objective\t4"])
        self.assertEqual(doc.element.body.xpath(".//w:hyperlink/@w:anchor"), ["EntraContents1", "EntraContents2"])
        self.assertEqual([s.strip() for s in doc.element.body.xpath(".//w:instrText/text()")],
                         [r'TOC \o "1-3" \h \z', r'PAGEREF EntraContents1 \h', r'PAGEREF EntraContents2 \h'])
        self.assertEqual(entries[-1][0]._p.xpath("./w:r/w:fldChar/@w:fldCharType"), ["begin", "separate", "end", "end"])
        self.assertEqual(entries[0][0]._p.xpath("./w:r/w:fldChar[@w:fldCharType='begin']/@w:dirty"), ["true"])

    def test_toc_fallback_preserves_native_field_and_links_without_page_labels(self):
        doc = Document(m365_doc_styles.REFERENCE_DOC)
        doc.element.body.clear_content()
        summary = doc.add_heading("1 Executive Summary", 1)
        entries = m365_final_config_docx.add_contents(doc, summary, [(1, summary)])
        with (patch.object(m365_final_config_docx, "_get_soffice", side_effect=RuntimeError("LibreOffice unavailable")),
              self.assertLogs("m365_final_config_docx", "WARNING") as logs):
            result = Document(BytesIO(m365_final_config_docx.cache_toc_pages(doc, entries)))
        self.assertEqual(logs.output, ["WARNING:m365_final_config_docx:M365 TOC cache skipped: layout engine unavailable."])
        body = result.element.body
        self.assertEqual([s.strip() for s in body.xpath(".//w:instrText/text()")], [r'TOC \o "1-3" \h \z'])
        self.assertEqual(body.xpath(".//w:hyperlink/@w:anchor"), body.xpath(".//w:bookmarkStart/@w:name"))
        self.assertEqual(body.xpath(".//w:hyperlink//w:t/text()"), ["1 Executive Summary"])
        self.assertEqual(body.xpath(".//w:fldChar[@w:fldCharType='begin']/@w:dirty"), ["true"])
        self.assertEqual(result.settings.element.find(qn("w:updateFields")).get(qn("w:val")), "true")

    def test_pandoc_preserves_literal_text_and_order_of_large_nested_arrays(self):
        literal = (
            "  # [label](https://example.test) | `*_ <tag> &amp; "
            + r"\n \u0000ad \\"
            + "\t\n\n  second  line with café, 中文, 😸, \u00a0, \u00ad, and \u200d  "
        )
        long_value = "long | " * 1900
        entries = [f"entry | {index}" for index in range(512)]
        entries[259:261] = [entries[258], entries[258]]
        nested_record = {"name": literal, "description": long_value, "empty": [], "metadata": {}}
        row = {"category": "policies", "id": POLICY, "result": {
            "status": "partial", "message": literal,
            "data": {"id": POLICY, "displayName": literal, "values": entries,
                     "specialValues": [None, False, True, "", "Null (returned by Graph)"],
                     "conditions": {"a": {"b": {"c": {"d": {"e": {"f": [nested_record, nested_record]}}}}}}},
        }}
        status, payload = self.export(["policies"], [row])
        self.assertEqual(status, 202)
        status, content, _ = self.read(json.loads(payload)["task_id"], query=b"document=true")
        self.assertEqual(status, 200)
        doc = Document(BytesIO(content))
        # Two-column configuration tables; the Conditional Access inventory table is checked elsewhere.
        tables = [[tuple(cell.text for cell in row.cells) for row in table.rows[1:]] for table in doc.tables[2:]
                  if len(table.columns) == 2]
        flat = [row for table in tables for row in table]
        # Oversized detail tables now use the accepted embedded-Excel path.
        # Inspect the saved XLSX rows as well as the remaining native Word tables.
        with zipfile.ZipFile(BytesIO(content)) as package:
            for path in package.namelist():
                if not path.startswith("word/embeddings/") or not path.endswith(".xlsx"):
                    continue
                with zipfile.ZipFile(BytesIO(package.read(path))) as workbook:
                    namespace = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
                    strings = ["".join(node.itertext()) for node in
                               ET.fromstring(workbook.read("xl/sharedStrings.xml")).findall("s:si", namespace)]
                    for sheet_path in workbook.namelist():
                        if not sheet_path.startswith("xl/worksheets/sheet") or not sheet_path.endswith(".xml"):
                            continue
                        root = ET.fromstring(workbook.read(sheet_path))
                        for row in root.findall(".//s:sheetData/s:row", namespace)[1:]:
                            values = []
                            for cell in row.findall("s:c", namespace):
                                value = cell.find("s:v", namespace)
                                values.append(strings[int(value.text)] if value is not None and cell.get("t") == "s"
                                              else value.text if value is not None else "")
                            if len(values) == 2:
                                flat.append(tuple(values))
        # Scalar lists stay in one cell, in order and with duplicates; nested records keep every field.
        self.assertEqual([value for setting, value in flat if setting == "Values"], ["\n".join(entries)])
        self.assertEqual(sum(value == long_value for table in tables for _, value in table), 2)
        self.assertEqual(sum(setting.endswith(" – Empty") and value == "None" for setting, value in flat), 2)
        self.assertEqual(sum(setting.endswith(" – Metadata") and value == "None" for setting, value in flat), 2)
        self.assertEqual(sum(setting.endswith(" – Name") and value == literal for setting, value in flat), 2)
        self.assertIn(("Special Values", "Not set\nNo\nYes\nNone\nNull (returned by Graph)"), flat)
        self.assertIn(("Policy name", literal), flat)
        self.assertNotIn("Created by", [setting for setting, _ in flat])
        self.assertEqual(sum(p.style.name == "Heading 3" and p.text == "3.1.1 " + literal
                             for p in doc.paragraphs), 1)
        # Appendix A was removed on 2026-12-16 (owner decision): the record's status message is not printed. The lead-in
        # names the record literally (whitespace collapsed), as a Word bold run.
        self.assertFalse(any(p.text == literal for p in doc.paragraphs))
        lead = next(p for p in doc.paragraphs if p.style.name == "Normal"
                    and "the configuration of # [label](https://example.test) | `*_ <tag> &amp; " in p.text)
        self.assertTrue(any(run.bold and "[label](https://example.test)" in run.text for run in lead.runs))
        self.assertFalse(any(relation.is_external for relation in doc.part.rels.values()))

    def test_pandoc_failure_does_not_complete_or_persist_document(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        usage = {"llm_tokens_prompt": 22, "llm_tokens_completion": 9}
        unexpected = BytesIO()
        Document().save(unexpected)
        failures = {
            "missing Pandoc": FileNotFoundError(),
            "nonzero exit": subprocess.CalledProcessError(1, "pandoc", stderr=b"Private diagnostic"),
            "timeout": subprocess.TimeoutExpired("pandoc", 1),
            "invalid DOCX": b"not a DOCX",
            "valid DOCX with missing report": unexpected.getvalue(),
        }
        for label, failure in failures.items():
            with self.subTest(label=label), \
                 patch("pypandoc.get_pandoc_path", return_value="pandoc"), \
                 patch("m365_doc_styles.subprocess.run") as pandoc, \
                 patch("entra_api.generate_entra_overviews", return_value=({}, usage, True)) as ai, \
                 patch("entra_api.lock_entra_cost", return_value=None):
                if isinstance(failure, Exception):
                    pandoc.side_effect = failure
                else:
                    pandoc.return_value.stdout = failure
                status, payload = self.export(["defaults"], [row])
                self.assertEqual(status, 202)
                task_id = json.loads(payload)["task_id"]
                task = json.loads(self.read(task_id)[1])
                self.assertEqual(task["status"], "failed")
                self.assertEqual(task["cost_metrics"], usage)
                self.assertNotIn("Private diagnostic", task["error"])
                self.assertEqual(self.read(task_id, query=b"document=true")[0], 409)
                self.assertNotIn((task_id, task_id), self.metadata.items)
                self.assertFalse(self.blobs.files)
                pandoc.assert_called_once()
                ai.assert_called_once()

    def test_word_table_style_and_page_footer(self):
        row = {"category": "defaults", "result": {"status": "captured",
               "data": {"isEnabled": False, "description": None, "metadata": {}, "tags": []}}}
        status, payload = self.export(["defaults"], [row])
        self.assertEqual(status, 202)
        task_id = json.loads(payload)["task_id"]
        doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
        table = doc.tables[2]
        self.assertEqual([cell.text for cell in table.rows[0].cells], ["Setting", "Value"])
        self.assertEqual(table.rows[3].cells[1].text, "None")
        self.assertIsNotNone(table.rows[0]._tr.find(".//" + qn("w:tblHeader")))
        self.assertIsNotNone(table._tbl.tblPr.find(qn("w:tblBorders")))
        self.assertFalse(table.autofit)
        widths = [col.width for col in table.columns]
        self.assertAlmostEqual(widths[0] / sum(widths), 0.35, places=3)
        for row_index, shade in ((0, "4472C4"), (2, "D6E4F0")):
            for cell in table.rows[row_index].cells:
                properties = cell._tc.get_or_add_tcPr()
                self.assertEqual(properties.find(qn("w:shd")).get(qn("w:fill")), shade)
                self.assertIsNotNone(properties.find(qn("w:tcMar")))
                run = cell.paragraphs[0].runs[0]
                self.assertEqual((run.font.name, run.font.size.pt), ("Segoe UI", 10))
                if row_index == 0:
                    self.assertTrue(run.bold)
                    self.assertEqual(str(run.font.color.rgb), "FFFFFF")
        self.assertIsNone(table.rows[1].cells[0]._tc.get_or_add_tcPr().find(qn("w:shd")))
        self.assertEqual(doc.styles["Heading 1"].font.size.pt, 16)
        self.assertEqual(doc.styles["Heading 1"].element.pPr.numPr.numId.val, 0)
        caption = doc.styles["Caption"]
        self.assertEqual((caption.font.name, caption.font.size.pt, str(caption.font.color.rgb)),
                         ("Segoe UI", 10, "808080"))
        self.assertTrue(caption.font.italic)
        self.assertEqual(caption.paragraph_format.alignment, WD_ALIGN_PARAGRAPH.CENTER)
        footer = doc.sections[0].footer.paragraphs[0]
        self.assertIn("Microsoft Entra ID Final Configuration", footer.text)
        self.assertIn("PAGE", footer._p.xml)

    def test_rejects_unselected_rows_mismatched_ids_and_missing_selections(self):
        row = {"category": "policies", "id": POLICY, "result": {"status": "captured", "data": {"id": POLICY}}}
        self.assertEqual(self.export(["domains"], [row])[0], 400)
        self.assertEqual(self.export(["policies", "domains"], [row])[0], 400)
        row["result"]["data"]["id"] = OTHER_POLICY
        self.assertEqual(self.export(["policies"], [row])[0], 400)

    def test_rejects_credentials_in_snapshot(self):
        for data in ({"accessToken": "opaque"}, {"text": "Bearer sample-token"}):
            row = {"category": "defaults", "result": {"status": "captured", "data": data}}
            self.assertEqual(self.export(["defaults"], [row])[0], 400)

    def test_accepts_category_level_permission_failure(self):
        row = {"category": "users", "result": {"status": "permission_denied", "message": "Graph denied access."}}
        status, content = self.export(["users"], [row])
        self.assertEqual(status, 202)
        task_id = json.loads(content)["task_id"]
        doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
        # Appendix A was removed on 2026-12-16 (owner decision): the category shows Not available; the Graph message is not printed.
        self.assertNotIn("Graph denied access.", [p.text for p in doc.paragraphs])
        self.assertEqual(status_values(doc), ["Not available"])

    def test_task_ownership_and_expiry(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        self.assertEqual(self.export(["defaults"], [row], owner=None)[0], 403)
        status, result = self.export(["defaults"], [row])
        self.assertEqual(status, 202)
        task_id = json.loads(result)["task_id"]
        missing = self.read("entra-" + "0" * 32)
        for query in (b"", b"document=true"):
            self.assertEqual(self.read(task_id, "other-user", query)[:2], missing[:2])
            self.assertEqual(self.read(task_id, query=query, authorization=None)[0], 403)
        self.assertEqual(self.read("azure-task-id")[:2], missing[:2])
        entra_api._tasks.clear()
        self.assertEqual(self.read(task_id)[0], 200)
        self.metadata.create_item({"id": "azure-task-id", "taskId": "azure-task-id",
                                   "owner": "operator", "documentType": "Final Configuration Document",
                                   "state": "saved"})
        history = json.loads(self.read("")[1])["data"]
        self.assertEqual([entry["taskId"] for entry in history], [task_id])
        self.assertEqual(json.loads(self.read("", owner="other-user")[1]), {"data": []})
        self.assertEqual(self.read("", authorization=None)[0], 403)
        self.assertEqual(self.read(task_id, owner="other-user", method="DELETE")[:2], missing[:2])

    def test_everyone_reads_a_saved_document_when_the_proxy_shares_history(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        task_id = json.loads(self.export(["defaults"], [row])[1])["task_id"]
        record, files = self.metadata.items[task_id, task_id], dict(self.blobs.files)
        before = json.dumps(record, sort_keys=True, default=str)
        missing = self.read("entra-" + "0" * 32)[:2]
        shared = [(b"x-shared-history", b"1")]
        own = self.read(task_id, query=b"document=true")[:2]
        for owner in ("other-user", "visitor"):
            self.assertEqual(self.read(task_id, owner, b"document=true", headers=shared)[:2], own)
            status, body = self.read(task_id, owner, headers=shared)[:2]
            self.assertEqual((status, json.loads(body)["status"]), (200, "completed"))
            self.assertNotRegex(body.decode(), "operator|tenantId|owner|blobPath|snapshotAuthorization")
            self.assertEqual(self.read(task_id, owner, method="POST", headers=shared)[:2], missing)
            self.assertEqual(self.read(task_id, owner, method="DELETE")[:2], missing)  # without the proxy's mark
            self.assertEqual(json.loads(self.read("", owner=owner, headers=shared)[1]), {"data": []})
            self.assertEqual(self.read(task_id, owner, authorization=None, headers=shared)[0], 403)
        self.assertEqual(self.read(task_id, None, headers=shared)[0], 403)
        for query in (b"", b"document=true"):
            for name, value in (("state", "pending"), ("state", "saving"), ("state", "deleting"), ("environment", "dev"),
                                ("storage", {"container": "another"}), ("documentType", "Design Document")):
                with self.subTest(name=name, value=value, query=query), patch.dict(record, {name: value}):
                    self.assertEqual(self.read(task_id, "other-user", query, headers=shared)[:2], missing)
        # While it is being made, a document exists only for its creator.
        entra_api._tasks[task_id] = entra_api.EntraTask("operator", entra_api.time.monotonic() + 60, status="processing")
        self.assertEqual(self.read(task_id, "other-user", headers=shared)[:2], missing)
        entra_api._tasks.clear()
        self.assertEqual((json.dumps(record, sort_keys=True, default=str), self.blobs.files), (before, files))

    def test_everyone_deletes_a_saved_document_when_the_proxy_shares_history_and_only_that_one(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        target, kept = (json.loads(self.export(["defaults"], [row])[1])["task_id"] for _ in range(2))
        shared = [(b"x-shared-history", b"1")]
        missing = self.read("entra-" + "0" * 32)[:2]
        record = self.metadata.items[target, target]

        def remove(owner="visitor", headers=shared, **kwargs):
            return self.read(target, owner, method="DELETE", headers=headers, **kwargs)

        def stored():
            return json.dumps([self.metadata.items[key] for key in sorted(self.metadata.items)], sort_keys=True, default=str)

        before, files = stored(), dict(self.blobs.files)
        self.assertEqual(remove(authorization=None)[0], 403)
        self.assertEqual(remove(None)[0], 403)
        self.assertEqual(remove(headers=[(b"x-shared-history", b"true")])[:2], missing)
        for name, value in (("state", "pending"), ("state", "saving"), ("environment", "dev"),
                            ("storage", {"container": "another"}), ("documentType", "Design Document")):
            with self.subTest(name=name, value=value), patch.dict(record, {name: value}):
                self.assertEqual(remove()[:2], missing)
        entra_api._tasks[target] = entra_api.EntraTask("operator", entra_api.time.monotonic() + 60, status="processing")
        self.assertEqual(remove()[:2], missing)  # still being made
        entra_api._tasks.clear()
        self.assertEqual((stored(), self.blobs.files), (before, files))

        # An interrupted deletion can be finished by somebody else.
        self.blobs.fail_delete = True
        self.assertEqual(remove()[0], 503)
        self.assertEqual(self.metadata.items[target, target]["state"], "deleting")
        self.blobs.fail_delete = False
        self.assertEqual(remove("other-user")[0], 200)
        self.assertEqual(list(self.metadata.items), [(kept, kept)])
        self.assertEqual(self.blobs.files, {path: data for path, data in files.items() if target not in path})
        self.assertEqual(self.read(kept, "visitor", b"document=true", headers=shared)[0], 200)
        self.assertEqual(remove()[:2], missing)

    def test_a_document_of_another_environment_is_not_listed_opened_or_deleted(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}
        task_id = json.loads(self.export(["defaults"], [row])[1])["task_id"]
        entra_api._tasks.clear()
        record = self.metadata.items[task_id, task_id]
        self.assertEqual((record["environment"], record["storage"]["container"], record["state"]),
                         ("production", entra_api.document_environment()["container"], "saved"))
        written, files = {key: record[key] for key in ("environment", "storage")}, dict(self.blobs.files)
        missing = self.read("entra-" + "0" * 32)[:2]

        def reachable():
            listed = [entry["taskId"] for entry in json.loads(self.read("")[1])["data"]]
            opened = [self.read(task_id, query=query)[0] for query in (b"", b"document=true")]
            return listed == [task_id], opened == [200, 200]

        self.assertEqual(reachable(), (True, True))
        # Records from before the environment was written can only come from Test ("dev").
        for prefix, facts, allowed in (("dev-", written, False), ("dev-", {}, True), ("", {}, False),
                                       ("dev-", {"environment": "dev"}, True), ("", {"environment": "dev"}, False),
                                       ("", {**written, "storage": {"container": "another"}}, False),
                                       ("dev-", {"storage": {"container": "another"}}, False)):
            with self.subTest(prefix=prefix, facts=facts), patch("task_manager.ENV_PREFIX", prefix):
                for key in written:
                    record.pop(key, None)
                record.update(facts)
                self.assertEqual(reachable(), (allowed, allowed))
                if not allowed:
                    for headers in ([], [(b"x-shared-history", b"1")]):
                        self.assertEqual(self.read(task_id, method="DELETE", headers=headers)[:2], missing)
                    self.assertEqual(self.metadata.items[task_id, task_id]["state"], "saved")
        self.assertEqual(self.blobs.files, files)

    def test_one_ai_call_uses_fixed_category_labels_and_locks_observed_usage(self):
        rows = [
            {"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}},
            {"category": "policies", "id": POLICY, "result": {"status": "partial",
                "data": {"id": POLICY, "displayName": "Private policy name", "grantControls": {"operator": "OR"}},
                "message": "Graph did not return the remainder."}},
        ]
        labels = {"Executive Summary": "A dated configuration record gives administrators a shared reference.",
                  "Document Objective": "Administrators use the record for support and change assessment.",
                  "Microsoft Entra ID": "Microsoft Entra ID provides identity and access management.",
                  "Security Defaults": "Security Defaults provides baseline protection settings.",
                  "Conditional Access Policies": "Conditional Access evaluates access signals."}
        response = Mock(status_code=200)
        response.json.return_value = {
            "choices": [{"finish_reason": "stop", "message": {"content": json.dumps(labels)}}],
            "usage": {"prompt_tokens": 2000, "completion_tokens": 500},
        }
        settings = {"llmDeployment": "fixture-deployment", "llmBillingMode": "standard-token",
                    "llmInput": 2, "llmCompletion": 8, "exchangeRate": 4.25}

        def provider(*args, **kwargs):
            task = next(iter(entra_api._tasks.values()))
            self.assertEqual((task.progress, task.stage, task.ai_status), (50, "overview", "running"))
            self.assertIsNone(task.document)
            self.assertEqual(json.loads(kwargs["json"]["messages"][1]["content"]), list(labels))
            for forbidden in (TENANT, "Private policy name", "Configuration baseline", "Graph did not return"):
                self.assertNotIn(forbidden, json.dumps(kwargs["json"]))
            return response

        def renderer(*args, **kwargs):
            task = next(iter(entra_api._tasks.values()))
            self.assertEqual((task.progress, task.stage, task.ai_status), (85, "render", "completed"))
            self.assertIsNone(task.document)
            return render_real(*args, **kwargs)

        render_real = entra_api.build_report
        with patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-provider-key", WRITER_DEPLOYMENT="fixture-deployment"), \
                patch("entra_api.WRITER_DEPLOYMENT", "fixture-deployment"), \
                patch("m365_final_config_agents.requests.post", side_effect=provider) as request_ai, \
                patch("entra_api.load_pricing_settings", return_value=settings), \
                patch("entra_api.build_report", side_effect=renderer):
            status, payload = self.export(["defaults", "policies"], rows)
        request_ai.assert_called_once()
        self.assertEqual(status, 202)
        task_id = json.loads(payload)["task_id"]
        task = json.loads(self.read(task_id)[1])
        self.assertEqual((task["progress"], task["status"]), (100, "completed"))
        self.assertEqual(task["cost_metrics"], {"llm_tokens_prompt": 2000, "llm_tokens_completion": 500})
        self.assertEqual(task["cost_summary"]["total_usd"], 0.008)
        self.assertEqual(task["cost_summary"]["total_myr"], 0.03)
        self.assertEqual(task["cost_summary"]["exchange_rate"], 4.25)
        doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertNotIn("Overview", paragraphs)
        self.assertNotIn("AI-generated overview", paragraphs)
        # Validated AI prose appears in the existing sections; no heading is added.
        for label, value in labels.items():
            if label != "Document Objective":
                self.assertIn(value, paragraphs)
        self.assertTrue(any(p.endswith("implemented within Client. " + labels["Document Objective"]) for p in paragraphs))
        self.assertFalse(any(p.text in labels.values() for p in doc.paragraphs if p.style.name.startswith("Heading")))
        # The AI overview replaces the fixed "Below are..." introduction and precedes the policies.
        self.assertNotIn("Below are the Conditional Access policies for Client.", paragraphs)
        overview = labels["Conditional Access Policies"]
        self.assertEqual(next(p for p in doc.paragraphs if p.text == overview).style.name, "Body Text")
        self.assertLess(paragraphs.index(overview), next(index for index, p in enumerate(doc.paragraphs)
                                                         if p.style.name == "Heading 3" and p.text == "3.2.1 Private policy name"))
        self.assertNotIn("Graph did not return the remainder.", paragraphs)  # Appendix A was removed on 2026-12-16 (owner decision).
        self.assertTrue(any(c.text == "Require one of the selected controls" for table in doc.tables for row in table.rows for c in row.cells))

    def test_unverified_rates_or_missing_usage_do_not_lock_cost(self):
        metrics = {"llm_tokens_prompt": 200, "llm_tokens_completion": 50}
        verified = {"llmDeployment": entra_api.WRITER_DEPLOYMENT, "llmBillingMode": "standard-token",
                    "llmInput": 2, "llmCompletion": 8, "exchangeRate": 4.25}
        for settings in (None, {"llmInput": 2}, {**verified, "llmDeployment": "another"},
                         {**verified, "llmBillingMode": "provisioned"},
                         {**verified, "exchangeRate": None}, {**verified, "llmInput": "nan"}):
            with patch("entra_api.load_pricing_settings", return_value=settings):
                self.assertIsNone(entra_api.lock_entra_cost(metrics, True))
        with patch("entra_api.load_pricing_settings") as load:
            self.assertIsNone(entra_api.lock_entra_cost(None, True))
            self.assertIsNone(entra_api.lock_entra_cost(metrics, False))
            load.assert_not_called()

    def test_partial_ai_descriptions_keep_usage_but_cached_tokens_do_not_lock_rates(self):
        response = Mock(status_code=200)
        response.json.return_value = {
            "choices": [{"finish_reason": "stop", "message": {"content": json.dumps({
                "Security Defaults": "Security Defaults provides baseline protections.",
                "Unexpected category": "This entry must be ignored.",
            })}}],
            "usage": {"prompt_tokens": 100, "completion_tokens": 22,
                      "prompt_tokens_details": {"cached_tokens": 10}},
        }
        rows = [
            {"category": "defaults", "result": {"status": "empty", "message": "No defaults were returned."}},
            {"category": "domains", "result": {"status": "empty", "message": "No domains were returned."}},
        ]
        with patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-provider-key"), \
                patch("m365_final_config_agents.requests.post", return_value=response) as request_ai, \
                patch("entra_api.load_pricing_settings") as pricing:
            status, payload = self.export(["defaults", "domains"], rows)
        self.assertEqual(status, 202)
        request_ai.assert_called_once()
        pricing.assert_not_called()
        task_id = json.loads(payload)["task_id"]
        task = json.loads(self.read(task_id)[1])
        self.assertEqual(task["ai_status"], "partial")
        self.assertEqual(task["cost_metrics"]["llm_tokens_prompt"], 100)
        self.assertIsNone(task["cost_summary"])
        doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertNotIn("Overview", paragraphs)
        self.assertNotIn("No domains were returned.", paragraphs)  # Appendix A was removed on 2026-12-16 (owner decision).
        self.assertNotIn("This entry must be ignored.", paragraphs)

    # Microsoft Entra ID reference alignment. Synthetic data only: no tenant, Graph or DNS access.
    @staticmethod
    def entra_bytes(sections):
        return entra_api.build_report("Example Project", "Example Client", TENANT,
                                      datetime(2026, 12, 9, tzinfo=timezone.utc), sections)

    @staticmethod
    def outline(doc):
        # Service headings after the cover, Executive Summary and Document Objective. Appendix A, previously the last
        # heading, was removed on 2026-12-16 (owner decision).
        return [p.text for p in doc.paragraphs if p.style.name in {"Heading 1", "Heading 2", "Heading 3"}][3:]

    def assert_toc_links_headings(self, doc):
        links = doc.element.body.xpath("./w:p/w:hyperlink")
        headings = [p for p in doc.paragraphs if p.style.name in {"Heading 1", "Heading 2", "Heading 3"}]
        self.assertEqual(len(links), len(headings))
        for link, heading in zip(links, headings):
            self.assertEqual(link.get(qn("w:anchor")), heading._p.xpath("./w:bookmarkStart")[0].get(qn("w:name")))
            self.assertEqual("".join(link.xpath(".//w:t/text()")), heading.text)
        # Numbered Heading 4/5 subsections stay out of the contents (TOC levels 1-3).
        lower = {p.text for p in doc.paragraphs if p.style.name in {"Heading 4", "Heading 5", "Body Heading 4",
                                                                   "Body Heading 5"}}
        self.assertFalse(lower & {"".join(link.xpath(".//w:t/text()")) for link in links})
        self.assertIn(r'TOC \o "1-3" \h \z', [s.strip() for s in doc.element.body.xpath(".//w:instrText/text()")])

    def test_enabled_methods_and_every_policy_get_numbered_toc_subsections(self):
        captured = lambda data: {"status": "captured", "message": None, "data": data}
        doc = Document(BytesIO(content := self.entra_bytes([
            ("Authentication Methods", "", captured({"policyVersion": "1.5", "authenticationMethodConfigurations": [
                {"id": "Fido2", "state": "enabled"}, {"id": "Sms", "state": "disabled", "isUsableForSignIn": False},
                {"id": "FutureMethod", "state": "enabled"}, {"id": "Email", "state": "enabled"},
                {"id": "Voice"}]})),
            ("Conditional Access Policies", POLICY, captured({"id": POLICY, "displayName": "Policy A", "state": "disabled"})),
            ("Conditional Access Policies", OTHER_POLICY, captured({"id": OTHER_POLICY, "displayName": "Policy B",
                                                                   "state": "enabledForReportingButNotEnforced"})),
            ("Conditional Access Policies", TENANT, captured({"id": TENANT, "displayName": "Policy C", "state": "enabled"})),
            ("Named Locations", POLICY, captured({"id": POLICY, "displayName": "HQ"})),
        ])))
        # Only primary methods are numbered; Passkey, SMS, Voice and unknown methods stay in the summary table and
        # the embedded method settings workbook, outside the contents.
        self.assertEqual(self.outline(doc), [
            "3.1 Authentication Methods", "3.1.1 Email OTP",
            "3.2 Conditional Access Policies", "3.2.1 Policy A", "3.2.2 Policy B", "3.2.3 Policy C", "3.2.4 Named Locations",
        ])
        self.assert_toc_links_headings(doc)
        lower = [(p.style.name, p.text) for p in doc.paragraphs if p.style.name in {"Body Heading 4", "Body Heading 5"}]
        for number in range(1, 4):
            for level, title in ((4, "1 Users"), (5, "1.1 Included Users"), (5, "1.2 Excluded Users"),
                                 (4, "2 Target Resources"), (5, "2.1 Include"), (5, "2.2 Exclude"), (4, "3 Network"),
                                 (4, "4 Conditions"), (4, "5 Grant Access"), (4, "6 Session")):
                self.assertIn((f"Body Heading {level}", f"3.2.{number}.{title}"), lower)
        self.assertIn(("Body Heading 4", "3.2.4.1 HQ"), lower)
        rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
        # Summary in the Entra admin center order: Method, Target, Enabled; unknown methods follow.
        summary = rows[rows.index(("Method", "Target", "Enabled")) + 1:][:5]
        self.assertEqual(summary, [("Passkey (FIDO2)", "Not available", "Yes"), ("SMS", "Not available", "No"),
                                   ("Voice call", "Not available", "Not available"),
                                   ("Email OTP", "Not available", "Yes"), ("FutureMethod", "Not available", "Yes")])
        # The policy inventory is an embedded workbook, not a body table; every policy keeps its ID.
        self.assertNotIn(("Policy Name", "State", "Created Date", "Last Modified", "Policy ID"), rows)
        inventory = embedded_sheets(content, "Conditional_Access_Policies.xlsx")["Policies"]
        self.assertEqual(inventory, [
            ("Policy Name", "State", "Created Date", "Last Modified", "Policy ID"),
            ("Policy A", "Off", "Not available", "Not available", POLICY),
            ("Policy B", "Report-only", "Not available", "Not available", OTHER_POLICY),
            ("Policy C", "On", "Not available", "Not available", TENANT)])
        # Methods without a numbered subsection keep their settings in the method settings workbook.
        details = embedded_sheets(content, "Authentication_Method_Settings.xlsx")["Method Settings"]
        self.assertEqual(list(dict.fromkeys(row[0] for row in details[1:])),
                         ["Passkey (FIDO2)", "SMS", "Voice call", "FutureMethod", "Authentication methods policy"])
        self.assertIn(("SMS", "Is Usable For Sign In", "No"), details)
        self.assertIn(("Authentication methods policy", "Policy Version", "1.5"), details)
        self.assertFalse(any(len(row) == 4 for row in rows if row and row[0] in {"Passkey (FIDO2)", "SMS"}))
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertLess(paragraphs.index("Additional Method Settings"),
                        len(paragraphs) - 1 - paragraphs[::-1].index("3.1.1 Email OTP"))  # body heading, not TOC

    def test_properties_without_overview_license_denial_and_mixed_selection(self):
        doc = Document(BytesIO(self.entra_bytes([
            ("Security Defaults", "", {"status": "captured", "message": None, "data": {"isEnabled": True}}),
            ("Security Defaults", "", {"status": "captured", "message": None,
                                       "data": {"Tenant properties": {"countryLetterCode": "MY", "street": None,
                                                                       "onPremisesSyncEnabled": None,
                                                                       "onPremisesLastSyncDateTime": None}}}),
            ("Domains and DNS Requirements", "contoso.example", {"status": "captured", "message": None, "data": {
                "id": "contoso.example", "isVerified": True, "Expected service DNS records": []}}),
        ])))
        self.assertEqual(self.outline(doc), ["3.1 Properties & Security Defaults", "3.2 Domain", "3.2.1 DNS Records Status",
                                             "3.2.2 MX Record Status", "3.2.3 DMARC Status"])
        self.assert_toc_links_headings(doc)
        headings = [p.text for p in doc.paragraphs if p.style.name == "Heading 4"]
        self.assertLess(headings.index("Tenant Properties"), headings.index("Security Defaults"))
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertIn("contoso.example: no DNS records are required.", paragraphs)
        # MX and DMARC stay present: every domain is Not checked, with the reason in place of a record.
        self.assertFalse(any("Public DNS lookup" in paragraph for paragraph in paragraphs))
        mx_dmarc = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows
                    if row.cells[0].text == "contoso.example" and len(row.cells) == 4]
        self.assertEqual(mx_dmarc, [("contoso.example", "Not a public domain name",
                                     "\u2014", "Not checked")] * 2)
        # Appendix A was removed on 2026-12-16 (owner decision): the domain health limitation is not printed.
        self.assertNotIn("Domain health status is not collected.", paragraphs)
        self.assertFalse(any("Microsoft Graph" in paragraph for paragraph in paragraphs))
        rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
        self.assertIn(("Domain Name", "Default", "Verification status"), rows)
        self.assertIn(("contoso.example", "Not available", "Verified"), rows)
        self.assertIn(("Street", "Not set"), rows)
        # Documented by Microsoft Graph: null means the tenant is not synchronized from on-premises.
        self.assertIn(("On Premises Sync Enabled", "No"), rows)
        self.assertIn(("On Premises Last Sync Date Time", "Not applicable"), rows)
        self.assertIn(("Is Enabled", "Yes"), rows)
        self.assertFalse(any("Healthy" in cell for row in rows for cell in row))
        self.assertNotIn("Service DNS records describe Microsoft 365 requirements. Public DNS lookup was not enabled "
                         "for this document, so MX and DMARC are shown as Not checked.", paragraphs)

        doc = Document(BytesIO(self.entra_bytes([
            ("Tenant Overview and Properties", "", {"status": "captured", "message": None, "data": [{
                "id": TENANT, "displayName": "Example organization", "tenantType": "AAD",
                "verifiedDomains": [{"name": "example.onmicrosoft.com", "isInitial": True}]}]}),
            ("Tenant Overview and Properties", "", {"status": "permission_denied",
                                                    "message": "License summary: Graph denied access."}),
        ])))
        self.assertEqual(self.outline(doc), ["3.1 Overview"])
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertIn("Some configuration information is not available.", paragraphs)
        self.assertNotIn("License summary: Graph denied access.", paragraphs)  # Appendix A was removed on 2026-12-16 (owner decision).
        self.assertNotIn("License Summary", paragraphs)
        cells = [c.text for table in doc.tables for row in table.rows for c in row.cells]
        for value in ("Example organization", "example.onmicrosoft.com", "AAD"):
            self.assertIn(value, cells)

        doc = Document(BytesIO(self.entra_bytes([
            ("Tenant Overview and Properties", "", {"status": "captured", "message": None,
                                                    "data": {"License subscriptions": []}}),
        ])))
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertEqual(after_heading(doc, "License Summary").cell(0, 1).text, "No records")
        self.assertNotIn("edition is inferred", "\n".join(paragraphs))

    def test_password_reset_methods_follow_migration_state(self):
        incomplete = "methods enabled only in the legacy password reset policy are not shown"
        methods = [{"id": "Sms", "state": "enabled"}, {"id": "Fido2", "state": "enabled"}, {"id": "Email", "state": "disabled"}]
        for state, listed in (("migrationComplete", True), ("migrationInProgress", True), ("preMigration", False),
                              (None, False)):
            with self.subTest(state=state):
                policy = {"authenticationMethodConfigurations": methods}
                if state:
                    policy["policyMigrationState"] = state
                doc = Document(BytesIO(self.entra_bytes([("Password Reset (SSPR)", "", {
                    "status": "partial", "message": "General-user settings unavailable.",
                    "data": {"Administrators can use SSPR": False, "Authentication methods policy": policy}})])))
                paragraphs = [p.text for p in doc.paragraphs]
                body = "\n".join(paragraphs)
                # The body carries the configuration only. Appendix A was removed on 2026-12-16 (owner decision):
                # the limitation notes are not printed.
                self.assertNotIn("Microsoft Graph", body)
                self.assertNotIn("migration", body)
                self.assertNotIn("applies to administrator accounts only", body)
                # The Authentication Method subsection is always present, whatever the migration state.
                self.assertEqual(self.outline(doc), ["3.1 Password Reset Properties", "3.1.1 Authentication Method"])
                rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
                # The general-user setting is never inferred from the administrator setting.
                self.assertEqual(rows[rows.index(("Setting", "Configuration")) + 1:][:2],
                                 [("Administrators can use self-service password reset", "No"),
                                  ("Method", "Enabled", "Usable for password reset") if listed else
                                  ("Status", "Not available")])
                self.assertEqual(("Method", "Enabled", "Usable for password reset") in rows, listed)
                # Methods follow the Entra admin center order.
                self.assertEqual([row for row in rows if row[0] in {"SMS", "Passkey (FIDO2)", "Email OTP"}],
                                 [("Passkey (FIDO2)", "Yes", "No"), ("SMS", "Yes", "Yes"), ("Email OTP", "No", "Yes")]
                                 if listed else [])
                following = after_heading(doc, "3.1.1 Authentication Method")
                self.assertEqual(isinstance(following, Table) and following.cell(0, 0).text == "Status"
                                 and following.cell(0, 1).text == "Not available", not listed)
                for note in ("offered for password reset only to users within the password reset scope", incomplete,
                             "come from the legacy password reset policy", "migration state was not collected"):
                    self.assertNotIn(note, body)
        doc = Document(BytesIO(self.entra_bytes([("Password Reset (SSPR)", "", {
            "status": "captured", "message": None, "data": {"Administrators can use SSPR": True}})])))
        self.assertEqual(self.outline(doc), ["3.1 Password Reset Properties", "3.1.1 Authentication Method"])
        paragraphs = [p.text for p in doc.paragraphs]
        self.assertEqual(after_heading(doc, "3.1.1 Authentication Method").cell(0, 1).text, "Not available")

    def test_password_reset_reports_a_gap_only_when_a_source_was_not_read(self):
        policy = {"policyMigrationState": "migrationComplete", "authenticationMethodConfigurations": []}
        both = {"Administrators can use SSPR": True, "Authentication methods policy": policy}
        # Earlier frontends always send partial; both sources read is complete for them too.
        for status, data, gap in (("partial", both, False), ("captured", both, False),
                                  ("partial", {"Authentication methods policy": policy}, True),
                                  ("partial", {"Administrators can use SSPR": True}, True)):
            with self.subTest(status=status, keys=list(data)):
                doc = Document(BytesIO(self.entra_bytes([("Password Reset (SSPR)", "", {
                    "status": status, "message": "Gap." if status == "partial" else None, "data": data})])))
                self.assertEqual("Some configuration information is not available." in
                                 [p.text for p in doc.paragraphs], gap)
                rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
                self.assertIn(("Administrators can use self-service password reset",
                               "Yes" if "Administrators can use SSPR" in data else "Not available"), rows)

    def test_users_workbook_blocks_formulas_and_keeps_empty_or_denied_states(self):
        hostile = ['=HYPERLINK("https://example.invalid")', "+SUM(1,2)", "-2+3", "@cmd"]
        rows = [("Users", f"12345678-0000-0000-0000-00000000010{index}", {"status": "captured", "message": None, "data": {
            "id": f"12345678-0000-0000-0000-00000000010{index}", "displayName": value, "assignedLicenses": []}})
                for index, value in enumerate(hostile)]
        content = self.entra_bytes(rows)
        sheets = embedded_sheets(content, "Users.xlsx")  # raises on any formula cell
        self.assertEqual([row[1] for row in sheets["Users"][1:]], hostile)
        self.assertEqual(list(sheets), ["Users", "Account Status"])
        self.assertEqual(list(sheets["Users"][0]), ["id", "displayName", "userPrincipalName", "userType",
                                                    "onPremisesSyncEnabled", "identities", "companyName", "creationType"])
        # Properties absent from the Graph record are marked, not invented.
        self.assertEqual(list(sheets["Users"][1][2:]), ["Not available"] * 6)
        self.assertEqual([row[1] for row in sheets["Account Status"][1:]], hostile)
        self.assertEqual({row[3] for row in sheets["Account Status"][1:]}, {"None"})
        text = "\n".join(p.text for p in Document(BytesIO(content)).paragraphs)
        self.assertNotIn("HYPERLINK", text)
        self.assertNotIn("ENTRA_USERS_WORKBOOK", text)
        for status, message in (("permission_denied", "Not available"), ("empty", "No records")):
            with self.subTest(status=status):
                content = self.entra_bytes([("Users", "", {"status": status, "message": "Fixture note."})])
                with zipfile.ZipFile(BytesIO(content)) as package:
                    self.assertFalse(any(name.startswith("word/embeddings/") for name in package.namelist()))
                paragraphs = [p.text for p in Document(BytesIO(content)).paragraphs]
                self.assertIn(message, status_values(Document(BytesIO(content))))
                self.assertNotIn("Detailed User Inventory", paragraphs)

    # Live-document review corrections. Synthetic data only: no tenant, Graph or DNS access.
    GROUP = "aaaaaaaa-0000-0000-0000-000000000001"
    USER_ONE = "bbbbbbbb-0000-0000-0000-000000000001"
    USER_TWO = "bbbbbbbb-0000-0000-0000-000000000002"
    LOCATION = "cccccccc-0000-0000-0000-000000000001"

    def review_sections(self):
        captured = lambda data: {"status": "captured", "message": None, "data": data}
        group, location = self.GROUP, self.LOCATION
        return [
            ("Users", self.USER_ONE, captured({
                "id": self.USER_ONE, "displayName": "Ana Admin", "userPrincipalName": "ana@contoso.example",
                "userType": "Member", "onPremisesSyncEnabled": None, "companyName": "Contoso", "creationType": None,
                "accountEnabled": False, "assignedLicenses": [{"skuId": "sku-1", "disabledPlans": []}],
                "identities": [{"signInType": "userPrincipalName", "issuer": "contoso.example",
                                "issuerAssignedId": "ana@contoso.example"},
                               {"signInType": "federated", "issuer": "idp.example"}]})),
            ("Authentication Methods", "", captured({"policyMigrationState": "migrationComplete",
                                                     "authenticationMethodConfigurations": [
                {"id": "Fido2", "state": "enabled", "includeTargets": [{"targetType": "group", "id": "all_users"}]},
                {"id": "SoftwareOath", "state": "disabled", "includeTargets": [], "excludeTargets": []},
                {"id": "TemporaryAccessPass", "state": "enabled", "defaultLifetimeInMinutes": 60,
                 "maximumLifetimeInMinutes": 480, "minimumLifetimeInMinutes": 60, "isUsableOnce": False,
                 "defaultLength": 8, "excludeTargets": [],
                 "includeTargets": [{"targetType": "group", "id": group, "isRegistrationRequired": False}]},
                {"id": "MicrosoftAuthenticator", "state": "enabled", "isSoftwareOathEnabled": False,
                 "featureSettings": {"displayAppInformationRequiredState": {
                     "state": "default", "includeTarget": {"targetType": "group", "id": "all_users"}}},
                 "includeTargets": [{"targetType": "group", "id": "all_users", "isRegistrationRequired": False,
                                     "authenticationMode": "any"}],
                 "excludeTargets": [{"targetType": "group", "id": group}]},
                {"id": "Email", "state": "enabled", "allowExternalIdToUseEmailOtp": "default", "includeTargets": [],
                 "excludeTargets": []},
            ]})),
            ("Conditional Access Policies", POLICY, captured({
                "id": POLICY, "displayName": "Admins MFA", "state": "enabledForReportingButNotEnforced",
                "createdDateTime": "2026-01-02T03:04:05Z", "modifiedDateTime": None, "templateId": None,
                "conditions": {
                    "clientAppTypes": ["all"], "signInRiskLevels": ["high"],
                    "users": {"includeUsers": [self.USER_ONE, self.USER_TWO], "excludeUsers": [],
                              "includeGroups": [group], "includeRoles": ["62e90394-69f5-4237-9190-012177145e10"],
                              "excludeGuestsOrExternalUsers": {
                                  "guestOrExternalUserTypes": "b2bCollaborationGuest,internalGuest",
                                  "externalTenants": {"membershipKind": "all"}}},
                    "applications": {"includeApplications": ["All"],
                                     "excludeApplications": ["00000002-0000-0ff1-ce00-000000000000"]},
                    "locations": {"includeLocations": ["All"], "excludeLocations": [location]}},
                "grantControls": {"operator": "OR", "builtInControls": ["mfa", "compliantDevice"]},
                "sessionControls": {"signInFrequency": {"value": 4, "type": "hours", "isEnabled": True}}})),
            ("Conditional Access Policies", OTHER_POLICY, captured({"id": OTHER_POLICY, "displayName": "Admins MFA",
                                                                   "state": "futureState"})),
            ("Conditional Access Policies", "", captured({"Reference names": {
                "users": {self.USER_TWO: "Ben Guest (ben@fabrikam.example)"}, "namedLocations": {location: "Head office"}}})),
            ("Domains and DNS Requirements", "contoso.example", captured({
                "id": "contoso.example", "isVerified": True, "isDefault": True, "Expected service DNS records": [
                    {"recordType": "Mx", "label": "contoso.example", "preference": 0, "ttl": 3600,
                     "mailExchange": "contoso-example.mail.protection.outlook.com", "supportedService": "Email",
                     "isOptional": False},
                    {"recordType": "Txt", "label": "contoso.example", "ttl": 3600, "supportedService": "Email",
                     "text": "v=spf1 include:spf.protection.outlook.com -all", "isOptional": False},
                    {"recordType": "CName", "label": "autodiscover.contoso.example", "ttl": 3600,
                     "canonicalName": "autodiscover.outlook.com", "supportedService": "email", "isOptional": False},
                    {"recordType": "Srv", "label": "contoso.example", "nameTarget": "sipdir.online.lync.com", "port": 443,
                     "priority": 100, "weight": 1, "protocol": "_tls", "service": "_sip", "ttl": 3600,
                     "supportedService": "OfficeCommunicationsOnline", "isOptional": True},
                    {"@odata.type": "#microsoft.graph.domainDnsUnavailableRecord", "label": "contoso.example",
                     "description": "Intune records unavailable", "ttl": 90, "supportedService": "Intune"}]})),
            ("Domains and DNS Requirements", "tenant.onmicrosoft.com", captured({
                "id": "tenant.onmicrosoft.com", "isVerified": True, "isDefault": False})),
        ]

    def review_document(self):
        content = self.entra_bytes(self.review_sections())
        doc = Document(BytesIO(content))
        rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
        return content, doc, rows, [p.text for p in doc.paragraphs]

    def test_review_users_workbook_reference_columns_and_readable_identities(self):
        content, doc, rows, paragraphs = self.review_document()
        sheets = embedded_sheets(content, "Users.xlsx")
        self.assertEqual(list(sheets), ["Users", "Account Status", "License Assignments"])
        self.assertEqual([list(row) for row in sheets["Users"]], [
            ["id", "displayName", "userPrincipalName", "userType", "onPremisesSyncEnabled", "identities",
             "companyName", "creationType"],
            [self.USER_ONE, "Ana Admin", "ana@contoso.example", "Member", "",
             '[{"signInType":"userPrincipalName","issuer":"contoso.example","issuerAssignedId":"ana@contoso.example"},'
             '{"signInType":"federated","issuer":"idp.example"}]', "Contoso", ""]])
        # Wide id, userPrincipalName and identities columns keep rows short.
        namespace = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        with zipfile.ZipFile(BytesIO(content)) as package, \
                zipfile.ZipFile(BytesIO(package.read("word/embeddings/Users.xlsx"))) as workbook:
            columns = ET.fromstring(workbook.read("xl/worksheets/sheet1.xml")).findall(".//s:col", namespace)
        widths = {int(column.get("min")): float(column.get("width")) for column in columns}
        self.assertGreaterEqual(widths[1], 38)
        self.assertGreaterEqual(widths[3], 44)
        self.assertGreaterEqual(widths[6], 100)
        self.assertEqual(list(sheets["Account Status"][1]), [self.USER_ONE, "Ana Admin", "False", "1 assignment(s)"])
        self.assertEqual(list(sheets["License Assignments"][1]), [self.USER_ONE, "1", "sku-1", "None"])
        # Word keeps a concise summary; the per-user rows live only in the workbook.
        self.assertIn(("Accounts disabled", "1"), rows)
        self.assertIn(("Synchronized from on-premises", "0"), rows)
        self.assertNotIn("ana@contoso.example", [cell for row in rows for cell in row])

    @staticmethod
    def section_tables(doc):
        """Heading 1-3 title -> (paragraph texts, table rows) up to the next Heading 1-3, in document order."""
        sections, current = {}, None
        for element in doc.element.body.iterchildren():
            if element.tag == qn("w:p"):
                paragraph = Paragraph(element, doc)
                if paragraph.style.name in {"Heading 1", "Heading 2", "Heading 3"}:
                    current = sections.setdefault(paragraph.text, ([], []))
                elif current is not None:
                    current[0].append((paragraph.style.name, paragraph.text))
            elif element.tag == qn("w:tbl") and current is not None:
                current[1].append([tuple(cell.text for cell in row.cells) for row in Table(element, doc).rows])
        return sections

    def test_review_primary_methods_email_otp_settings_and_additional_methods(self):
        content, doc, rows, paragraphs = self.review_document()
        outline = self.outline(doc)
        self.assertEqual(outline[outline.index("3.2 Authentication Methods"):outline.index("3.3 Conditional Access Policies")], [
            "3.2 Authentication Methods", "3.2.1 Email OTP", "3.2.2 Microsoft Authenticator",
            "3.2.3 Temporary Access Pass Settings", "3.2.4 Software OATH Tokens Settings"])
        self.assert_toc_links_headings(doc)
        sections = self.section_tables(doc)
        mini = [("Body Heading 4", "Enable and Target"), ("Body Heading 4", "Configure")]
        # Summary in the Entra admin center order, with portal-style targets and Yes/No states.
        overview, tables = sections["3.2 Authentication Methods"]
        self.assertEqual(tables, [[("Method", "Target", "Enabled"), ("Passkey (FIDO2)", "All users", "Yes"),
                                   ("Microsoft Authenticator", "All users", "Yes"),
                                   ("Temporary Access Pass", "1 group", "Yes"), ("Software OATH tokens", "None", "No"),
                                   ("Email OTP", "None", "Yes")]])
        # No policy settings or additional-methods tables in the body: they are in the embedded workbook.
        self.assertIn(("Body Heading 4", "Additional Method Settings"), overview)
        details = embedded_sheets(content, "Authentication_Method_Settings.xlsx")["Method Settings"]
        self.assertIn(("Passkey (FIDO2)", "Target", "All users"), details)
        self.assertIn(("Authentication methods policy", "Policy Migration State", "migrationComplete"), details)
        self.assertFalse(any("Policy settings" in p.text or "Additional authentication methods" in p.text
                             for p in doc.paragraphs))
        email = sections["3.2.1 Email OTP"]
        self.assertEqual([item for item in email[0] if item[0] == "Body Heading 4"], mini)
        # An enabled method with an empty target list is not assumed to target All users: the returned list has none.
        # (A list that was not returned is Not available; see the summary test above.)
        self.assertEqual(email[1], [
            [("Setting", "Configuration"), ("Enable", "Yes"), ("Target", "None"), ("Included groups", "None"),
             ("Excluded groups", "None")],
            [("Setting", "Configuration"), ("Allow external users to use email OTP", "Default")]])
        authenticator = sections["3.2.2 Microsoft Authenticator"]
        self.assertEqual([item for item in authenticator[0] if item[0] == "Body Heading 4"], mini)
        self.assertEqual(authenticator[1][0], [
            ("Setting", "Configuration"), ("Enable", "Yes"), ("Target", "All users"), ("Included groups", "All users"),
            ("Excluded groups", self.GROUP), ("Registration", "Optional"), ("Authentication mode", "Any")])
        for row in (("Allow use of Microsoft Authenticator OTP", "No"),
                    ("Show application name in push and passwordless notifications", "Microsoft managed"),
                    ("Show application name in push and passwordless notifications – included", "All users")):
            self.assertIn(row, authenticator[1][1])
        tap = sections["3.2.3 Temporary Access Pass Settings"]
        self.assertIn(("Included groups", self.GROUP), tap[1][0])
        for row in (("Minimum lifetime", "1 Hour (60 minutes)"), ("Maximum lifetime", "8 Hours (480 minutes)"),
                    ("One-time use", "No"), ("Length (characters)", "8")):
            self.assertIn(row, tap[1][1])
        oath = sections["3.2.4 Software OATH Tokens Settings"]
        # Software OATH tokens: Enable and Target only, no Configure heading or statement.
        # Stage B (2026-12-16): the Azure-style lead-in names the method before its table.
        self.assertEqual([style for style, _ in oath[0]], ["Normal", "Body Heading 4", "Caption"])
        self.assertEqual(oath[0][0][1], "The table below shows the configuration of Software OATH Tokens Settings.")
        self.assertEqual(oath[0][1][1], "Enable and Target")
        self.assertTrue(oath[0][2][1].endswith("Software OATH Tokens Settings – Enable and target"))
        self.assertEqual(oath[1], [[("Setting", "Configuration"), ("Enable", "No"), ("Target", "None"),
                                    ("Included groups", "None"), ("Excluded groups", "None")]])
        self.assertFalse(any("No additional configuration settings" in p.text for p in doc.paragraphs))
        # Passkey stays in the summary and the workbook, without a numbered subsection.
        self.assertNotIn("3.2.5 Passkey (FIDO2)", paragraphs)

    def test_review_conditional_access_inventory_states_names_and_numbered_sections(self):
        content, doc, rows, paragraphs = self.review_document()
        # The inventory is the embedded Conditional_Access_Policies.xlsx workbook, not a Word table.
        self.assertNotIn(("Policy Name", "State", "Created Date", "Last Modified", "Policy ID"), rows)
        inventory = embedded_sheets(content, "Conditional_Access_Policies.xlsx")["Policies"]
        # Duplicate names stay separate with their IDs; unknown states are preserved; null dates are distinguished
        # from missing ones.
        self.assertEqual(inventory[1:], [
            ("Admins MFA", "Report-only", "2026-01-02 03:04 UTC", "Not set", POLICY),
            ("Admins MFA", "futureState", "Not available", "Not available", OTHER_POLICY)])
        start = len(paragraphs) - 1 - paragraphs[::-1].index("3.3 Conditional Access Policies")  # body, not TOC
        self.assertIn("Conditional Access Policy Inventory", paragraphs)
        self.assertFalse(any("Created By" in text for text in paragraphs[start:]))
        # Appendix A was removed on 2026-12-16 (owner decision): the Created By limitation is not printed.
        self.assertFalse(any(text.startswith("Created By is not collected") for text in paragraphs))
        self.assertEqual(m365_final_config_agents.CA_STATES, {"enabled": "On", "disabled": "Off",
                                                  "enabledForReportingButNotEnforced": "Report-only"})
        for row in (("Users", "Ana Admin (ana@contoso.example)\nBen Guest (ben@fabrikam.example)"),
                    ("Groups", self.GROUP), ("Directory roles", "Global Administrator"),
                    ("Guest or external users", "B2B collaboration guest users\nLocal guest users\nExternal tenants: All"),
                    ("Resources (cloud apps)", "All resources (formerly all cloud apps)"),
                    ("Resources (cloud apps)", "Office 365 Exchange Online"),
                    ("Include", "Any network or location"), ("Exclude", "Head office"),
                    ("Client apps", "All client apps"), ("Access", "Grant access"),
                    ("For multiple controls", "Require one of the selected controls"),
                    ("Sign-in frequency", "Enabled, 4 hours")):
            self.assertIn(row, rows)
        # Network locations are not repeated under Conditions.
        conditions = paragraphs.index("3.3.1.4 Conditions")  # Heading 4: not in the TOC
        cells = [cell for row in rows for cell in row]
        self.assertEqual(cells.count("Head office"), 1)
        self.assertEqual(cells.count("Any network or location"), 1)
        self.assertNotIn("Not configured based on design requirements", "\n".join(paragraphs))
        lower = [(p.style.name, p.text) for p in doc.paragraphs if p.style.name in {"Body Heading 4", "Body Heading 5"}]
        self.assertIn(("Body Heading 5", "3.3.2.1.1 Included Users"), lower)
        self.assertIn(("Body Heading 4", "3.3.2.6 Session"), lower)
        self.assertGreater(conditions, paragraphs.index("3.3.1.3 Network"))
        self.assert_toc_links_headings(doc)

    def test_review_domain_inventory_and_compact_dns_records(self):
        _, doc, rows, paragraphs = self.review_document()
        self.assertIn(("Domain Name", "Default", "Verification status"), rows)
        self.assertIn(("contoso.example", "Yes", "Verified"), rows)
        self.assertIn(("tenant.onmicrosoft.com", "No", "Verified"), rows)
        for row in (
            ("MX", "Expected record", "contoso.example", "contoso-example.mail.protection.outlook.com (Priority 0)",
             "1 Hour (3600 seconds)"),
            ("TXT", "Expected record", "contoso.example", "v=spf1 include:spf.protection.outlook.com -all",
             "1 Hour (3600 seconds)"),
            ("CNAME", "Expected record", "autodiscover.contoso.example", "autodiscover.outlook.com",
             "1 Hour (3600 seconds)"),
            ("SRV", "Expected record (optional)", "contoso.example",
             "sipdir.online.lync.com: Port 443, Priority 100, Weight 1", "1 Hour (3600 seconds)"),
            ("Not applicable", "Not available", "contoso.example", "Intune records unavailable", "90 seconds"),
        ):
            self.assertIn(row, rows)
        captions = [p for p in paragraphs if p.startswith("Table ") and "DNS Records Status –" in p]
        # Mixed-case service names (Email, email) share one table per domain and service.
        self.assertEqual([caption.split(". ", 1)[1] for caption in captions], [
            "DNS Records Status – contoso.example – Exchange Online (Email)",
            "DNS Records Status – contoso.example – Teams and Skype for Business (OfficeCommunicationsOnline)",
            "DNS Records Status – contoso.example – Intune (Intune)"])
        cells = [cell for row in rows for cell in row]
        for raw in ("Mx", "Txt", "CName", "Srv", "OK", "Healthy"):
            self.assertNotIn(raw, cells)
        self.assertFalse(any("Graph Type" in cell or "domainDns" in cell for cell in cells))
        self.assertNotIn("Domain Details", paragraphs)

    def test_review_mx_and_dmarc_list_ineligible_domains_as_not_checked(self):
        args = self.dns_render_args()
        args = args[:4] + ([section for section in args[4]
                            if section[1] in ("unverified.com", "intranet.corp")],) + args[5:]
        args = entra_api.add_public_dns(args, json.dumps({"capturedAt": "2026-12-09T01:02:03Z",
                                                          "resolvers": ["1.1.1.1"], "domains": []}))
        doc = Document(BytesIO(m365_final_config_docx.build_report(*args[:5])))
        self.assertEqual(self.outline(doc), ["3.1 Domain", "3.1.1 MX Record Status", "3.1.2 DMARC Status"])
        rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
        for header in (("Domain", "Mail Exchange", "Priority", "Status"), ("Domain", "DMARC Record", "Policy", "Status")):
            self.assertIn(header, rows)
        self.assertEqual(rows.count(("unverified.com", "Domain not verified", "\u2014", "Not checked")), 2)
        self.assertEqual(rows.count(("intranet.corp", "Not a public domain name", "\u2014", "Not checked")), 2)
        paragraphs = [p.text for p in doc.paragraphs]
        body = paragraphs  # Appendix A was removed on 2026-12-16 (owner decision).
        self.assertFalse(any("lookup" in paragraph.lower() for paragraph in body))

    def test_review_entra_empty_and_denied_wording_is_scoped_to_entra(self):
        self.assertEqual(m365_final_config_agents.ENTRA_AVAILABILITY, {
            "empty": "No records", "permission_denied": "Not available", "unsupported": "Not supported"})
        for status, message in (("empty", "No records"), ("permission_denied", "Not available"),
                                ("unsupported", "Not supported")):
            with self.subTest(status=status):
                doc = Document(BytesIO(self.entra_bytes([("Groups", "", {"status": status, "message": "Note."})])))
                self.assertEqual(status_values(doc), [message])
        # The shared defaults used by the other services are compact status tables with the same distinct values.
        blocks = []
        m365_final_config_agents.add_category_availability(blocks, SimpleNamespace(results=[("", {"status": "empty"})]), False)
        self.assertEqual(status_blocks(blocks), ["No records"])

    def test_documented_service_and_workload_values_have_readable_names(self):
        from m365_final_config_agents import domain_capabilities, resolved_list
        self.assertEqual(domain_capabilities({"capabilities": "Email, OfficeCommunicationsOnline, FutureService"}),
                         "Exchange Online (Email)\nTeams and Skype for Business (OfficeCommunicationsOnline)\nFutureService")
        self.assertEqual((domain_capabilities({}), domain_capabilities({"capabilities": None}),
                          domain_capabilities({"capabilities": ""})), ("Not available", "Not set", "None"))
        self.assertEqual(resolved_list("applications", ["ServicePrincipalsInMyTenant", "AllAgentIdResources"], {}),
                         "All service principals in the tenant\nAllAgentIdResources")

    def test_review_null_false_zero_and_missing_values_stay_distinct(self):
        self.assertEqual([m365_final_config_agents.entra_value(value) for value in (None, False, 0, [], {}, "", ["a", None])],
                         ["Not set", "No", "0", "None", "None", "None", "a\nNot set"])
        rows = dict(m365_final_config_agents.entra_rows({"zero": 0, "off": False, "missing": None, "empty": []}))
        self.assertEqual(rows, {"Zero": "0", "Off": "No", "Missing": "Not set", "Empty": "None"})

    def test_group_names_resolve_in_methods_and_policies_and_keep_object_ids(self):
        captured = lambda data: {"status": "captured", "message": None, "data": data}
        finance, unresolved = self.GROUP, "aaaaaaaa-0000-0000-0000-000000000009"
        names = {"Reference names": {"users": {}, "namedLocations": {}, "groups": {finance: "Finance Team"}}}
        doc = Document(BytesIO(self.entra_bytes([
            ("Authentication Methods", "", captured({"authenticationMethodConfigurations": [
                {"id": "TemporaryAccessPass", "state": "enabled", "excludeTargets": [{"targetType": "group", "id": unresolved}],
                 "includeTargets": [{"targetType": "group", "id": finance, "isRegistrationRequired": False}]},
                {"id": "MicrosoftAuthenticator", "state": "enabled", "excludeTargets": [],
                 "featureSettings": {"displayAppInformationRequiredState": {
                     "state": "enabled", "includeTarget": {"targetType": "group", "id": finance}}},
                 "includeTargets": [{"targetType": "group", "id": "all_users"}]}]})),
            ("Authentication Methods", "", captured(names)),
            ("Conditional Access Policies", POLICY, captured({"id": POLICY, "displayName": "Policy A", "state": "enabled",
                "conditions": {"users": {"includeGroups": [finance, unresolved], "excludeGroups": [finance.upper()]}}})),
            ("Conditional Access Policies", "", captured(names)),
        ])))
        rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
        labelled = f"Finance Team ({finance})"
        for row in (("Included groups", labelled), ("Excluded groups", unresolved), ("Registration", "Optional"),
                    ("Show application name in push and passwordless notifications – included", labelled),
                    ("Included groups", "All users"), ("Groups", f"{labelled}\n{unresolved}"),
                    ("Groups", f"Finance Team ({finance})"), ("Temporary Access Pass", "1 group", "Yes")):
            self.assertIn(row, rows)
        # The reference rows are supplementary: they add no table or method of their own.
        self.assertFalse(any("Reference names" in c.text for table in doc.tables for row in table.rows for c in row.cells))

    def test_large_policy_lists_move_to_named_workbooks_with_ids_and_threshold(self):
        captured = lambda data: {"status": "captured", "message": None, "data": data}
        roles = [f"eeeeeeee-0000-0000-0000-{index:012d}" for index in range(20)]
        users = [f"ffffffff-0000-0000-0000-{index:012d}" for index in range(21)]
        apps = [f"abababab-0000-0000-0000-{index:012d}" for index in range(25)]
        policy = {"id": POLICY, "displayName": "Large: lists/policy", "state": "enabled",
                  "conditions": {"clientAppTypes": ["exchangeActiveSync", "other"],
                                 "insiderRiskLevels": ["elevated"],
                                 "platforms": {"includePlatforms": ["android", "iOS"]},
                                 "authenticationFlows": {"transferMethods": "deviceCodeFlow,authenticationTransfer"},
                                 "users": {"includeRoles": roles, "excludeUsers": users, "excludeGroups": [self.GROUP]},
                                 "applications": {"includeApplications": apps, "excludeApplications": []}},
                  "grantControls": {"operator": "AND", "builtInControls": ["riskRemediation"]},
                  "sessionControls": {"persistentBrowser": {"mode": "never", "isEnabled": False},
                                      "signInFrequency": {"isEnabled": False}, "disableResilienceDefaults": False}}
        names = {"Reference names": {"users": {users[0]: "Ana Admin (ana@contoso.example)"}, "namedLocations": {},
                                     "groups": {self.GROUP: "Finance Team"}}}
        content = self.entra_bytes([("Conditional Access Policies", POLICY, captured(policy)),
                                    ("Conditional Access Policies", "", captured(names))])
        doc = Document(BytesIO(content))
        sections = self.section_tables(doc)
        paragraphs, tables = sections["3.1.1 Large: lists/policy"]
        rows = [row for table in tables for row in table]
        # 20 entries stay in Word; more than 20 move to the policy's workbook, complete and with original IDs.
        self.assertIn(("Directory roles", "\n".join(roles)), rows)
        filename = "CA_3_1_1_Users_Large_lists_policy.xlsx"
        excluded = embedded_sheets(content, filename)
        self.assertEqual(list(excluded), ["Excluded Users"])
        self.assertEqual(excluded["Excluded Users"][0], ("Type", "Name", "ID"))
        self.assertEqual(excluded["Excluded Users"][1], ("Users", "Ana Admin (ana@contoso.example)", users[0]))
        self.assertEqual([row[2] for row in excluded["Excluded Users"][1:]], users + [self.GROUP])
        self.assertEqual(excluded["Excluded Users"][-1], ("Groups", "Finance Team", self.GROUP))
        resources = embedded_sheets(content, "CA_3_1_1_Target_Resources_Large_lists_policy.xlsx")["Include"]
        self.assertEqual([row[2] for row in resources[1:]], apps)
        # Word keeps a short summary only: no list is duplicated in both Word and Excel.
        self.assertIn(("Normal", "22 entries (Users: 21; Groups: 1)."), paragraphs)
        self.assertIn(("Normal", "25 entries (Resources (cloud apps): 25)."), paragraphs)
        cells = {cell for row in rows for cell in row}
        self.assertFalse(any(users[5] in cell or apps[5] in cell for cell in cells))
        # Readable condition and grant values; unconfigured session controls read Status: Not configured.
        for row in (("Client apps", "Exchange ActiveSync clients\nOther clients"), ("Insider risk", "Elevated"),
                    ("Device platforms – include", "Android\niOS"),
                    ("Authentication flows", "Device code flow\nAuthentication transfer"),
                    ("Controls", "Require risk remediation")):
            self.assertIn(row, rows)
        session = paragraphs.index(("Body Heading 4", "3.1.1.6 Session"))
        self.assertEqual(after_heading(Document(BytesIO(content)), "3.1.1.6 Session").cell(0, 1).text, "Not configured")
        with zipfile.ZipFile(BytesIO(content)) as package:
            self.assertEqual(sorted(name for name in package.namelist() if name.startswith("word/embeddings/")), [
                "word/embeddings/CA_3_1_1_Target_Resources_Large_lists_policy.xlsx",
                "word/embeddings/CA_3_1_1_Users_Large_lists_policy.xlsx",
                "word/embeddings/Conditional_Access_Policies.xlsx"])

    def test_named_workbooks_fall_back_to_complete_word_tables_beyond_the_workbook_limit(self):
        from m365_final_config_agents import ReportParagraph, ReportTable
        from m365_final_config_docx import prepare_embedded_tables
        blocks = []
        # The embedded-workbook limit is 16 (owner decision D4, 2026-12-16; previously 8).
        for index in range(1, 18):
            blocks += [ReportTable([(f"Users", f"user-{index}-{item}", f"id-{index}-{item}") for item in range(25)],
                                   ("Type", "Name", "ID"), kind="detail",
                                   workbook=(f"CA_{index}_Users.xlsx", "Included Users"), summary="25 entries."),
                       ReportParagraph(f"Table {index}. Policy {index}", style="Caption")]
        prepared, workbooks = prepare_embedded_tables(blocks, reserved=1)
        # Fifteen workbooks fit next to one reserved service workbook; the rest stay complete in Word.
        self.assertEqual([item[0] for item in workbooks], [f"CA_{index}_Users.xlsx" for index in range(1, 16)])
        kept = [block for block in prepared if isinstance(block, ReportTable)]
        self.assertEqual([len(block.rows) for block in kept], [25, 25])
        self.assertEqual(kept[1].rows[-1], ("Users", "user-17-24", "id-17-24"))
        self.assertEqual([block.value for block in prepared if isinstance(block, ReportParagraph)
                          and block.style == "Caption"], ["Table 1. Policy 16", "Table 2. Policy 17"])
        self.assertEqual(sum(block.value == "25 entries." for block in prepared if isinstance(block, ReportParagraph)), 15)

    def test_identities_are_compact_json_and_keep_empty_and_missing_states(self):
        captured = lambda data: {"status": "captured", "message": None, "data": data}
        identities = [{"signInType": "emailAddress", "issuer": "contoso.example", "issuerAssignedId": "a@contoso.example"},
                      {"signInType": "federated", "issuer": "idp.example", "issuerAssignedId": None}]
        content = self.entra_bytes([
            ("Users", self.USER_ONE, captured({"id": self.USER_ONE, "displayName": "Two identities",
                                               "userPrincipalName": "x@contoso.example", "identities": identities})),
            ("Users", self.USER_TWO, captured({"id": self.USER_TWO, "displayName": "Empty", "identities": []})),
            ("Users", POLICY, captured({"id": POLICY, "displayName": "Missing"})),
            ("Users", OTHER_POLICY, captured({"id": OTHER_POLICY, "displayName": "Null", "identities": None})),
        ])
        values = [row[5] for row in embedded_sheets(content, "Users.xlsx")["Users"][1:]]
        self.assertEqual(json.loads(values[0]), identities)
        self.assertEqual(values[0], json.dumps(identities, separators=(",", ":")))
        # The issuer and ID are never rebuilt from userPrincipalName.
        self.assertNotIn("x@contoso.example", values[0])
        self.assertEqual(values[1:], ["[]", "Not available", ""])
        paragraphs = [p.text for p in Document(BytesIO(content)).paragraphs]
        detailed = paragraphs.index("Detailed User Inventory")
        self.assertEqual(paragraphs[detailed + 1:detailed + 3], ["", "\tUsers.xlsx"])
        self.assertFalse(any("reference export" in text or "Download the DOCX" in text for text in paragraphs))

    def test_methods_missing_from_the_policy_are_not_printed(self):
        captured = lambda data: {"status": "captured", "message": None, "data": data}
        paragraphs = [p.text for p in Document(BytesIO(self.entra_bytes([
            ("Authentication Methods", "", captured({"authenticationMethodConfigurations": [
                {"id": identifier, "state": "disabled", "includeTargets": [{"targetType": "group", "id": "all_users"}]}
                for identifier in m365_final_config_agents.METHOD_ORDER if identifier != "HardwareOath"]}))]))).paragraphs]
        # Appendix A was removed on 2026-12-16 (owner decision): these notes are not printed.
        self.assertFalse(any("authentication methods policy" in paragraph for paragraph in paragraphs))
        self.assertFalse(any("Appendix" in paragraph for paragraph in paragraphs))

    def test_conditional_access_subsections_stay_out_of_entra_purview_toc(self):
        from purview_config import CATEGORIES as PURVIEW, build_purview_fixture_section, validate_purview_fixture
        keys = tuple(PURVIEW)
        body = json.dumps({"provenance": "synthetic", "results": [
            {"categoryId": key, "command": PURVIEW[key][1], "capturedAt": "2026-12-02T01:00:00Z", "status": "captured",
             "records": [{"Name": f"Synthetic {key}"}]} for key in keys]}).encode()
        purview = build_purview_fixture_section(validate_purview_fixture(keys, body))
        entra = m365_final_config_agents.entra_service_section("Example Client", datetime(2026, 12, 9, tzinfo=timezone.utc),
                                                   self.review_sections())
        for services in ([entra], [entra, purview], [purview, entra]):
            with self.subTest(services=[service.service_id for service in services]):
                with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
                    doc = Document(BytesIO(m365_final_config_docx.build_m365_report("P", "Example Client", TENANT, services)))
                depth = 4 if len(services) == 2 else 3
                self.assertEqual([s.strip() for s in doc.element.body.xpath(".//w:instrText/text()")],
                                 [f'TOC \\o "1-{depth}" \\h \\z'])
                linked = ["".join(link.xpath(".//w:t/text()")) for link in doc.element.body.xpath("./w:p/w:hyperlink")]
                entra_number = "3" if services[0] is entra else "4"
                prefix = f"{entra_number}.3."
                # Individual policies stay in the contents; their configuration subsections never do.
                self.assertEqual([text for text in linked if text.startswith(prefix)],
                                 [f"{prefix}1 Admins MFA", f"{prefix}2 Admins MFA"])
                body_headings = [p for p in doc.paragraphs if p.style.name.startswith("Body Heading")]
                numbered = [p for p in body_headings if p.text.startswith(prefix)]
                self.assertEqual(len(numbered), 20)
                self.assertTrue(all(re.match(rf"{re.escape(prefix)}[12](\.\d+){{1,2}} ", p.text) for p in numbered))
                # Authentication method and inventory mini headings use the same body heading style, as do the
                # headings above embedded workbooks (never contents entries; Stage B, 2026-12-16).
                self.assertEqual(sorted({p.text for p in body_headings if p not in numbered}),
                                 ["Additional Method Settings", "Conditional Access Policy Inventory", "Configure",
                                  *(["Detailed DLP Inventory"] if len(services) == 2 else []),
                                  "Detailed User Inventory", "Enable and Target"])
                self.assertFalse({p.text for p in body_headings} & set(linked))
                for level in (4, 5):
                    style = doc.styles[f"Body Heading {level}"]
                    self.assertEqual(style.base_style.name, f"Heading {level}")
                    # Body-text outline level: Word's \o and \u TOC switches skip it after a full update.
                    self.assertEqual(style.element.xpath("./w:pPr/w:outlineLvl/@w:val"), ["9"])
                if len(services) == 2:
                    purview_number = "4" if services[0] is entra else "3"
                    self.assertTrue(any(re.match(rf"{purview_number}\.\d+\.\d+\.\d+ ", text) for text in linked))
                    self.assertTrue(all(p.style.name.startswith("Heading") for p in doc.paragraphs
                                        if p.text.startswith(purview_number + ".") and "Heading" in p.style.name))

    def dns_render_args(self):
        def domain(name, verified=True, expected=None):
            data = {"id": name, "isVerified": verified}
            if expected is not None:
                data["Expected service DNS records"] = expected
            return ("Domains and DNS Requirements", name, {"status": "captured", "message": None, "data": data})
        return ("Example Project", "Example Client", TENANT, datetime(2026, 12, 9, tzinfo=timezone.utc), [
            domain("contoso.com", expected=[{"recordType": "MX", "label": "contoso.com",
                                             "mailExchange": "contoso-com.mail.protection.outlook.com"}]),
            domain("fabrikam.net", expected=[{"recordType": "MX", "mailExchange": "fabrikam-net.mail.protection.outlook.com"}]),
            domain("lookup.org"), domain("unverified.com", verified=False),
            domain("tenant.onmicrosoft.com", expected=[{"recordType": "MX",
                                                        "mailExchange": "tenant.mail.protection.outlook.com"}]),
            domain("intranet.corp"), domain("refused.org"), domain("absent.org"),
        ], None)

    @staticmethod
    def dns_reads():
        lookup = lambda status, records=(): {"status": status, "records": list(records)}
        return {"capturedAt": "2026-12-09T01:02:03Z", "resolvers": ["1.1.1.1", "8.8.8.8"], "domains": [
            {"domain": "contoso.com",
             "mx": lookup("found", [{"priority": 0, "exchange": "contoso-com.mail.protection.outlook.com"},
                                    {"priority": 10, "exchange": "backup.contoso.com"}]),
             "dmarc": lookup("found", ["v=DMARC1; p=reject; rua=mailto:dmarc@contoso.com"])},
            {"domain": "fabrikam.net", "mx": lookup("null_mx", [{"priority": 0, "exchange": ""}]),
             "dmarc": lookup("multiple", ["v=DMARC1; p=none", "v=DMARC1; p=quarantine"])},
            {"domain": "lookup.org", "mx": lookup("timeout"), "dmarc": lookup("invalid", ["v=DMARC1; rua=mailto:a@lookup.org"])},
            {"domain": "tenant.onmicrosoft.com",
             "mx": lookup("found", [{"priority": 0, "exchange": "other.mail.protection.outlook.com"}]),
             "dmarc": lookup("missing")},
            {"domain": "refused.org", "mx": lookup("refused"), "dmarc": lookup("servfail")},
            {"domain": "absent.org", "mx": lookup("nxdomain"), "dmarc": lookup("lookup_failed")},
        ]}

    def test_public_dns_observations_render_published_missing_failed_and_not_checked_states(self):
        args = entra_api.add_public_dns(self.dns_render_args(), json.dumps(self.dns_reads()))
        self.assertEqual(args[4][-1][2]["status"], "partial")
        content = m365_final_config_docx.build_report(*args[:5])
        doc = Document(BytesIO(content))
        self.assertEqual(self.outline(doc), ["3.1 Domain", "3.1.1 DNS Records Status", "3.1.2 MX Record Status",
                                             "3.1.3 DMARC Status"])
        self.assert_toc_links_headings(doc)
        mx = next(t for t in doc.tables if tuple(c.text for c in t.rows[0].cells) == ("Domain", "Mail Exchange", "Priority", "Status"))
        dmarc = next(t for t in doc.tables if tuple(c.text for c in t.rows[0].cells) == ("Domain", "DMARC Record", "Policy", "Status"))
        dash = "\u2014"
        self.assertEqual([tuple(c.text for c in row.cells) for row in mx.rows[1:]], [
            # Multiple MX records are kept, each with its priority; the expected Microsoft 365 host is marked.
            ("contoso.com", "contoso-com.mail.protection.outlook.com (expected by Microsoft 365)", "0", "Published"),
            ("contoso.com", "backup.contoso.com", "10", "Published"),
            ("fabrikam.net", "Null MX (the domain accepts no email)", "0", "Published"),
            ("lookup.org", "Query timed out", dash, "Lookup failed"),
            ("unverified.com", "Domain not verified", dash, "Not checked"),
            ("tenant.onmicrosoft.com", "other.mail.protection.outlook.com", "0", "Published"),
            ("intranet.corp", "Not a public domain name", dash, "Not checked"),
            ("refused.org", "Query refused by the DNS resolver", dash, "Lookup failed"),
            ("absent.org", "Domain not found in public DNS", dash, "Not published"),
        ])
        self.assertEqual([tuple(c.text for c in row.cells) for row in dmarc.rows[1:]], [
            ("contoso.com", "v=DMARC1; p=reject; rua=mailto:dmarc@contoso.com", "reject", "Published"),
            ("fabrikam.net", "v=DMARC1; p=none\nv=DMARC1; p=quarantine", "Not applied (multiple records)", "Published"),
            # No policy is inferred for a record without a valid p= tag.
            ("lookup.org", "v=DMARC1; rua=mailto:a@lookup.org", "Not valid", "Published"),
            ("unverified.com", "Domain not verified", dash, "Not checked"),
            ("tenant.onmicrosoft.com", "No DMARC record", dash, "Not published"),
            ("intranet.corp", "Not a public domain name", dash, "Not checked"),
            ("refused.org", "DNS resolver failure", dash, "Lookup failed"),
            ("absent.org", "Lookup error", dash, "Lookup failed"),
        ])
        paragraphs = [p.text for p in doc.paragraphs]
        # Expected Microsoft 365 MX hosts that were not observed are reported; a lookup failure proves nothing.
        self.assertIn("Expected Microsoft 365 MX record not observed in public DNS: fabrikam.net "
                      "(fabrikam-net.mail.protection.outlook.com); tenant.onmicrosoft.com "
                      "(tenant.mail.protection.outlook.com).", paragraphs)
        rows = [tuple(c.text for c in row.cells) for table in doc.tables for row in table.rows]
        # Expected records stay separate from the observations and are never labelled OK or Healthy.
        self.assertIn(("MX", "Expected record", "contoso.com", "contoso-com.mail.protection.outlook.com",
                       "Not available"), rows)
        self.assertFalse(any(cell in {"OK", "Healthy"} for row in rows for cell in row))
        text = "\n".join(paragraphs)
        body = text  # Appendix A was removed on 2026-12-16 (owner decision): lookup sources and times are not printed.
        for internal in ("observed at", "Not looked up", "public DNS resolvers", "Source: public DNS",
                         "One or more lookups failed.", "Public DNS results do not prove domain ownership."):
            self.assertNotIn(internal, body)

    def test_dmarc_policy_parses_valid_records_only(self):
        policy = m365_final_config_agents.dmarc_policy
        self.assertEqual(policy("v=DMARC1; p=reject; rua=mailto:a@contoso.com"), "reject")
        self.assertEqual(policy("v=DMARC1;p=Quarantine"), "quarantine")
        self.assertEqual(policy("v = DMARC1 ; p = none ;"), "none")
        for record in ("v=DMARC1", "v=DMARC1; p=block", "v=DMARC1; p=none; p=reject", "v=dmarc1; p=reject",
                       "p=reject; v=DMARC1", "v=DMARC1; p reject", " v=DMARC1; p=reject", "v=DMARC10; p=reject", None):
            with self.subTest(record=record):
                self.assertIsNone(policy(record))

    def test_public_dns_eligibility_rules(self):
        name = m365_final_config_agents.public_domain_name
        for value in ("contoso.com", "Contoso.COM", "tenant.onmicrosoft.com", "xn--bcher-kva.example.de", "a.b.co.uk"):
            self.assertEqual(name(value), value.lower())
        for value in ("localhost", "contoso", "contoso.local", "host.internal", "printer.lan", "dc.corp", "nas.home.arpa",
                      "box.home", "web.localhost", "site.test", "contoso.example", "x.invalid", "1.1.1.10",
                      "10.0.0.1", "-bad.com", "bad-.com", "a..com", "contoso.com.", "under_score.com", "a" * 64 + ".com",
                      ".com", "", None, 7):
            with self.subTest(value=value):
                self.assertIsNone(name(value))
        exclusion = m365_final_config_agents.dns_lookup_exclusion
        self.assertIsNone(exclusion({"id": "contoso.com", "isVerified": True}))
        self.assertIsNone(exclusion({"id": "tenant.onmicrosoft.com", "isVerified": True}))
        self.assertEqual(exclusion({"id": "contoso.com", "isVerified": False}), "Domain not verified")
        self.assertEqual(exclusion({"id": "contoso.com", "isVerified": "true"}), "Domain not verified")
        self.assertEqual(exclusion({"id": "dc.corp", "isVerified": True}), "Not a public domain name")

    def test_public_dns_observations_are_limited_to_eligible_snapshot_domains(self):
        reads = self.dns_reads()
        result = entra_api.add_public_dns(self.dns_render_args(), json.dumps({**reads, "domains": []}))[4][-1][2]
        self.assertEqual(result["status"], "captured")
        self.assertIn("through the public DNS resolvers 1.1.1.1, 8.8.8.8", result["message"])
        entry = reads["domains"][0]
        bad = [
            {**reads, "domains": [{**entry, "domain": "unverified.com"}]},
            {**reads, "domains": [{**entry, "domain": "intranet.corp"}]},
            {**reads, "domains": [{**entry, "domain": "unknown.com"}]},
            {**reads, "domains": [{**entry, "domain": "Contoso.com"}]},
            {**reads, "domains": [entry, entry]},
            {**reads, "domains": [{**entry, "mx": {"status": "ok", "records": []}}]},
            {**reads, "domains": [{**entry, "dmarc": {"status": "found", "records": ["v=DMARC1"] * 21}}]},
            {**reads, "domains": [{**entry, "mx": {"status": "found", "records": [{"priority": 0, "exchange": "bad host!"}]}}]},
            {**reads, "domains": [{**entry, "mx": {"status": "found", "records": [{"priority": True, "exchange": ""}]}}]},
            # Records cannot accompany a missing or failed lookup, and counts must fit the status.
            {**reads, "domains": [{**entry, "mx": {"status": "missing", "records": [{"priority": 0, "exchange": "a.com"}]}}]},
            {**reads, "domains": [{**entry, "mx": {"status": "found", "records": []}}]},
            {**reads, "domains": [{**entry, "mx": {"status": "null_mx", "records": [{"priority": 0, "exchange": "a.com"}]}}]},
            {**reads, "domains": [{**entry, "dmarc": {"status": "timeout", "records": ["v=DMARC1; p=none"]}}]},
            {**reads, "domains": [{**entry, "dmarc": {"status": "found", "records": ["v=DMARC1; p=none"] * 2}}]},
            {**reads, "domains": [{**entry, "dmarc": {"status": "multiple", "records": ["v=DMARC1; p=none"]}}]},
            {**reads, "domains": [{**entry, "dmarc": {"status": "invalid", "records": []}}]},
            {**reads, "domains": [{**entry, "token": "x"}]},
            {**reads, "capturedAt": "2026-12-09T01:02:03"},
            {**reads, "extra": 1},
            # Only public resolver addresses are accepted.
            {key: value for key, value in reads.items() if key != "resolvers"},
            {**reads, "resolvers": []},
            {**reads, "resolvers": ["10.0.0.53"]},
            {**reads, "resolvers": ["127.0.0.1"]},
            {**reads, "resolvers": ["192.168.1.1"]},
            {**reads, "resolvers": ["fe80::1"]},
            {**reads, "resolvers": ["dns.example.com"]},
            {**reads, "resolvers": ["1.1.1.1", "1.1.1.1"]},
            {**reads, "resolvers": ["1.1.1.1", "8.8.8.8", "9.9.9.9"]},
        ]
        for payload in [*map(json.dumps, bad), "not json", None]:
            with self.subTest(payload=payload), self.assertRaises(entra_api.HTTPException) as caught:
                entra_api.add_public_dns(self.dns_render_args(), payload)
            self.assertEqual(caught.exception.status_code, 400)
        args = self.dns_render_args()
        with self.assertRaises(entra_api.HTTPException):
            entra_api.add_public_dns((*args[:4], [("Security Defaults", "", {"status": "empty"})], None), json.dumps(reads))

    def test_public_dns_field_requires_the_proxy_header(self):
        rows = [{"category": "domains", "id": name, "result": {"status": "captured", "data": {"id": name, "isVerified": True}}}
                for name in ("contoso.com", "fabrikam.net", "lookup.org")]
        form = {"projectTitle": "Configuration baseline", "clientName": "Client", "selected": json.dumps(["domains"]),
                "snapshot": json.dumps({"tenant": TENANT, "captured": "2026-11-19T08:00:00Z", "rows": rows}),
                "dnsReads": json.dumps({**self.dns_reads(), "domains": self.dns_reads()["domains"][:3]})}
        status, _, _ = asyncio.run(request(self.app, "POST", "generate", authorization="Bearer " + SECRET,
                                           owner="operator", form=form))
        self.assertEqual(status, 400)
        status, body, _ = asyncio.run(request(self.app, "POST", "generate", authorization="Bearer " + SECRET,
                                              owner="operator", form=form, public_dns=True))
        self.assertEqual(status, 202)
        doc = Document(BytesIO(self.read(json.loads(body)["task_id"], query=b"document=true")[1]))
        # No expected records were collected, so the public observations are the first numbered subsections.
        self.assertEqual(self.outline(doc), ["3.1 Domain", "3.1.1 MX Record Status", "3.1.2 DMARC Status"])

    def test_tenant_overview_retains_configuration_heading_and_client_intro(self):
        description = "Tenant properties provide a context for identity administration."
        doc = Document(BytesIO(entra_api.build_report(
            "Example Project", "Example Client", TENANT, datetime(2026, 11, 19, tzinfo=timezone.utc),
            [("Tenant Overview and Properties", "", {
                "status": "captured", "message": None, "data": [{"displayName": "Illustrative organization"}],
            })],
            overviews={"Tenant Overview and Properties": description},
        )))
        headings = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading")]
        self.assertIn("3.1 Overview", headings)
        self.assertNotIn("Overview", headings)
        paragraphs = [p.text for p in doc.paragraphs]
        # The AI category overview is body text, not a new heading, and replaces the fixed introduction.
        self.assertNotIn("Below is the tenant overview for Example Client.", paragraphs)
        self.assertEqual(next(p for p in doc.paragraphs if p.text == description).style.name, "Body Text")
        self.assertTrue(any(c.text == "Illustrative organization" for t in doc.tables for row in t.rows for c in row.cells))

    def test_service_introductions_use_client_or_trusted_name_with_neutral_fallback(self):
        category = m365_final_config_agents.ReportCategory("future:policy", "Policies", (("", {"status": "captured", "data": {"enabled": True}}),))
        service = m365_final_config_agents.ServiceSection("future", "Example Service", (category,),
                                             m365_final_config_agents.CollectionSource("Fixture", "Synthetic configuration."))
        self.assertEqual(m365_final_config_agents.report_client_name(" Client ", "Other"), "Client")
        doc = Document(BytesIO(m365_final_config_docx.build_m365_report("Fixture Project", " ", TENANT, [service],
                                                              verified_tenant_display_name="Verified Tenant")))
        self.assertIn("Below are the Example Service configurations for Verified Tenant.",
                      [p.text for p in doc.paragraphs])
        blocks = m365_final_config_agents.report_blocks("Fixture Project", None, TENANT, [service])
        self.assertIn("Below are the Example Service configurations for the connected tenant.",
                      [block.value for block in blocks if isinstance(block, m365_final_config_agents.ReportParagraph)])

    def test_ai_failure_preserves_report_and_does_not_finish_ai_stage(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"isEnabled": False}}}
        with patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-provider-key"), \
                patch("m365_final_config_agents.requests.post", side_effect=m365_final_config_agents.requests.Timeout) as request_ai:
            status, payload = self.export(["defaults"], [row])
        request_ai.assert_called_once()
        self.assertEqual(status, 202)
        task_id = json.loads(payload)["task_id"]
        task = json.loads(self.read(task_id)[1])
        self.assertEqual((task["status"], task["progress"], task["ai_status"]), ("completed", 100, "unavailable"))
        self.assertIsNone(task["cost_summary"])
        doc = Document(BytesIO(self.read(task_id, query=b"document=true")[1]))
        self.assertNotIn("Overview", [p.text for p in doc.paragraphs])
        self.assertEqual(doc.tables[2].rows[1].cells[1].text, "No")

    def test_storage_preflight_prevents_paid_generation(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        with patch("entra_api.generate_entra_overviews") as ai:
            self.storage.side_effect = entra_api.HTTPException(503)
            self.assertEqual(self.export(["defaults"], [row])[0], 503)
            ai.assert_not_called()
        self.assertFalse(entra_api._tasks)

    def test_unsaved_document_expires_and_cannot_regenerate_on_retry(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        self.blobs.fail_upload = True
        with patch("entra_api.generate_entra_overviews", return_value=({}, None, False)) as ai:
            status, body = self.export(["defaults"], [row])
            self.assertEqual(status, 202)
            task_id = json.loads(body)["task_id"]
            self.assertEqual(self.read(task_id, query=b"document=true")[0], 200)
            entra_api._tasks[task_id].expires_at = 0
            self.assertEqual(self.read(task_id, query=b"document=true")[0], 409)
            self.assertEqual(self.read(task_id, method="POST")[0], 409)
            ai.assert_called_once()

    def test_retry_save_reuses_rendered_bytes_and_original_cost_after_restart(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        metrics = {"llm_tokens_prompt": 110, "llm_tokens_completion": 30}
        summary = {"total_usd": .002, "total_myr": .01, "exchange_rate": 4.25}
        self.blobs.fail_upload = True
        with patch("entra_api.generate_entra_overviews", return_value=({}, metrics, True)) as ai, \
             patch("entra_api.lock_entra_cost", return_value=summary) as pricing:
            status, body = self.export(["defaults"], [row])
            self.assertEqual(status, 202)
            task_id = json.loads(body)["task_id"]
            self.assertEqual(json.loads(self.read(task_id)[1])["persistence"], "temporary")
            temporary_bytes = self.read(task_id, query=b"document=true")[1]
            self.assertEqual(self.read(task_id, method="POST")[0], 503)
            self.blobs.fail_upload = False
            self.assertEqual(self.read(task_id, method="POST")[0], 200)
            record = self.metadata.items[task_id, task_id]
            self.assertEqual(record["documentType"], ENTRA_DOCUMENT_TYPE)
            self.assertTrue(record["blobPath"].startswith(f"{ENTRA_BLOB_PREFIX}{task_id}/"))
            self.assertEqual(self.blobs.files[record["blobPath"]], temporary_bytes)
            entra_api._tasks.clear()
            with patch("entra_api.build_report") as render:
                reopened = json.loads(self.read(task_id)[1])
                self.assertEqual(reopened["persistence"], "saved")
                self.assertEqual(reopened["cost_metrics"], metrics)
                self.assertEqual(reopened["cost_summary"], summary)
                self.assertEqual(self.read(task_id, query=b"document=true")[1], temporary_bytes)
                self.assertEqual(json.loads(self.read("")[1])["data"][0]["taskId"], task_id)
                render.assert_not_called()
            ai.assert_called_once()
            pricing.assert_called_once()

    def test_blob_uploaded_metadata_write_failed_can_recover_after_restart(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        original = self.metadata.replace_item

        def reject_commit(item, body, **kwargs):
            if body["state"] == "saved":
                raise OSError("Fixture metadata write failed")
            return original(item, body, **kwargs)

        with patch.object(self.metadata, "replace_item", side_effect=reject_commit):
            status, body = self.export(["defaults"], [row])
        self.assertEqual(status, 202)
        task_id = json.loads(body)["task_id"]
        entra_api._tasks.clear()
        self.assertEqual(json.loads(self.read(task_id)[1])["persistence"], "saving")
        self.assertEqual(self.read(task_id, query=b"document=true")[0], 409)
        with patch("entra_api.generate_entra_overviews") as ai:
            self.assertEqual(self.read(task_id, method="POST")[0], 200)
            self.assertEqual(self.read(task_id, query=b"document=true")[0], 200)
            ai.assert_not_called()

    def test_failed_deletion_blocks_reads_and_can_be_retried(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        status, body = self.export(["defaults"], [row])
        self.assertEqual(status, 202)
        task_id = json.loads(body)["task_id"]
        self.blobs.fail_delete = True
        self.assertEqual(self.read(task_id, method="DELETE")[0], 503)
        self.assertEqual(self.read(task_id, query=b"document=true")[0], 404)
        self.assertEqual(json.loads(self.read("")[1])["data"][0]["status"], "deleting")
        self.blobs.fail_delete = False
        self.assertEqual(self.read(task_id, method="DELETE")[0], 200)
        self.assertEqual(json.loads(self.read("")[1]), {"data": []})
        self.assertFalse(self.blobs.files)

    def test_unexpected_ai_and_pricing_failures_do_not_block_docx(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        with patch("entra_api.generate_entra_overviews", side_effect=RuntimeError):
            status, body = self.export(["defaults"], [row])
        self.assertEqual(status, 202)
        self.assertEqual(json.loads(self.read(json.loads(body)["task_id"])[1])["ai_status"], "unavailable")
        metrics = {"llm_tokens_prompt": 42, "llm_tokens_completion": 11}
        with patch("entra_api.generate_entra_overviews", return_value=({}, metrics, True)), \
             patch("entra_api.lock_entra_cost", side_effect=RuntimeError):
            status, body = self.export(["defaults"], [row])
        self.assertEqual(status, 202)
        task = json.loads(self.read(json.loads(body)["task_id"])[1])
        self.assertEqual((task["status"], task["cost_metrics"], task["cost_summary"]), ("completed", metrics, None))

    def test_usage_survives_unexpected_prose_processing_error(self):
        response = Mock(status_code=200)
        response.json.return_value = {"usage": {"prompt_tokens": 42, "completion_tokens": 11}}
        with patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-provider-key"), \
             patch("m365_final_config_agents.requests.post", return_value=response), \
             patch("m365_final_config_agents.parse_m365_overviews", side_effect=RuntimeError):
            overviews, usage, _ = entra_api.generate_entra_overviews(("Security Defaults",))
        self.assertEqual(overviews, {})
        self.assertEqual(usage, {"llm_tokens_prompt": 42, "llm_tokens_completion": 11})

    def test_processing_stages_and_render_failure(self):
        row = {"category": "defaults", "result": {"status": "captured", "data": {"enabled": True}}}
        def fail(*_args, **_kwargs):
            task = next(iter(entra_api._tasks.values()))
            self.assertEqual(task.status, "processing")
            raise RuntimeError("Private contents must not reach the caller")
        with patch("entra_api.build_report", side_effect=fail) as render:
            first = entra_api.build_task_document
            def queued(task_id, args, labels, storage, **kwargs):
                self.assertEqual(entra_api._tasks[task_id].status, "queued")
                first(task_id, args, labels, storage, **kwargs)
            with patch("entra_api.build_task_document", side_effect=queued):
                status, result = self.export(["defaults"], [row])
            render.assert_called_once()
        self.assertEqual(status, 202)
        task_id = json.loads(result)["task_id"]
        task = json.loads(self.read(task_id)[1])
        self.assertEqual(task["status"], "failed")
        self.assertNotIn("Private contents", task["error"])
        self.assertEqual(self.read(task_id, query=b"document=true")[0], 409)
        entra_api._tasks.clear()
        self.assertEqual(self.read(task_id)[0], 404)


if __name__ == "__main__":
    unittest.main()
