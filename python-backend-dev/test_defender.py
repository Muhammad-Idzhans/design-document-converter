"""Offline, synthetic Phase 3A contract tests. No tenant or PowerShell access."""

import test_offline  # noqa: F401  (first: keeps tests offline)
import json
import base64
import shutil
import subprocess
import unittest
from copy import deepcopy
from datetime import datetime
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import UUID

from docx import Document

from unittest.mock import patch as _offline_patch

# Load shared configuration with cloud storage and the AI provider disabled, even when .env is present.
with _offline_patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                                         "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import config  # noqa: F401

from fastapi import HTTPException

from defender_config import (
    AVAILABLE_CATEGORIES, CATEGORIES, INITIAL_COMMANDS, MAX_PAYLOAD_BYTES, MAX_RECORDS, RULE_POLICY_FIELDS, DefenderValidationError,
    build_defender_section, validate_defender_fixture, validate_initial_defender_collection,
)


STAMP = "2026-11-27T00:00:00Z"


def fixture(*selected):
    return {"serviceId": "defender", "results": [
        {"categoryId": category, "command": command, "capturedAt": STAMP,
         "status": "empty", "records": []}
        for category in selected for command in AVAILABLE_CATEGORIES[category][1]
    ]}


def source(body, command, category=None):
    return next(row for row in body["results"] if row["command"] == command and
                (category is None or row["categoryId"] == category))


def captured(row, *records, status="captured"):
    row.update(status=status, records=list(records))


def validate(selected, body, **kwargs):
    return validate_defender_fixture(selected, json.dumps(body, ensure_ascii=False).encode(), **kwargs)


class DefenderContractTests(unittest.TestCase):
    def test_phase3h_contract_status_display_and_document(self):
        from m365_final_config_docx import build_m365_report

        selected = ("defender:safe-attachments", "defender:safe-links", "defender:tenant-allow-block-list")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP,
             "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]
        ]}
        captured(source(body, "Get-SafeAttachmentPolicy"), {
            "id": "attachment-default", "Name": "Fixture Attachment", "IsDefault": True,
            "Enable": True, "Action": "DynamicDelivery", "Redirect": False,
            "RedirectAddress": None, "QuarantineTag": "Fixture Quarantine",
        })
        captured(source(body, "Get-SafeLinksPolicy"), {
            "id": "links-default", "Name": "Fixture Links", "IsDefault": True,
            "EnableSafeLinksForEmail": True, "EnableForInternalSenders": False,
            "DoNotRewriteUrls": ["https://example.test"], "QuarantineTag": None,
        })
        captured(source(body, "Get-TenantAllowBlockListItems:Sender"), {
            "id": "entry-1", "ListType": "Sender", "Value": "example.test",
            "Action": "Block", "ExpirationDate": None,
        })
        source(body, "Get-TenantAllowBlockListItems:Url").update(
            status="permission_denied", records=[])
        snapshot = validate_initial_defender_collection(
            selected, json.dumps(body).encode(),
            verified_tenant_id=UUID("00000000-0000-0000-0000-000000000001"),
            verified_operator_id=UUID("00000000-0000-0000-0000-000000000002"))
        self.assertEqual(snapshot.results[-3].status, "permission_denied")
        self.assertEqual(snapshot.results[-4].records[0]["ExpirationDate"], None)
        self.assertEqual([r.issue for r in snapshot.relationships], [None, None])
        doc = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client",
                           str(snapshot.verified_tenant_id), [build_defender_section(snapshot)])))
        headings = [p.text for p in doc.paragraphs if p.style.name.startswith("Heading")]
        self.assertLess(next(i for i, h in enumerate(headings) if h.endswith("Safe Attachments")),
                        next(i for i, h in enumerate(headings) if h.endswith("Safe Links")))
        self.assertLess(next(i for i, h in enumerate(headings) if h.endswith("Tenant Allow/Block List")),
                        next(i for i, h in enumerate(headings) if h.endswith("Email Authentication Setting (DKIM)"))
                        if any(h.endswith("Email Authentication Setting (DKIM)") for h in headings) else len(headings))
        summaries = [table for table in doc.tables if
                     [cell.text for cell in table.rows[0].cells] == ["No", "Description", "Configuration Status"]]
        rows = [[cell.text for cell in row.cells] for table in summaries for row in table.rows[1:]]
        self.assertIn(["1", "Safe Attachments protection", "On"], rows)
        self.assertIn(["3", "Redirect detected attachments", "Off"], rows)
        self.assertIn(["4", "Redirect recipient", "Not set"], rows)
        self.assertIn(["6", "Protection for internal messages", "Off"], rows)
        cells = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
        self.assertIn("example.test", cells)
        # Appendix A was removed on 2026-12-16 (owner decision): the denied source is described as not available in
        # the body, and its internal status is not printed.
        paragraphs = "\n".join(p.text for p in doc.paragraphs)
        self.assertNotIn("permission_denied", paragraphs + cells)
        self.assertNotIn("Appendix", paragraphs)
        self.assertIn("Some configuration information is not available.", paragraphs)

    def test_phase3h_live_missing_fields_do_not_infer_policy_type_or_switches(self):
        from m365_final_config_docx import build_m365_report

        selected = ("defender:safe-attachments", "defender:safe-links")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP,
             "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]
        ]}
        captured(source(body, "Get-SafeAttachmentPolicy"),
                 {"id": "attachment", "Name": "Fixture attachment", "IsDefault": False, "Enable": True})
        captured(source(body, "Get-SafeLinksPolicy"),
                 {"id": "links", "Name": "Fixture links", "TrackClicks": True})
        snapshot = validate_initial_defender_collection(
            selected, json.dumps(body).encode(),
            verified_tenant_id=UUID("00000000-0000-0000-0000-000000000001"),
            verified_operator_id=UUID("00000000-0000-0000-0000-000000000002"))
        self.assertNotIn("Enabled", snapshot.results[0].records[0])
        self.assertNotIn("IsDefault", snapshot.results[2].records[0])
        self.assertNotIn("TrackUserClicks", snapshot.results[2].records[0])
        doc = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client",
            str(snapshot.verified_tenant_id), [build_defender_section(snapshot)])))
        rows = [[cell.text for cell in row.cells] for table in doc.tables
                for row in table.rows[1:]]
        self.assertIn(["Fixture attachment", "Non-default"], rows)
        paragraphs = "\n".join(p.text for p in doc.paragraphs)
        # The table shows Non-default. Appendix A was removed on 2026-12-16 (owner decision): the classification
        # note is internal and not printed; the table never claims custom or preset.
        self.assertNotIn("This source does not establish whether such a policy is custom or preset.", paragraphs)
        self.assertNotIn("Appendix", paragraphs)
        self.assertNotIn("type unverified", paragraphs + "\n".join(
            cell.text for table in doc.tables for row in table.rows for cell in row.cells))
        self.assertIn(["Fixture links", "Not available"], rows)
        self.assertIn(["1", "Safe Attachments protection", "On"], rows)
        self.assertIn(["7", "Track user clicks", "On"], rows)
        self.assertNotIn("unmatched policy", "\n".join(cell.text for table in doc.tables
                                                    for row in table.rows for cell in row.cells))
        self.assertIn("No custom rule", "\n".join(
            cell.text for table in doc.tables for row in table.rows for cell in row.cells))
        change, distribution = doc.tables[:2]
        self.assertEqual([cell.text for cell in change.rows[1].cells][1:3],
                         ["Not recorded", "1.0"])
        self.assertEqual([[cell.text for cell in row.cells] for row in distribution.rows], [
            ["Name", "Position / Team"], ["Fixture Client", "IT Team"], ["Enfrasys Solutions Sdn Bhd", "IT Team"],
        ])
        self.assertNotIn("[Client/Entity/Company", "\n".join(
            cell.text for table in doc.tables for row in table.rows for cell in row.cells))
        links_table = next(table for table in doc.tables if any(
            "Track user clicks" in cell.text for row in table.rows for cell in row.cells))
        self.assertTrue(all(row.cells[0].paragraphs[0].paragraph_format.keep_with_next
                            for row in links_table.rows[-3:]))
        self.assertFalse(links_table.rows[-4].cells[0].paragraphs[0].paragraph_format.keep_with_next)

    def test_compact_malware_extensions_and_source_value_wording(self):
        from m365_final_config_docx import build_m365_report

        selected = ("defender:anti-malware", "defender:outbound-anti-spam")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP,
             "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]
        ]}
        extensions = [f"type{index}" for index in range(53)]
        captured(source(body, "Get-MalwareFilterPolicy"), {
            "id": "malware", "Name": "Fixture Malware", "IsDefault": True,
            "FileTypes": extensions, "FileTypeAction": "NoAction",
        })
        captured(source(body, "Get-HostedOutboundSpamFilterPolicy"), {
            "id": "outbound", "Name": "Fixture Outbound", "IsDefault": True,
            "Enabled": False, "ActionWhenThresholdReached": "BlockUserForToday",
            "NotifyOutboundSpamRecipients": [], "AutoForwardingMode": "Off",
        })
        snapshot = validate_initial_defender_collection(
            selected, json.dumps(body).encode(),
            verified_tenant_id=UUID("00000000-0000-0000-0000-000000000001"),
            verified_operator_id=UUID("00000000-0000-0000-0000-000000000002"))
        doc = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client",
            str(snapshot.verified_tenant_id), [build_defender_section(snapshot)])))
        cells = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
        self.assertIn("type0", cells)
        self.assertIn("type52", cells)
        self.assertEqual(cells.count("File extensions (53)"), 1)
        self.assertIn("No additional action", cells)
        self.assertIn("Block sender from sending until the following day", cells)
        self.assertIn("None", cells)
        prose = "\n".join(p.text for p in doc.paragraphs)
        self.assertIn("The default outbound spam policy is always enabled.", prose)
        self.assertNotIn("returned as", prose)

    def test_policy_type_and_enabled_come_from_returned_properties_only(self):
        """Preset and built-in policies are named, an anti-spam policy's status comes from its rule, and a rule source
        that was not read never reads as "No custom rule"."""
        from m365_final_config_docx import build_m365_report

        selected = ("defender:anti-spam", "defender:safe-links")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP, "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]]}
        captured(source(body, "Get-HostedContentFilterPolicy"),
                 {"id": "a", "Name": "Default", "IsDefault": True, "Enabled": False},
                 {"id": "b", "Name": "Fixture custom", "IsDefault": False},
                 {"id": "c", "Name": "Fixture orphan", "IsDefault": False},
                 {"id": "d", "Name": "Fixture strict", "IsDefault": False, "Kind": "preset", "RecommendedPolicyType": "Strict"})
        captured(source(body, "Get-HostedContentFilterRule"),
                 {"id": "r", "Name": "Fixture rule", "HostedContentFilterPolicy": "Fixture custom", "State": "Disabled"})
        captured(source(body, "Get-SafeLinksPolicy"),
                 {"id": "l", "Name": "Fixture built-in", "Kind": "built_in"}, {"id": "m", "Name": "Fixture links"})
        source(body, "Get-SafeLinksRule").update(status="permission_denied", records=[])

        def tables():
            snapshot = validate_initial_defender_collection(
                selected, json.dumps(body).encode(),
                verified_tenant_id=UUID("00000000-0000-0000-0000-000000000001"),
                verified_operator_id=UUID("00000000-0000-0000-0000-000000000002"))
            document = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client",
                str(snapshot.verified_tenant_id), [build_defender_section(snapshot)])))
            return [[cell.text for cell in row.cells] for table in document.tables for row in table.rows]

        rows = tables()
        for row in (["Default", "Default", "True"], ["Fixture custom", "Non-default", "False"],
                    ["Fixture orphan", "Non-default", "Not available"], ["Fixture strict", "Strict preset", "Not available"],
                    ["Fixture built-in", "Built-in protection"], ["Fixture links", "Not available"],
                    ["Fixture custom", "Fixture rule", "Applied by custom rule"],
                    ["Fixture strict", "No custom rule", "Applied by preset security policy"],
                    ["Fixture links", "Not available", "Rule information is not available"]):
            self.assertIn(row, rows)
        self.assertNotIn(["Fixture links", "No custom rule", "No custom rule"], rows)
        self.assertFalse([row for row in rows if "Quarantine policy" in row])  # Safe Links has no such setting
        source(body, "Get-SafeLinksRule").update(status="empty")
        self.assertIn(["Fixture built-in", "No custom rule", "Built-in protection"], tables())

    def test_phase3h_rejects_invalid_fields_and_limits(self):
        selected = ("defender:safe-attachments", "defender:safe-links", "defender:tenant-allow-block-list")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP,
             "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]
        ]}
        captured(source(body, "Get-SafeAttachmentPolicy"),
                 {"id": "one", "Name": "Policy", "Enable": False})
        captured(source(body, "Get-SafeLinksPolicy"),
                 {"id": "two", "Name": "Links", "DoNotRewriteUrls": []})
        captured(source(body, "Get-TenantAllowBlockListItems:Sender"),
                 {"id": "three", "ListType": "Sender", "Value": "example.test", "Action": "Allow"})
        for command, field, invalid in (
            ("Get-SafeAttachmentPolicy", "Enable", "False"),
            ("Get-SafeLinksPolicy", "DoNotRewriteUrls", "example.test"),
            ("Get-TenantAllowBlockListItems:Sender", "Action", "Unknown"),
            ("Get-TenantAllowBlockListItems:Sender", "ListType", "Url"),
        ):
            with self.subTest(command=command, field=field):
                altered = deepcopy(body)
                source(altered, command)["records"][0][field] = invalid
                with self.assertRaises(DefenderValidationError):
                    validate_initial_defender_collection(selected, json.dumps(altered).encode(),
                        verified_tenant_id=UUID("00000000-0000-0000-0000-000000000001"),
                        verified_operator_id=UUID("00000000-0000-0000-0000-000000000002"))
        with self.assertRaisesRegex(DefenderValidationError, "7 MiB"):
            validate_defender_fixture(selected, b"x" * (MAX_PAYLOAD_BYTES + 1))

    def test_phase3h_custom_rule_relationship_and_partial_source(self):
        selected = ("defender:safe-attachments", "defender:safe-links")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP,
             "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]
        ]}
        captured(source(body, "Get-SafeAttachmentPolicy"),
                 {"id": "policy", "Name": "Custom", "IsDefault": False, "Enable": True})
        captured(source(body, "Get-SafeAttachmentRule"),
                 {"id": "rule", "Name": "Custom Rule", "SafeAttachmentPolicy": "Custom",
                  "Priority": 0, "SentTo": ["user@example.test"]}, status="partial")
        captured(source(body, "Get-SafeLinksPolicy"),
                 {"id": "links", "Name": "Links", "IsDefault": False,
                  "EnableSafeLinksForEmail": False})
        source(body, "Get-SafeLinksRule").update(status="permission_denied", records=[])
        snapshot = validate_initial_defender_collection(
            selected, json.dumps(body).encode(),
            verified_tenant_id=UUID("00000000-0000-0000-0000-000000000001"),
            verified_operator_id=UUID("00000000-0000-0000-0000-000000000002"))
        self.assertEqual(snapshot.results[1].status, "partial")
        self.assertEqual(snapshot.results[3].status, "permission_denied")
        self.assertEqual(snapshot.relationships[0].rules[0]["SafeAttachmentPolicy"], "Custom")
        self.assertEqual(snapshot.relationships[1].issue, "rule_source_incomplete")
        self.assertIs(snapshot.results[2].records[0]["EnableSafeLinksForEmail"], False)

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is unavailable")
    def test_phase3h_fixed_worker_projection_and_list_type(self):
        path = Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts"
        worker = path.read_text(encoding="utf-8").split("const defenderPilotScript = String.raw`", 1)[1].split("`;", 1)[0]
        fixture_script = r"""
$global:connected = $false
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline { param($AccessToken,$UserPrincipalName,$CommandName,[switch]$ShowBanner,[switch]$EnableErrorReporting); $global:connected = $true }
function Get-ConnectionInformation { if ($global:connected) { [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$false; CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' } } }
function Disconnect-ExchangeOnline { param([switch]$Confirm); $global:connected = $false }
function Get-Command { param($Name,[switch]$ListImported); $true }
function Get-SafeAttachmentPolicy { [CmdletBinding()] param(); [pscustomobject]@{ Name='Attachment Fixture'; IsDefault=$true; Enable=$true; Action='DynamicDelivery' } }
function Get-SafeLinksPolicy { [CmdletBinding()] param(); [pscustomobject]@{ Name='Links Fixture'; IsDefault=$true; EnableSafeLinksForEmail=$false; DoNotRewriteUrls=@('https://example.test') } }
function Get-TenantAllowBlockListItems { [CmdletBinding()] param([string]$ListType); if ($ListType -ne 'Sender') { throw 'Unexpected list type' }; [pscustomobject]@{ Id='Fixture Entry'; Value='example.test'; Action='Block'; ExpirationDate=$null } }
"""
        with TemporaryDirectory() as folder:
            script = Path(folder) / "phase3h-fixture.ps1"
            script.write_text(fixture_script + worker, encoding="utf-8")
            quoted = str(script).replace("'", "''")
            launch = base64.b64encode(f"& ([ScriptBlock]::Create([IO.File]::ReadAllText('{quoted}')))".encode("utf-16le")).decode()
            for command in ("Get-SafeAttachmentPolicy", "Get-SafeLinksPolicy", "Get-TenantAllowBlockListItems:Sender"):
                with self.subTest(command=command):
                    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand", launch],
                        input=json.dumps({"token": "fixture-only", "tenant": "00000000-0000-0000-0000-000000000001",
                            "operator": "operator@example.test", "command": command, "digestKey": base64.b64encode(bytes(range(32))).decode(),
                            "collect": True, "readOnly": True}).encode(), capture_output=True, check=True, timeout=20)
                    result = json.loads(proc.stdout.decode("utf-8-sig"))
                    self.assertEqual(result["sessionIdentity"], "verified")
                    self.assertEqual(result["execution"], "succeeded")
                    self.assertEqual(result["count"], 1)
                    self.assertEqual(result["cleanup"], "confirmed")
                    if command.endswith(":Sender"):
                        self.assertEqual(result["records"][0]["ListType"], "Sender")
                        self.assertEqual(result["records"][0]["Action"], "Block")
                        self.assertIsNone(result["records"][0]["ExpirationDate"])
                    else:
                        self.assertEqual(result["defaultCount"], 1)

    def test_phase3g_live_contract_report_and_independent_failures(self):
        from m365_final_config_docx import build_m365_report

        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        selected = ("defender:anti-phishing", "defender:anti-malware")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP,
             "status": "empty", "records": []}
            for category in selected for command in (AVAILABLE_CATEGORIES[category][1][:2])
        ]}
        captured(source(body, "Get-AntiPhishPolicy"), {
            "id": "phish-default", "Name": "Fixture Phish", "IsDefault": True,
            "PhishThresholdLevel": 2, "EnableSpoofIntelligence": False,
            "HonorDmarcPolicy": None, "EnableFirstContactSafetyTips": True,
            "TargetedUsersToProtect": ["first@example.test", "second@example.test"],
        })
        captured(source(body, "Get-MalwareFilterPolicy"), {
            "id": "malware-custom", "Name": "Fixture Malware", "IsDefault": False,
            "EnableFileFilter": True, "FileTypes": ["exe", "js"],
            "FileTypeAction": "Reject", "ZapEnabled": False,
            "EnableInternalSenderAdminNotifications": None,
            "ExternalSenderAdminAddress": "alerts@example.test",
        })
        captured(source(body, "Get-MalwareFilterRule"), {
            "id": "malware-rule", "Name": "Fixture Rule", "MalwareFilterPolicy": "Fixture Malware",
            "State": "Enabled", "Priority": 0,
            "RecipientDomainIs": ["example.test"],
        })
        snapshot = validate_initial_defender_collection(selected, json.dumps(body).encode(),
                                                       verified_tenant_id=tenant, verified_operator_id=operator)
        self.assertEqual([item.issue for item in snapshot.relationships], [None, None])
        service = build_defender_section(snapshot)
        document = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client", str(tenant), [service])))
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertLess(next(i for i, heading in enumerate(headings) if heading.endswith("Anti-Phishing")),
                        next(i for i, heading in enumerate(headings) if heading.endswith("Anti-Malware")))
        summaries = [table for table in document.tables if
                     [cell.text for cell in table.rows[0].cells] == ["No", "Description", "Configuration Status"]]
        self.assertEqual(len(summaries), 2)
        cells = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        for value in ("Phishing threshold", "Off", "Not set", "First contact safety tip",
                      "Enable the common attachments filter", "Reject", "alerts@example.test",
                      "Fixture Rule", "No custom rule"):
            self.assertIn(value, cells)
        source(body, "Get-MalwareFilterRule").update(status="permission_denied", records=[])
        denied = validate_initial_defender_collection(selected, json.dumps(body).encode(),
                                                      verified_tenant_id=tenant, verified_operator_id=operator)
        self.assertEqual(denied.results[-1].status, "permission_denied")
        self.assertEqual(denied.relationships[-1].issue, "rule_source_incomplete")
        self.assertEqual(denied.results[-2].records[0]["FileTypeAction"], "Reject")

    def test_phase3g_invalid_types_and_limits(self):
        selected = ("defender:anti-phishing", "defender:anti-malware")
        body = fixture(*selected)
        # The fixture contract has a separate preset source, but the live four-command
        # collection must not silently claim it was read.
        self.assertEqual(len(body["results"]), 6)
        captured(source(body, "Get-AntiPhishPolicy"),
                 {"id": "one", "Name": "Fixture Phish", "PhishThresholdLevel": 2})
        captured(source(body, "Get-MalwareFilterPolicy"),
                 {"id": "two", "Name": "Fixture Malware", "EnableFileFilter": False})
        for command, field, bad in (("Get-AntiPhishPolicy", "PhishThresholdLevel", "2"),
                                    ("Get-AntiPhishPolicy", "EnableSpoofIntelligence", "false"),
                                    ("Get-MalwareFilterPolicy", "FileTypes", "exe"),
                                    ("Get-MalwareFilterPolicy", "ZapEnabled", 1)):
            with self.subTest(field=field):
                altered = deepcopy(body)
                source(altered, command)["records"][0][field] = bad
                with self.assertRaises(DefenderValidationError):
                    validate(selected, altered)
        with self.assertRaisesRegex(DefenderValidationError, "7 MiB"):
            validate_defender_fixture(selected, b"x" * (MAX_PAYLOAD_BYTES + 1))

    def test_phase3g_synthetic_document_selection_combinations(self):
        from m365_final_config_docx import build_m365_report
        from m365_final_config_agents import entra_service_section

        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        cases = (("defender:anti-phishing",), ("defender:anti-malware",),
                 ("defender:anti-phishing", "defender:anti-malware"), tuple(INITIAL_COMMANDS))
        for selected in cases:
            with self.subTest(selected=selected):
                body = {"serviceId": "defender", "results": [
                    {"categoryId": key, "command": command, "capturedAt": STAMP,
                     "status": "empty", "records": []}
                    for key in selected for command in INITIAL_COMMANDS[key]
                ]}
                snapshot = validate_initial_defender_collection(selected, json.dumps(body).encode(),
                                                               verified_tenant_id=tenant, verified_operator_id=operator)
                service = build_defender_section(snapshot)
                entra = entra_service_section("Fixture Client", datetime.fromisoformat(STAMP.replace("Z", "+00:00")), [
                    ("overview", "Tenant Overview and Properties", {"status": "captured", "data": {"displayName": "Fixture"}}),
                ])
                document = Document(BytesIO(build_m365_report(
                    "Fixture Project", "Fixture Client", str(tenant), [entra, service])))
                headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
                self.assertTrue(any(h.endswith("Microsoft Entra ID") for h in headings))
                for key in selected:
                    heading = {"defender:anti-phishing": "Anti-Phishing", "defender:anti-malware": "Anti-Malware"}.get(key)
                    if heading:
                        self.assertTrue(any(h.endswith(heading) for h in headings))
                # Appendix A was removed on 2026-12-16 (owner decision).
                self.assertFalse([h for h in headings if "Appendix" in h or "Collection Scope" in h])

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is unavailable")
    def test_prepared_defender_worker_projects_uint32_lists_and_empty_rules(self):
        source = Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts"
        worker = source.read_text(encoding="utf-8").split("const defenderPilotScript = String.raw`", 1)[1].split("`;", 1)[0]
        fixtures = r"""
$global:connected = $false
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline {
    param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting)
    if ($AccessToken -ne 'fixture-bearer') { throw 'Fixture token mismatch.' }
    $global:connected = $true
}
function Get-ConnectionInformation {
    if ($global:connected) {
        [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$false;
            CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' }
    }
}
function Disconnect-ExchangeOnline { param([switch]$Confirm); $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported); return $true }
function Get-HostedConnectionFilterPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='Fixture Connection'; IsDefault=$true; IPAllowList=@();
        IPBlockList=@('192.0.2.1'); EnableSafeList=$false; Unapproved='must not leave child process' }
}
function Get-HostedOutboundSpamFilterPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='Fixture Outbound'; IsDefault=$true; Enabled=$true;
        AutoForwardingMode='Automatic'; RecipientLimitPerDay=[uint32]::MaxValue;
        NotifyOutboundSpamRecipients=@('notice@example.test') }
}
function Get-HostedOutboundSpamFilterRule { [CmdletBinding()] param() }
function Get-AntiPhishPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='Fixture Phish'; IsDefault=$true; PhishThresholdLevel=2;
        EnableSpoofIntelligence=$false; HonorDmarcPolicy=$null;
        TargetedUsersToProtect=@('first@example.test'); Unapproved='do not export' }
}
function Get-AntiPhishRule { [CmdletBinding()] param() }
function Get-MalwareFilterPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='Fixture Malware'; IsDefault=$true; EnableFileFilter=$true;
        FileTypes=@('exe','js'); FileTypeAction='Reject'; ZapEnabled=$false }
}
function Get-MalwareFilterRule { [CmdletBinding()] param() }
"""
        with TemporaryDirectory() as directory:
            script = Path(directory) / "defender-prepared-fixture.ps1"
            script.write_text(fixtures + worker, encoding="utf-8")
            path = str(script).replace("'", "''")
            encoded = base64.b64encode(f"& ([ScriptBlock]::Create([IO.File]::ReadAllText('{path}')))".encode("utf-16le"))
            for command, expected_count in (("Get-HostedConnectionFilterPolicy", 1),
                                            ("Get-HostedOutboundSpamFilterPolicy", 1),
                                            ("Get-HostedOutboundSpamFilterRule", 0),
                                            ("Get-AntiPhishPolicy", 1),
                                            ("Get-AntiPhishRule", 0),
                                            ("Get-MalwareFilterPolicy", 1),
                                            ("Get-MalwareFilterRule", 0)):
                with self.subTest(command=command):
                    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                           encoded.decode("ascii")], input=json.dumps({
                        "token": "fixture-bearer", "tenant": "00000000-0000-0000-0000-000000000001",
                        "operator": "operator@example.test", "command": command,
                        "digestKey": base64.b64encode(bytes(range(32))).decode(),
                        "collect": True, "readOnly": True,
                    }).encode(), capture_output=True, check=True, timeout=20)
                    self.assertNotIn(b"must not leave child process", proc.stdout + proc.stderr)
                    result = json.loads(proc.stdout.decode("utf-8-sig"))
                    self.assertEqual(result["sessionIdentity"], "verified")
                    self.assertEqual(result["cleanup"], "confirmed")
                    self.assertEqual(result["execution"], "succeeded")
                    self.assertEqual(result["count"], expected_count)
                    if command == "Get-HostedConnectionFilterPolicy":
                        row, = result["records"]
                        self.assertEqual(row["IPAllowList"], [])
                        self.assertEqual(row["IPBlockList"], ["192.0.2.1"])
                        self.assertIs(row["EnableSafeList"], False)
                        self.assertNotIn("Unapproved", row)
                    if command == "Get-HostedOutboundSpamFilterPolicy":
                        row, = result["records"]
                        self.assertEqual(row["RecipientLimitPerDay"], 4_294_967_295)
                        self.assertEqual(row["AutoForwardingMode"], "Automatic")
                        self.assertEqual(row["NotifyOutboundSpamRecipients"], ["notice@example.test"])
                    if command == "Get-AntiPhishPolicy":
                        row, = result["records"]
                        self.assertIs(row["EnableSpoofIntelligence"], False)
                        self.assertIsNone(row["HonorDmarcPolicy"])
                        self.assertEqual(row["TargetedUsersToProtect"], ["first@example.test"])
                        self.assertNotIn("Unapproved", row)
                    if command == "Get-MalwareFilterPolicy":
                        row, = result["records"]
                        self.assertEqual(row["FileTypes"], ["exe", "js"])
                        self.assertIs(row["ZapEnabled"], False)

    def test_prepared_connection_and_outbound_contract_and_docx(self):
        from m365_final_config_docx import build_m365_report
        from m365_final_config_agents import entra_service_section

        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        selected = ("defender:connection-filter", "defender:outbound-anti-spam")
        body = {"serviceId": "defender", "results": [
            {"categoryId": selected[0], "command": "Get-HostedConnectionFilterPolicy",
             "capturedAt": STAMP, "status": "captured", "records": [{
                 "id": "connection-default", "Name": "Fixture Connection", "IsDefault": True,
                 "IPAllowList": [], "IPBlockList": ["192.0.2.1"], "EnableSafeList": False}]},
            {"categoryId": selected[1], "command": "Get-HostedOutboundSpamFilterPolicy",
             "capturedAt": STAMP, "status": "captured", "records": [{
                 "id": "outbound-default", "Name": "Fixture Outbound", "IsDefault": True,
                 "Enabled": True, "AutoForwardingMode": "Automatic",
                 "RecipientLimitExternalPerHour": 4_294_967_295,
                 "RecipientLimitInternalPerHour": 0, "RecipientLimitPerDay": None,
                 "ActionWhenThresholdReached": "BlockUser",
                 "BccSuspiciousOutboundMail": False,
                 "BccSuspiciousOutboundAdditionalRecipients": [],
                 "NotifyOutboundSpam": True,
                 "NotifyOutboundSpamRecipients": ["notice@example.test"]}]},
            {"categoryId": selected[1], "command": "Get-HostedOutboundSpamFilterRule",
             "capturedAt": STAMP, "status": "empty", "records": []},
        ]}
        snapshot = validate_initial_defender_collection(
            selected, json.dumps(body).encode(), verified_tenant_id=tenant,
            verified_operator_id=operator)
        self.assertEqual([row.status for row in snapshot.results], ["captured", "captured", "empty"])
        self.assertEqual(snapshot.results[1].records[0]["RecipientLimitExternalPerHour"], 4_294_967_295)
        self.assertEqual(snapshot.results[1].records[0]["AutoForwardingMode"], "Automatic")
        self.assertIsNone(snapshot.relationships[0].issue)
        service = build_defender_section(snapshot)
        document = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client", str(tenant), [service])))
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertTrue(any(h.endswith("Connection filter policy (Default)") for h in headings))
        self.assertTrue(any(h.endswith("Anti-Spam outbound policy (Default)") for h in headings))
        self.assertFalse(any("Outbound Anti-Spam (Default)" in h for h in headings))
        self.assertFalse(any(h.endswith("Inbound Anti-Spam") for h in headings))
        summaries = [t for t in document.tables if [c.text for c in t.rows[0].cells] ==
                     ["No", "Description", "Configuration Status"]]
        self.assertEqual(len(summaries), 2)
        cells = "\n".join(c.text for t in document.tables for row in t.rows for c in row.cells)
        for value in ("IP Allow List", "IP Block List", "192.0.2.1", "Safe list", "Automatic", "4294967295",
                      "notice@example.test", "No custom rule"):
            self.assertIn(value, cells)
        self.assertTrue(any("Connection Filtering" in p.text for p in document.paragraphs if p.style.name == "Caption"))
        self.assertTrue(any("Outbound Anti-Spam" in p.text for p in document.paragraphs if p.style.name == "Caption"))
        entra = entra_service_section("Fixture Client", datetime.fromisoformat(STAMP.replace("Z", "+00:00")), [
            ("overview", "Tenant Overview and Properties", {"status": "captured", "data": {"displayName": "Fixture"}}),
        ])
        mixed = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client", str(tenant), [entra, service])))
        mixed_headings = [p.text for p in mixed.paragraphs if p.style.name.startswith("Heading")]
        self.assertTrue(any(h.endswith("Microsoft Entra ID") for h in mixed_headings))
        self.assertTrue(any(h.endswith("Connection filter policy (Default)") for h in mixed_headings))

    def test_prepared_outbound_rules_and_independent_failures(self):
        self.assertEqual(CATEGORIES["defender:anti-spam"][0], "Anti-Spam")
        self.assertNotIn("defender:connection-filter", CATEGORIES)
        self.assertNotIn("defender:outbound-anti-spam", CATEGORIES)
        selected = ("defender:outbound-anti-spam",)
        body = fixture(*selected)
        policy = source(body, "Get-HostedOutboundSpamFilterPolicy")
        rules = source(body, "Get-HostedOutboundSpamFilterRule")
        captured(policy, {"id": "custom", "Name": "Fixture Custom", "IsDefault": False,
                          "AutoForwardingMode": "Automatic", "RecipientLimitPerDay": 100})
        captured(rules, {"id": "rule", "Name": "Fixture Rule", "Enabled": False,
                         "State": "Disabled", "Priority": 0,
                         "HostedOutboundSpamFilterPolicy": "Fixture Custom",
                         "From": ["sender@example.test"], "ExceptIfSenderDomainIs": ["except.example.test"]})
        snapshot = validate(selected, body)
        self.assertEqual(snapshot.relationships[0].issue, None)
        self.assertEqual(snapshot.relationships[0].rules[0]["Enabled"], False)
        self.assertEqual(snapshot.relationships[0].rules[0]["Priority"], 0)
        rules["records"].append({"id": "unmatched", "Name": "Unmatched Rule",
                                 "HostedOutboundSpamFilterPolicy": "Absent Policy",
                                 "ExceptIfFrom": ["except@example.test"]})
        self.assertEqual([item.issue for item in validate(selected, body).relationships],
                         ["unmatched_rule", None])
        rules["status"] = "partial"
        self.assertEqual(validate(selected, body).results[1].status, "partial")
        rules.update(status="permission_denied", records=[])
        snapshot = validate(selected, body)
        self.assertEqual(snapshot.results[0].status, "captured")
        self.assertEqual(snapshot.results[1].status, "permission_denied")
        self.assertEqual(snapshot.relationships[0].issue, "rule_source_incomplete")
        rules.update(status="empty", records=[])
        policy["records"][0]["RecipientLimitPerDay"] = 4_294_967_296
        with self.assertRaises(DefenderValidationError):
            validate(selected, body)
        policy["records"][0]["RecipientLimitPerDay"] = "100"
        with self.assertRaises(DefenderValidationError):
            validate(selected, body)
        policy["records"][0]["RecipientLimitPerDay"] = 100
        policy["records"][0]["AutoForwardingMode"] = False
        with self.assertRaises(DefenderValidationError):
            validate(selected, body)
        policy["records"][0]["AutoForwardingMode"] = "Automatic"
        policy["records"][0]["Unapproved"] = True
        with self.assertRaises(DefenderValidationError):
            validate(selected, body)

    def test_prepared_source_record_and_payload_limits(self):
        selected = ("defender:connection-filter",)
        body = fixture(*selected)
        rows = [{"id": f"policy-{index}", "Name": f"Policy {index}", "IPAllowList": []}
                for index in range(MAX_RECORDS + 1)]
        captured(source(body, "Get-HostedConnectionFilterPolicy"), *rows)
        with self.assertRaisesRegex(DefenderValidationError, "2,000-record"):
            validate(selected, body)
        with self.assertRaisesRegex(DefenderValidationError, "7 MiB"):
            validate_defender_fixture(selected, b"x" * (MAX_PAYLOAD_BYTES + 1))

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is unavailable")
    def test_structural_read_pilot_returns_only_aggregate_data(self):
        source = Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts"
        worker = source.read_text(encoding="utf-8").split("const defenderPilotScript = String.raw`", 1)[1].split("`;", 1)[0]
        fixtures = r"""
$global:connected = $false
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline {
    param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting)
    if ($AccessToken -notin @('fixture-bearer', 'fixture-denied')) { throw 'Fixture token mismatch.' }
    $global:denyRule = $AccessToken -eq 'fixture-denied'
    $global:connected = $true
}
function Get-ConnectionInformation {
    if ($global:connected) {
        [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$false;
            CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' }
    }
}
function Disconnect-ExchangeOnline { param([switch]$Confirm); $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported); return $true }
function Get-HostedConnectionFilterPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='fixture-connection'; IsDefault=$true; IPAllowList=@('192.0.2.1'); EnableSafeList=$null }
}
function Get-HostedOutboundSpamFilterPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='fixture-outbound'; IsDefault=$false; AutoForwardingMode='Off' }
}
function Get-HostedOutboundSpamFilterRule {
    [CmdletBinding()] param()
    if ($global:denyRule) { throw 'fixture-sensitive-error' }
    [pscustomobject]@{ Name='fixture-rule'; HostedOutboundSpamFilterPolicy='fixture-outbound'; Priority=1 }
}
"""
        with TemporaryDirectory() as directory:
            script = Path(directory) / "defender-structural-fixture.ps1"
            script.write_text(fixtures + worker, encoding="utf-8")
            path = str(script).replace("'", "''")
            encoded = base64.b64encode(f"& ([ScriptBlock]::Create([IO.File]::ReadAllText('{path}')))".encode("utf-16le"))
            key = base64.b64encode(bytes(range(32))).decode()
            policy_digest = None
            for command in ("Get-HostedConnectionFilterPolicy", "Get-HostedOutboundSpamFilterPolicy",
                            "Get-HostedOutboundSpamFilterRule"):
                with self.subTest(command=command):
                    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                           encoded.decode("ascii")], input=json.dumps({
                        "token": "fixture-bearer", "tenant": "00000000-0000-0000-0000-000000000001",
                        "operator": "operator@example.test", "command": command, "digestKey": key,
                        "importOnly": False, "readOnly": True, "collect": False,
                    }).encode(), capture_output=True, check=True, timeout=20)
                    output = proc.stdout.decode("utf-8-sig")
                    for forbidden in ("fixture-bearer", "fixture-outbound", "fixture-connection", "fixture-rule",
                                      "192.0.2.1", "operator@example.test"):
                        self.assertNotIn(forbidden, output)
                    result = json.loads(output)
                    self.assertEqual(result["sessionIdentity"], "verified")
                    self.assertEqual(result["execution"], "succeeded")
                    self.assertEqual(result["count"], 1)
                    self.assertEqual(result["cleanup"], "confirmed")
                    self.assertNotIn("records", result)
                    self.assertIn("Name", result["fields"], msg={key: result[key] for key in ("stage", "execution", "failure")})
                    self.assertEqual(result["fields"]["Name"]["present"], 1)
                    if command == "Get-HostedConnectionFilterPolicy":
                        self.assertEqual(result["fields"]["EnableSafeList"]["null"], 1)
                        self.assertEqual(result["defaultCount"], 1)
                    if command == "Get-HostedOutboundSpamFilterPolicy":
                        self.assertEqual(result["customCount"], 1)
                        policy_digest = result["relationshipDigests"][0]
                    if command == "Get-HostedOutboundSpamFilterRule":
                        self.assertEqual(len(result["relationshipDigests"]), 1)
                        self.assertEqual(result["relationshipDigests"][0], policy_digest)
            proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                   encoded.decode("ascii")], input=json.dumps({
                "token": "fixture-bearer", "tenant": "00000000-0000-0000-0000-000000000002",
                "operator": "operator@example.test", "command": "Get-HostedOutboundSpamFilterRule",
                "digestKey": key, "readOnly": True,
            }).encode(), capture_output=True, check=True, timeout=20)
            result = json.loads(proc.stdout.decode("utf-8-sig"))
            self.assertEqual(result["sessionIdentity"], "mismatch")
            self.assertEqual(result["execution"], "not_attempted")
            self.assertEqual(result["cleanup"], "confirmed")
            proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                   encoded.decode("ascii")], input=json.dumps({
                "token": "fixture-denied", "tenant": "00000000-0000-0000-0000-000000000001",
                "operator": "operator@example.test", "command": "Get-HostedOutboundSpamFilterRule",
                "digestKey": key, "readOnly": True,
            }).encode(), capture_output=True, check=True, timeout=20)
            output = proc.stdout.decode("utf-8-sig")
            self.assertNotIn("fixture-sensitive-error", output)
            result = json.loads(output)
            self.assertEqual(result["execution"], "failed")
            self.assertEqual(result["count"], 0)
            self.assertEqual(result["cleanup"], "confirmed")
            self.assertIsNotNone(result["failure"])

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is unavailable")
    def test_import_only_pilot_never_invokes_configuration_commands(self):
        source = Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts"
        worker = source.read_text(encoding="utf-8").split("const defenderPilotScript = String.raw`", 1)[1].split("`;", 1)[0]
        fixtures = r"""
$global:connected = $false
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline {
    param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting)
    if ($AccessToken -ne 'fixture-bearer') { throw 'Fixture token mismatch.' }
    $global:connected = $true
}
function Get-ConnectionInformation {
    if ($global:connected) {
        [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$false;
            CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' }
    }
}
function Disconnect-ExchangeOnline { param([switch]$Confirm); $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported); return $true }
function Get-HostedConnectionFilterPolicy { [CmdletBinding()] param(); 'READ_WAS_INVOKED' }
function Get-HostedOutboundSpamFilterPolicy { [CmdletBinding()] param(); 'READ_WAS_INVOKED' }
function Get-HostedOutboundSpamFilterRule { [CmdletBinding()] param(); 'READ_WAS_INVOKED' }
"""
        with TemporaryDirectory() as directory:
            script = Path(directory) / "defender-import-fixture.ps1"
            script.write_text(fixtures + worker, encoding="utf-8")
            path = str(script).replace("'", "''")
            encoded = base64.b64encode(f"& ([ScriptBlock]::Create([IO.File]::ReadAllText('{path}')))".encode("utf-16le"))
            for command in ("Get-HostedConnectionFilterPolicy", "Get-HostedOutboundSpamFilterPolicy",
                            "Get-HostedOutboundSpamFilterRule"):
                with self.subTest(command=command):
                    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                           encoded.decode("ascii")], input=json.dumps({
                        "token": "fixture-bearer", "tenant": "00000000-0000-0000-0000-000000000001",
                        "operator": "operator@example.test", "categories": [], "command": command,
                        "collect": False, "importOnly": True,
                    }).encode(), capture_output=True, check=True, timeout=20)
                    self.assertNotIn(b"fixture-bearer", proc.stdout + proc.stderr)
                    self.assertNotIn(b"READ_WAS_INVOKED", proc.stdout + proc.stderr)
                    result = json.loads(proc.stdout.decode("utf-8-sig"))
                    self.assertEqual(result["connection"], "accepted")
                    self.assertEqual(result["sessionIdentity"], "verified")
                    self.assertTrue(result["imported"])
                    self.assertEqual(result["execution"], "not_attempted")
                    self.assertEqual(result["count"], 0)
                    self.assertNotIn("records", result)
                    self.assertEqual(result["cleanup"], "confirmed")
            for token, tenant, command, expected_identity, expected_cleanup in (
                ("fixture-bearer", "00000000-0000-0000-0000-000000000003",
                 "Get-HostedConnectionFilterPolicy", "mismatch", "confirmed"),
                ("invalid", "00000000-0000-0000-0000-000000000001",
                 "Get-HostedConnectionFilterPolicy", "unverified", "confirmed"),
                ("fixture-bearer", "00000000-0000-0000-0000-000000000001",
                 "Get-DkimSigningConfig", "unverified", "not_required"),
            ):
                with self.subTest(expected_identity=expected_identity, command=command):
                    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                           encoded.decode("ascii")], input=json.dumps({
                        "token": token, "tenant": tenant, "operator": "operator@example.test",
                        "categories": [], "command": command, "importOnly": True,
                    }).encode(), capture_output=True, check=True, timeout=20)
                    result = json.loads(proc.stdout.decode("utf-8-sig"))
                    self.assertEqual(result["sessionIdentity"], expected_identity)
                    self.assertEqual(result["cleanup"], expected_cleanup)
                    self.assertEqual(result["execution"], "not_attempted")
                    self.assertNotIn("records", result)

    def test_reference_aligned_defender_headings_tables_and_values(self):
        from m365_final_config_docx import build_m365_report

        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        body = {"serviceId": "defender", "results": [
            {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterPolicy",
             "capturedAt": STAMP, "status": "captured", "records": [{
                 "id": "default", "Name": "Default", "IsDefault": True,
                 "BulkSpamAction": "MoveToJmf", "BulkThreshold": 7,
                 "MarkAsSpamEmptyMessages": None, "MarkAsSpamJavaScriptInHtml": "Off",
                 "SpamAction": "Quarantine", "RegionBlockList": [],
             }]},
            {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterRule",
             "capturedAt": STAMP, "status": "empty", "records": []},
            {"categoryId": "defender:dkim", "command": "Get-DkimSigningConfig",
             "capturedAt": STAMP, "status": "captured", "records": [{
                 "id": "domain", "Name": "example.test", "Enabled": False, "Status": "Valid",
                 "Selector1CNAME": None, "Selector2CNAME": "selector2.example.test",
             }]},
        ]}
        snapshot = validate_initial_defender_collection(
            ["defender:anti-spam", "defender:dkim"], json.dumps(body).encode(),
            verified_tenant_id=tenant, verified_operator_id=operator)
        service = build_defender_section(snapshot)
        document = Document(BytesIO(build_m365_report(
            "Fixture Project", "Fixture Client", str(tenant), [service])))
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertEqual(headings[:6], [
            "1 Executive Summary", "2 Document Objective",
            "3 Microsoft Defender (Email Security)", "3.1 Policies", "3.1.1 Anti-Spam",
            "3.1.2 Inbound Anti-Spam",
        ])
        self.assertIn("3.2 Rules", headings)
        self.assertIn("3.2.1 Email Authentication Setting (DKIM)", headings)
        toc = ["".join(node.text or "" for node in p._p.xpath(".//w:t"))
               for p in document.paragraphs if p.style.name.lower().startswith("toc")]
        for heading in headings[2:6] + headings[headings.index("3.2 Rules"):headings.index("3.2 Rules") + 2]:
            self.assertTrue(any(heading in line for line in toc), heading)
        self.assertTrue(any(p._p.xpath(".//w:hyperlink") for p in document.paragraphs
                            if p.style.name.lower().startswith("toc")))
        captions = [p.text for p in document.paragraphs if p.style.name == "Caption"]
        self.assertTrue(any("Inbound Anti-Spam" in caption for caption in captions))
        summary = next(table for table in document.tables if
                       [cell.text for cell in table.rows[0].cells] ==
                       ["No", "Description", "Configuration Status"])
        rows = [[cell.text for cell in row.cells] for row in summary.rows[1:]]
        self.assertEqual([row[0] for row in rows], ["1", "2", "3", "4"])
        self.assertEqual(rows[0][1:], ["Bulk email spam action",
                                         "Move message to Junk Email folder"])
        self.assertEqual(rows[1][1:], ["Bulk email threshold", "7"])
        self.assertEqual(rows[2][1:], ["Empty messages", "Not set"])
        self.assertEqual(rows[3][1:], ["JavaScript or VBScript in HTML", "Off"])
        self.assertNotIn("Object tags in HTML", [row[1] for row in rows])
        all_cells = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        self.assertEqual(all_cells.count("Bulk email spam action"), 1)
        self.assertIn("Spam Action", all_cells)
        self.assertIn("Region Block List", all_cells)
        self.assertIn("selector2.example.test", all_cells)
        self.assertIn("No custom rule", all_cells)
        # Appendix A was removed on 2026-12-16 (owner decision): scope and phase notes are not printed.
        paragraphs = "\n".join(p.text for p in document.paragraphs)
        for internal in ("Appendix", "Reference settings outside this phase", "Selected scope:",
                         "Microsoft Defender for Office 365 / Policies:"):
            self.assertNotIn(internal, paragraphs)

    @unittest.skipUnless(shutil.which("powershell.exe"), "Windows PowerShell is unavailable")
    def test_initial_defender_worker_projects_only_approved_fields_and_cleans_up(self):
        source = Path(__file__).resolve().parents[1] / "nextjs-frontend/app/api/m365/exchange/mail-flow.ts"
        worker = source.read_text(encoding="utf-8").split("const defenderPilotScript = String.raw`", 1)[1].split("`;", 1)[0]
        fixtures = r"""
$global:connected = $false
function Import-Module { param($Name, $RequiredVersion) }
function Connect-ExchangeOnline {
    param($AccessToken, $UserPrincipalName, $CommandName, [switch]$ShowBanner, [switch]$EnableErrorReporting)
    if ($AccessToken -ne 'fixture-bearer') { throw 'Fixture token mismatch.' }
    $global:connected = $true
}
function Get-ConnectionInformation {
    if ($global:connected) {
        [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$false;
            CertificateAuthentication=$false; TenantID='00000000-0000-0000-0000-000000000001' }
    }
}
function Disconnect-ExchangeOnline { param([switch]$Confirm); $global:connected = $false }
function Get-Command { param($Name, [switch]$ListImported); return $true }
function Get-HostedContentFilterPolicy {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name='Fixture Default'; IsDefault=$true; Enabled=$null; BulkThreshold=7;
        RegionBlockList=@('Synthetic region'); UnapprovedProperty='must not leave child process' }
}
function Get-HostedContentFilterRule { [CmdletBinding()] param() }
function Get-DkimSigningConfig { [CmdletBinding()] param() }
"""
        with TemporaryDirectory() as directory:
            script = Path(directory) / "defender-fixture.ps1"
            script.write_text(fixtures + worker, encoding="utf-8")
            path = str(script).replace("'", "''")
            encoded = base64.b64encode(f"& ([ScriptBlock]::Create([IO.File]::ReadAllText('{path}')))".encode("utf-16le"))
            for command, expected_count in (("Get-HostedContentFilterPolicy", 1),
                                            ("Get-HostedContentFilterRule", 0), ("Get-DkimSigningConfig", 0)):
                with self.subTest(command=command):
                    proc = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-EncodedCommand",
                                           encoded.decode("ascii")], input=json.dumps({
                        "token": "fixture-bearer", "tenant": "00000000-0000-0000-0000-000000000001",
                        "operator": "operator@example.test", "categories": [], "command": command,
                        "digestKey": base64.b64encode(bytes(range(32))).decode(), "collect": True,
                    }).encode(), capture_output=True, check=True, timeout=20)
                    self.assertNotIn(b"fixture-bearer", proc.stdout + proc.stderr)
                    self.assertNotIn(b"must not leave child process", proc.stdout + proc.stderr)
                    result = json.loads(proc.stdout.decode("utf-8-sig"))
                    self.assertEqual(result["sessionIdentity"], "verified")
                    self.assertEqual(result["cleanup"], "confirmed")
                    self.assertEqual(result["execution"], "succeeded")
                    self.assertEqual(result["count"], expected_count)
                    if expected_count:
                        row, = result["records"]
                        self.assertIsNone(row["Enabled"])
                        self.assertTrue(row["IsDefault"])
                        self.assertEqual(row["RegionBlockList"], ["Synthetic region"])
                        self.assertNotIn("UnapprovedProperty", row)

    def test_dkim_only_and_mixed_service_documents(self):
        from m365_final_config_agents import CollectionSource, ReportCategory, ServiceSection, entra_service_section
        from m365_final_config_docx import build_m365_report

        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        body = {"serviceId": "defender", "results": [{
            "categoryId": "defender:dkim", "command": "Get-DkimSigningConfig",
            "capturedAt": STAMP, "status": "empty", "records": [],
        }]}
        defender = build_defender_section(validate_initial_defender_collection(
            ["defender:dkim"], json.dumps(body).encode(), verified_tenant_id=tenant,
            verified_operator_id=operator))
        entra = entra_service_section("Fixture Client", datetime.fromisoformat(STAMP.replace("Z", "+00:00")), [
            ("overview", "Tenant Overview and Properties", {"status": "captured", "data": {"displayName": "Fixture"}}),
        ])
        exchange = ServiceSection("exchange", "Exchange Online", (
            ReportCategory("exchange:mail-flow", "Mail Flow Settings", ((
                "Get-TransportConfig", {"status": "empty", "message": "No records returned."}),)),
        ), CollectionSource("Synthetic Exchange source", "No tenant was queried."))
        for services in ([defender], [entra, defender], [exchange, defender], [entra, exchange, defender]):
            with self.subTest(services=[service.service_id for service in services]):
                document = Document(BytesIO(build_m365_report(
                    "Fixture Project", "Fixture Client", str(tenant), services)))
                content = "\n".join(paragraph.text for paragraph in document.paragraphs)
                headings = [paragraph.text for paragraph in document.paragraphs
                            if paragraph.style.name.startswith("Heading")]
                self.assertIn("Email Authentication Setting (DKIM)", content)
                status = [tuple(cell.text for cell in table.rows[0].cells) for table in document.tables]
                self.assertIn(("Status", "No records"), status)
                self.assertNotIn("No records were returned", content)
                self.assertEqual(any(title.endswith("Microsoft Entra ID") for title in headings), entra in services)
                self.assertEqual(any(title.endswith("Exchange Online") for title in headings), exchange in services)

    def test_initial_defender_backend_preparation_and_shared_docx(self):
        from entra_api import prepare_defender_export
        from m365_final_config_docx import build_m365_report

        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        body = {"serviceId": "defender", "results": [
            {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterPolicy",
             "capturedAt": STAMP, "status": "captured", "records": [
                 {"id": "default", "Name": "Default", "IsDefault": True,
                  "BulkThreshold": 7, "RegionBlockList": []}]},
            {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterRule",
             "capturedAt": STAMP, "status": "empty", "records": []},
            {"categoryId": "defender:dkim", "command": "Get-DkimSigningConfig",
             "capturedAt": STAMP, "status": "empty", "records": []},
        ]}
        selection = json.dumps(["defender:anti-spam", "defender:dkim"])
        graph = json.dumps({"tenant": str(tenant), "captured": STAMP, "rows": []})
        collected = json.dumps({"verifiedTenantId": str(tenant), "verifiedOperatorId": str(operator),
                                "payload": body})
        args, exchange, defender = prepare_defender_export(
            "Fixture Project", "Fixture Client", selection, graph, None, collected)
        self.assertIsNone(exchange)
        self.assertEqual(defender.verified_operator_id, operator)
        service = build_defender_section(defender)
        self.assertEqual([category.label for category in service.categories if not category.structural],
                         ["Inbound Anti-Spam", "DKIM Configuration"])
        doc = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client", str(tenant), [service])))
        text = "\n".join(p.text for p in doc.paragraphs)
        tables = "\n".join(cell.text for table in doc.tables for row in table.rows for cell in row.cells)
        self.assertIn("Microsoft Defender for Office 365", text)
        self.assertIn("Email Authentication Setting (DKIM)", text)
        self.assertIn("Default", tables)
        self.assertIn("Bulk email threshold", tables)
        # Appendix A was removed on 2026-12-16 (owner decision): command statuses are not printed.
        self.assertNotIn("Get-DkimSigningConfig", text + tables)
        bad = json.loads(collected)
        bad["verifiedTenantId"] = "00000000-0000-0000-0000-000000000003"
        with self.assertRaises(HTTPException):
            prepare_defender_export("Fixture Project", "Fixture Client", selection, graph, None, json.dumps(bad))
        bad = json.loads(collected)
        bad["verifiedOperatorId"] = "invalid"
        with self.assertRaises(HTTPException):
            prepare_defender_export("Fixture Project", "Fixture Client", selection, graph, None, json.dumps(bad))

    def test_initial_live_source_contract_is_limited_and_keeps_independent_results(self):
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        operator = UUID("00000000-0000-0000-0000-000000000002")
        body = {"serviceId": "defender", "results": [
            {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterPolicy",
             "capturedAt": STAMP, "status": "captured", "records": [{"id": "default", "Name": "Default",
                 "IsDefault": True, "Enabled": None, "BulkThreshold": 7, "RegionBlockList": []}]},
            {"categoryId": "defender:anti-spam", "command": "Get-HostedContentFilterRule",
             "capturedAt": STAMP, "status": "permission_denied", "records": []},
            {"categoryId": "defender:dkim", "command": "Get-DkimSigningConfig",
             "capturedAt": STAMP, "status": "empty", "records": []},
        ]}
        payload = json.dumps(body).encode()
        snapshot = validate_initial_defender_collection(
            ["defender:anti-spam", "defender:dkim"], payload,
            verified_tenant_id=tenant, verified_operator_id=operator)
        self.assertEqual(snapshot.verified_tenant_id, tenant)
        self.assertEqual(snapshot.verified_operator_id, operator)
        self.assertEqual([row.status for row in snapshot.results],
                         ["captured", "permission_denied", "empty"])
        self.assertIsNone(snapshot.results[0].records[0]["Enabled"])
        self.assertTrue(all(row.source == "Delegated Exchange Online PowerShell" for row in snapshot.results))
        self.assertEqual(snapshot.relationships[0].issue, "rule_source_incomplete")
        body["results"][0]["records"][0]["BulkThreshold"] = {"invalidType": True}
        with self.assertRaisesRegex(DefenderValidationError, "Unsupported Defender configuration property type"):
            validate_initial_defender_collection(["defender:anti-spam", "defender:dkim"], json.dumps(body).encode(),
                                                 verified_tenant_id=tenant, verified_operator_id=operator)
        body["results"][0]["records"][0]["BulkThreshold"] = 7
        with self.assertRaises(DefenderValidationError):
            validate_initial_defender_collection(["defender:anti-spam"], payload,
                                                 verified_tenant_id=tenant, verified_operator_id=operator)
        with self.assertRaises(DefenderValidationError):
            validate_initial_defender_collection(["defender:anti-spam", "defender:dkim"], payload,
                                                 verified_tenant_id=None, verified_operator_id=operator)

    def test_live_observed_default_policy_shape_and_empty_sources(self):
        body = fixture("defender:anti-spam", "defender:dkim")
        captured(source(body, "Get-HostedContentFilterPolicy"), {
            "id": "policy-default", "Name": "Default", "IsDefault": True,
            "BulkThreshold": 7, "RegionBlockList": [],
            "MarkAsSpamEmptyMessages": "Off",
        })
        snapshot = validate(["defender:anti-spam", "defender:dkim"], body)
        self.assertEqual(snapshot.results[0].records[0]["IsDefault"], True)
        self.assertTrue(all(row.status == "empty" for row in snapshot.results[1:]))
        self.assertIsNone(next(item for item in snapshot.relationships if item.policy).issue)
        policy = source(body, "Get-HostedContentFilterPolicy")["records"][0]
        policy["IsDefault"] = None
        self.assertIsNone(validate(["defender:anti-spam", "defender:dkim"], body).results[0].records[0]["IsDefault"])
        policy["IsDefault"] = "false"
        with self.assertRaisesRegex(DefenderValidationError, "default-policy"):
            validate(["defender:anti-spam", "defender:dkim"], body)
        policy["IsDefault"] = False
        self.assertEqual(next(item for item in validate(["defender:anti-spam", "defender:dkim"], body).relationships if item.policy).issue,
                         "unmatched_policy")

    def test_all_seven_sources_and_synthetic_provenance(self):
        selected = tuple(CATEGORIES)
        body = fixture(*selected)
        captured(source(body, "Get-HostedContentFilterPolicy"), {
            "id": "spam-default", "Name": "Default", "Kind": "default",
            "BulkThreshold": 7, "MarkAsSpamEmptyMessages": False,
        })
        captured(source(body, "Get-HostedConnectionFilterPolicy"), {
            "id": "connection-default", "Name": "Default", "Kind": "default",
            "IPAllowList": [], "EnableSafeList": None,
        })
        captured(source(body, "Get-HostedOutboundSpamFilterPolicy"), {
            "id": "outbound-default", "Name": "Default", "Kind": "default",
            "RecipientLimitPerDay": 300,
        })
        captured(source(body, "Get-AntiPhishPolicy"), {
            "id": "phish-custom", "Name": "Finance | €", "Kind": "custom",
            "PhishThresholdLevel": 3, "EnableMailboxIntelligence": True,
            "settings": {"EnableSpoofIntelligence": False,
                         "TargetedDomainsToProtect": ["line one | `quoted`\\path\nline two"]},
        })
        captured(source(body, "Get-MalwareFilterPolicy"), {
            "id": "malware-default", "Name": "Default", "Kind": "default",
            "EnableFileFilter": True, "FileTypes": ["exe", "js"], "ZapEnabled": False,
        })
        captured(source(body, "Get-SafeAttachmentPolicy"), {
            "id": "attachment-custom", "Name": "Attachment review", "Kind": "custom",
            "Action": "Block", "Redirect": False,
        })
        captured(source(body, "Get-SafeLinksPolicy"), {
            "id": "links-default", "Name": "Built-in protection", "Kind": "built_in",
            "EnableSafeLinksForEmail": True, "DoNotRewriteUrls": [],
        })
        captured(source(body, "Get-ATPBuiltInProtectionRule", "defender:safe-links"), {
            "id": "built-in-links", "Name": "Built-in protection", "Kind": "built_in",
            "ExceptIfRecipientDomainIs": ["example.test"],
        })
        captured(source(body, "Get-ATPProtectionPolicyRule", "defender:safe-attachments"), {
            "id": "preset-attachments", "Name": "Strict preset", "Kind": "preset",
            "RecipientDomainIs": ["example.test"],
        })
        captured(source(body, "Get-TenantAllowBlockListItems:Sender"), {
            "id": "tab-one", "Value": "blocked.example.test", "ListType": "Sender",
            "Action": "Block", "ExpirationDate": None,
        })
        captured(source(body, "Get-TenantAllowBlockListSpoofItems"), {
            "id": "spoof-one", "SpoofedUser": "spoofed.example.test",
            "SendingInfrastructure": "sending.example.test", "SpoofType": "External", "Action": "Allow",
        })
        captured(source(body, "Get-DkimSigningConfig"), {
            "id": "dkim-one", "Name": "example.test", "Enabled": False,
            "Status": "CnameMissing", "Selector1CNAME": "selector1.example.test",
            "Selector2CNAME": None,
        })
        result = validate(selected, body)
        self.assertEqual(result.service_id, "defender")
        self.assertIsNone(result.verified_tenant_id)
        self.assertEqual({r.category_id for r in result.results}, set(selected))
        self.assertTrue(all(r.source.startswith("Synthetic") for r in result.results))
        self.assertEqual(len(result.results), sum(len(CATEGORIES[key][1]) for key in selected))
        self.assertIsNone(source(body, "Get-DkimSigningConfig")["records"][0]["Selector2CNAME"])
        self.assertEqual(next(r for r in result.results if r.command == "Get-AntiPhishPolicy")
                         .records[0]["settings"]["TargetedDomainsToProtect"][0],
                         "line one | `quoted`\\path\nline two")

    def test_policy_rule_join_preserves_names_scope_priority_and_unmatched(self):
        category = "defender:anti-phishing"
        body = fixture(category)
        captured(source(body, "Get-AntiPhishPolicy"),
                 {"id": "p1", "Name": "Finance policy", "Kind": "custom", "PhishThresholdLevel": 2},
                 {"id": "p2", "Name": "Unassigned policy", "Kind": "custom", "EnableSpoofIntelligence": False})
        captured(source(body, "Get-AntiPhishRule"),
                 {"id": "r1", "Name": "Finance users", "AntiPhishPolicy": "Finance policy",
                  "Enabled": True, "Priority": 0, "SentTo": ["finance@example.test"],
                  "ExceptIfRecipientDomainIs": ["exception.example.test"]},
                 {"id": "r2", "Name": "Finance groups", "AntiPhishPolicy": "FINANCE POLICY",
                  "Enabled": False, "Priority": 1, "SentToMemberOf": ["audit@example.test"]},
                 {"id": "r3", "Name": "Orphan", "AntiPhishPolicy": "Missing policy",
                  "Enabled": False, "Priority": 2})
        relationships = validate([category], body).relationships
        linked = next(item for item in relationships if item.policy and item.policy["id"] == "p1")
        self.assertEqual([r["Name"] for r in linked.rules], ["Finance users", "Finance groups"])
        self.assertEqual([r["Priority"] for r in linked.rules], [0, 1])
        self.assertFalse(linked.rules[1]["Enabled"])
        self.assertEqual(linked.rules[0]["ExceptIfRecipientDomainIs"], ["exception.example.test"])
        self.assertTrue(any(item.issue == "unmatched_policy" for item in relationships))
        self.assertTrue(any(item.issue == "unmatched_rule" for item in relationships))

    def test_partial_failure_retains_success_and_distinguishes_statuses(self):
        category = "defender:safe-links"
        body = fixture(category)
        captured(source(body, "Get-SafeLinksPolicy"), {"id": "p1", "Name": "Default", "Kind": "default",
                                                         "EnableSafeLinksForEmail": None})
        source(body, "Get-SafeLinksRule").update(status="permission_denied", errorCode="access_denied", limitationCode="read_denied")
        source(body, "Get-ATPBuiltInProtectionRule").update(status="unsupported", errorCode="unsupported_scope", limitationCode="feature_unlicensed")
        source(body, "Get-ATPProtectionPolicyRule").update(status="unavailable", errorCode="source_unavailable")
        result = validate([category], body, verified_tenant_id=UUID("12345678-0000-0000-0000-000000000000"))
        self.assertEqual(result.verified_tenant_id, UUID("12345678-0000-0000-0000-000000000000"))
        self.assertEqual([r.status for r in result.results], ["captured", "permission_denied", "unsupported", "unavailable"])
        self.assertEqual(result.relationships[0].issue, "rule_source_incomplete")
        self.assertIsNone(result.results[0].records[0]["EnableSafeLinksForEmail"])
        self.assertIn("denied", result.results[1].coverage)
        self.assertEqual(result.results[2].limitation_code, "feature_unlicensed")

    def test_partial_rule_result_and_empty_are_distinct(self):
        body = fixture("defender:anti-malware")
        captured(source(body, "Get-MalwareFilterRule"), {
            "id": "rule-only", "Name": "Visible rule", "MalwareFilterPolicy": "Hidden policy",
            "Enabled": False, "Priority": 4,
        }, status="partial")
        result = validate(["defender:anti-malware"], body)
        self.assertEqual(result.results[0].status, "empty")
        self.assertEqual(result.results[1].status, "partial")
        self.assertEqual(result.relationships[0].issue, "unmatched_rule")
        self.assertEqual(result.relationships[0].rules[0]["Name"], "Visible rule")

    def test_failed_source_and_invalid_limitation(self):
        category = "defender:anti-spam"
        body = fixture(category)
        source(body, "Get-HostedContentFilterRule").update(
            status="retrieval_failed", errorCode="source_failed", limitationCode="command_failed")
        result = validate([category], body)
        self.assertEqual(result.results[1].status, "retrieval_failed")
        self.assertEqual(result.results[1].limitation_code, "command_failed")
        altered = deepcopy(body)
        source(altered, "Get-HostedContentFilterRule")["limitationCode"] = "feature_unlicensed"
        with self.assertRaises(DefenderValidationError):
            validate([category], altered)

    def test_reject_untrusted_provenance_invalid_records_and_secrets(self):
        category = "defender:dkim"
        body = fixture(category)
        row = source(body, "Get-DkimSigningConfig")
        captured(row, {"id": "one", "Name": "example.test", "Enabled": True})
        for changed in (
            lambda b: b.update(verifiedTenantId="forged"),
            lambda b: b["results"][0].update(source="Delegated PowerShell"),
            lambda b: b["results"][0]["records"][0].update(UnknownProperty="value"),
            lambda b: b["results"][0]["records"][0].update(Status="Bearer secret-token"),
            lambda b: b["results"][0].update(status="empty"),
            lambda b: b["results"][0].update(capturedAt="2026-11-27T00:00:00"),
            lambda b: b["results"][0]["records"].append(deepcopy(b["results"][0]["records"][0])),
        ):
            case = deepcopy(body)
            changed(case)
            with self.assertRaises(DefenderValidationError):
                validate([category], case)
        with self.assertRaises(DefenderValidationError):
            validate([category], body, verified_tenant_id="browser-claim")

    def test_nested_allowlist_and_duplicate_policy_names(self):
        category = "defender:anti-phishing"
        body = fixture(category)
        captured(source(body, "Get-AntiPhishPolicy"), {
            "id": "one", "Name": "A policy", "settings": {"EnableSpoofIntelligence": False},
        })
        self.assertEqual(validate([category], body).results[0].records[0]["settings"]["EnableSpoofIntelligence"], False)
        altered = deepcopy(body)
        altered["results"][0]["records"][0]["settings"]["Unapproved"] = True
        with self.assertRaises(DefenderValidationError):
            validate([category], altered)
        altered = deepcopy(body)
        altered["results"][0]["records"].append({"id": "two", "Name": "a POLICY"})
        with self.assertRaisesRegex(DefenderValidationError, "Duplicate Defender policy name"):
            validate([category], altered)

    def test_each_custom_policy_family_uses_its_reference_field(self):
        for rule_command, (policy_command, reference_field) in RULE_POLICY_FIELDS.items():
            category = next(key for key, (_, commands) in CATEGORIES.items()
                            if rule_command in commands)
            with self.subTest(rule=rule_command):
                body = fixture(category)
                captured(source(body, policy_command), {"id": "policy-id", "Name": "Policy A"})
                captured(source(body, rule_command), {"id": "rule-id", "Name": "Rule B",
                                                       reference_field: "Policy A", "Enabled": True})
                joined = validate([category], body).relationships
                self.assertEqual(next(item for item in joined if item.policy and item.policy["id"] == "policy-id")
                                 .rules[0]["Name"], "Rule B")

    def test_limits_and_selection(self):
        category = "defender:tenant-allow-block-list"
        body = fixture(category)
        row = source(body, "Get-TenantAllowBlockListItems:Sender")
        captured(row, *({"id": f"entry-{i}", "Value": f"sender{i}.example.test",
                         "ListType": "Sender", "Action": "Block"} for i in range(MAX_RECORDS)))
        self.assertEqual(len(validate([category], body).results[0].records), MAX_RECORDS)
        row["records"].append({"id": "overflow", "Value": "overflow.example.test", "ListType": "Sender"})
        with self.assertRaisesRegex(DefenderValidationError, "2,000"):
            validate([category], body)
        with self.assertRaisesRegex(DefenderValidationError, "7 MiB"):
            validate_defender_fixture([category], b" " * (MAX_PAYLOAD_BYTES + 1))
        for selection in ([], [category, category], ["defender:unknown"]):
            with self.assertRaises(DefenderValidationError):
                validate(selection, fixture(category))



class DefenderPresentationWordingTests(unittest.TestCase):
    def test_mapped_codes_show_only_the_description_and_unmapped_values_are_kept(self):
        from defender_config import defender_display, inbound_status
        self.assertEqual(inbound_status("BulkSpamAction", "MoveToJmf"), "Move message to Junk Email folder")
        self.assertEqual(inbound_status("BulkSpamAction", "Quarantine"), "Quarantine message")
        self.assertEqual(defender_display("SpamAction", "NoAction"), "No additional action")
        self.assertEqual(defender_display("ActionWhenThresholdReached", "BlockUserForToday"),
                         "Block sender from sending until the following day")
        # Unmapped technical values and mapped codes outside their documented fields stay exactly as collected.
        self.assertEqual(inbound_status("BulkSpamAction", "AddXHeader"), "AddXHeader")
        self.assertEqual(defender_display("ActionWhenThresholdReached", "BlockUser"), "BlockUser")
        self.assertEqual(defender_display("Name", "NoAction"), "NoAction")
        self.assertEqual(defender_display("Name", "Policy (Strict)"), "Policy (Strict)")

    def test_report_wording_and_collected_values_are_preserved(self):
        from m365_final_config_docx import build_m365_report

        tenant = UUID(int=1)
        selected = ("defender:anti-spam", "defender:outbound-anti-spam")
        body = {"serviceId": "defender", "results": [
            {"categoryId": category, "command": command, "capturedAt": STAMP, "status": "empty", "records": []}
            for category in selected for command in INITIAL_COMMANDS[category]]}
        captured(source(body, "Get-HostedContentFilterPolicy"),
                 {"id": "inbound", "Name": "Default (Default)", "IsDefault": True, "BulkSpamAction": "MoveToJmf",
                  "HighConfidenceSpamAction": "NoAction"},
                 {"id": "custom", "Name": "Custom inbound", "IsDefault": False, "BulkSpamAction": "AddXHeader"})
        captured(source(body, "Get-HostedOutboundSpamFilterPolicy"),
                 {"id": "outbound", "Name": "Default", "IsDefault": True, "ActionWhenThresholdReached": "BlockUserForToday"})
        snapshot = validate_initial_defender_collection(list(selected),
                                                        json.dumps(body).encode(), verified_tenant_id=tenant,
                                                        verified_operator_id=UUID(int=2))
        document = Document(BytesIO(build_m365_report("Fixture Project", "Fixture Client", str(tenant),
                                                      [build_defender_section(snapshot)])))
        cells = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        for removed in ("(MoveToJmf)", "(NoAction)", "(BlockUserForToday)", "(TrackClicks)", "type unverified"):
            self.assertNotIn(removed, cells)
        for shown in ("Move message to Junk Email folder", "No additional action",
                      "Block sender from sending until the following day", "AddXHeader", "Default (Default)", "Non-default"):
            self.assertIn(shown, cells)
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertTrue(any(h.endswith("Anti-Spam outbound policy (Default)") for h in headings))
        self.assertIn("Outbound Anti-Spam", [category.label for category in build_defender_section(snapshot).categories])
        self.assertEqual(snapshot.results[0].records[0]["BulkSpamAction"], "MoveToJmf")
        self.assertEqual(snapshot.results[2].records[0]["ActionWhenThresholdReached"], "BlockUserForToday")


if __name__ == "__main__":
    unittest.main()
