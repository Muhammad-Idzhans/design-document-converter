"""Synthetic Intune schema, paging, and report checks; no network or tenant access."""

import test_offline  # noqa: F401  (first: keeps tests offline)
import unittest
import json
from io import BytesIO
from zipfile import ZipFile
from datetime import datetime, timezone

from docx import Document

from unittest.mock import patch as _offline_patch

# Load shared configuration with cloud storage and the AI provider disabled, even when .env is present.
with _offline_patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                                         "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import config  # noqa: F401

from m365_final_config_docx import build_m365_report
from intune_config import (BASE, CATEGORIES, IntuneValidationError, build_intune_section,
                           collect_mocked_intune, validate_live_intune_collection)
from uuid import UUID


STAMP = datetime(2026, 12, 4, tzinfo=timezone.utc)
CONFIG = "/deviceManagement/deviceConfigurations"
COMPLIANCE = "/deviceManagement/deviceCompliancePolicies"
ANDROID = "/deviceAppManagement/androidManagedAppProtections"
IOS = "/deviceAppManagement/iosManagedAppProtections"


def policy(kind, id="a100"):
    return {"id": id, "@odata.type": "#microsoft.graph." + kind,
            "displayName": "Synthetic Policy", "version": 1}


class IntuneOfflineTests(unittest.TestCase):
    def test_three_categories_and_supported_platform_types(self):
        pages = {
            CONFIG: {"value": [dict(policy("androidGeneralDeviceConfiguration"),
                                    passwordRequired=True, passwordMinimumLength=8,
                                    screenCaptureBlocked=False),
                               dict(policy("iosGeneralDeviceConfiguration", "a200"),
                                    passcodeRequired=True, passcodeBlockSimple=False)]},
            COMPLIANCE: {"value": [dict(policy("androidCompliancePolicy"),
                                        securityBlockJailbrokenDevices=True),
                                   dict(policy("iosCompliancePolicy", "b200"),
                                        passcodeMinimumLength=6),
                                   dict(policy("windows10CompliancePolicy", "b300"),
                                        bitLockerEnabled=True, secureBootEnabled=False)]},
            ANDROID: {"value": [dict(policy("androidManagedAppProtection"),
                                     pinRequired=True, minimumPinLength=6, saveAsBlocked=True)]},
            IOS: {"value": [dict(policy("iosManagedAppProtection"),
                                 pinRequired=False, printBlocked=True)]},
        }
        results = collect_mocked_intune(("intune:device-configuration", "intune:device-compliance",
                                         "intune:app-protection"), pages, captured_at=STAMP)
        self.assertEqual([len(item.records) for item in results], [2, 3, 1, 1])
        self.assertTrue(all(item.status == "captured" for item in results))
        section = build_intune_section(results)
        self.assertEqual(len(section.categories), 3)
        self.assertEqual(section.service_id, "intune")
        output = build_m365_report("Synthetic Intune", "Synthetic Client",
                                   "00000000-0000-0000-0000-000000000001", [section])
        with ZipFile(BytesIO(output)) as package:
            self.assertIsNone(package.testzip())
            self.assertFalse(any("vbaProject" in name for name in package.namelist()))
        document = Document(BytesIO(output))
        headings = [paragraph.text for paragraph in document.paragraphs if paragraph.style.name.startswith("Heading")]
        self.assertTrue(any(paragraph._p.xpath('.//w:hyperlink') for paragraph in document.paragraphs
                            if paragraph.style.name.lower().startswith('toc')))
        self.assertTrue(any('policy inventory' in paragraph.text for paragraph in document.paragraphs
                            if paragraph.style.name == 'Caption'))
        for title in ("Device Configuration Policy", "Device Compliance Policy", "App Protection Policies",
                      "3.1.1 Synthetic Policy", "3.1.2 Synthetic Policy", "3.2.1 Synthetic Policy",
                      "3.3.1 Synthetic Policy", "3.3.2 Synthetic Policy"):
            self.assertTrue(any(title in heading for heading in headings), title)
        self.assertTrue(any("Synthetic" in paragraph.text for paragraph in document.paragraphs))
        report_text = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        for label in ("Minimum password length", "Block simple passcodes", "Require BitLocker health",
                      "Minimum app PIN length", "Block printing"):
            self.assertIn(label, report_text)
        self.assertIn("Not available", report_text)
        self.assertNotIn("[Client/Entity/Company Name]", report_text)

    def test_null_missing_empty_and_non_target_subtype(self):
        pages = {CONFIG: {"value": [dict(policy("iosGeneralDeviceConfiguration"),
                                          description=None, airDropBlocked=False),
                                     policy("macOSGeneralDeviceConfiguration", "a200")]}}
        source, = collect_mocked_intune(("intune:device-configuration",), pages, captured_at=STAMP)
        self.assertEqual(source.status, "partial")
        self.assertEqual(len(source.records), 2)  # The unmapped type is listed with its metadata.
        self.assertFalse(source.records[1]["mapped"])
        self.assertIsNone(source.records[0]["description"])
        self.assertEqual(source.unsupported_records[0]["type"],
                         "#microsoft.graph.macOSGeneralDeviceConfiguration")
        self.assertEqual(source.unsupported_records[0]["name"], "Synthetic Policy")
        self.assertIs(source.records[0]["airDropBlocked"], False)
        self.assertNotIn("cameraBlocked", source.records[0])
        self.assertIn("Other policy subtypes", source.limitation)
        empty, = collect_mocked_intune(("intune:device-configuration",), {CONFIG: {"value": []}},
                                       captured_at=STAMP)
        self.assertEqual(empty.status, "empty")
        unsupported, = collect_mocked_intune(("intune:device-configuration",),
            {CONFIG: {"value": [policy("macOSGeneralDeviceConfiguration")]}}, captured_at=STAMP)
        self.assertEqual(unsupported.status, "partial")
        self.assertEqual([record["displayName"] for record in unsupported.records], ["Synthetic Policy"])
        invalid, = collect_mocked_intune(("intune:device-configuration",),
            {CONFIG: {"value": [dict(policy("x"), **{"@odata.type": "not-a-graph-type"})]}}, captured_at=STAMP)
        self.assertEqual((invalid.status, invalid.records), ("unsupported", ()))

    def test_pagination_and_partial_failure(self):
        next_page = BASE + COMPLIANCE + "?$skiptoken=abc"
        pages = {COMPLIANCE: {"value": [policy("windows10CompliancePolicy")], "@odata.nextLink": next_page},
                 COMPLIANCE + "?$skiptoken=abc": {"status": "permission_denied"}}
        source, = collect_mocked_intune(("intune:device-compliance",), pages, captured_at=STAMP)
        self.assertEqual(source.status, "partial")
        self.assertEqual(len(source.records), 1)
        for bad in ("https://evil.example/v1.0" + COMPLIANCE,
                    BASE + "/users?$skiptoken=x", BASE + COMPLIANCE + "#fragment"):
            with self.subTest(bad=bad), self.assertRaises(IntuneValidationError):
                collect_mocked_intune(("intune:device-compliance",),
                                      {COMPLIANCE: {"value": [], "@odata.nextLink": bad}},
                                      captured_at=STAMP)

    def test_invalid_type_and_record_limit(self):
        with self.assertRaises(IntuneValidationError):
            collect_mocked_intune(("intune:device-compliance",),
                                  {COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy"),
                                                                     bitLockerEnabled="false")]}},
                                  captured_at=STAMP)
        with self.assertRaises(IntuneValidationError):
            collect_mocked_intune(("intune:device-compliance",),
                                  {COMPLIANCE: {"value": [policy("windows10CompliancePolicy", str(i))
                                                             for i in range(2001)]}}, captured_at=STAMP)

    def test_denied_and_failed_are_not_empty(self):
        for status in ("permission_denied", "unsupported", "retrieval_failed"):
            with self.subTest(status=status):
                source, ios = collect_mocked_intune(("intune:app-protection",),
                    {ANDROID: {"status": status}, IOS: {"value": []}}, captured_at=STAMP)
                self.assertEqual(source.status, status)
                self.assertEqual(source.records, ())
                self.assertEqual(ios.status, "empty")
                section = build_intune_section((source, ios))
                from m365_final_config_agents import report_blocks, ReportTable
                blocks = report_blocks("Fixture", "Synthetic", "00000000-0000-0000-0000-000000000001", [section])
                # A failed source is Not available, never 0; only the successful empty source shows 0.
                self.assertEqual(summary_tables(blocks), [[["Android", "Not available"], ["iOS/iPadOS", "0"]]])

    def test_assignment_paging_and_partial_coverage(self):
        root = COMPLIANCE + "/a100/assignments"
        page = root + "?$skiptoken=next"
        target = {"@odata.type": "#microsoft.graph.deviceCompliancePolicyAssignment",
                  "target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget",
                             "groupId": "00000000-0000-0000-0000-000000000001"}}
        responses = {COMPLIANCE: {"value": [policy("windows10CompliancePolicy")]},
                     root: {"value": [target], "@odata.nextLink": BASE + page},
                     page: {"value": []}}
        source, = collect_mocked_intune(("intune:device-compliance",), responses, captured_at=STAMP)
        self.assertEqual(source.records[0]["assignments"]["status"], "captured")
        self.assertEqual(len(source.records[0]["assignments"]["targets"]), 1)
        del responses[page]
        source, = collect_mocked_intune(("intune:device-compliance",), responses, captured_at=STAMP)
        self.assertEqual(source.records[0]["assignments"]["status"], "partial")

    def test_verified_windows_subtypes_map_oma_and_non_default_general_settings(self):
        pages = {CONFIG: {"value": [dict(policy("windows10CustomConfiguration"),
                                          omaSettings=[{"omaUri": "./Synthetic/Uri", "displayName": "Synthetic",
                                                        "value": "synthetic-untyped-value"}]),
                                     dict(policy("windows10GeneralConfiguration", "b200"),
                                          passwordRequired=False, passwordMinimumLength=None,
                                          passwordRequiredType="synthetic-enum",
                                          screenCaptureBlocked=False, cameraBlocked=True)]}}
        source, = collect_mocked_intune(("intune:device-configuration",), pages, captured_at=STAMP)
        self.assertEqual(source.status, "captured")
        self.assertEqual(len(source.records), 2)
        self.assertEqual(source.records[0]["omaSettings"][0]["status"], "unsupported_type")
        self.assertNotIn("value", source.records[0]["omaSettings"][0])
        self.assertIn("1 OMA-URI value(s) are not displayed", source.limitation)
        self.assertIs(source.records[1]["passwordRequired"], False)
        self.assertIsNone(source.records[1]["passwordMinimumLength"])
        self.assertEqual(source.records[1]["passwordRequiredType"], "synthetic-enum")
        self.assertIs(source.records[1]["screenCaptureBlocked"], False)
        self.assertIs(source.records[1]["cameraBlocked"], True)
        section = build_intune_section((source,))
        report = build_m365_report("Synthetic Intune", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [section])
        document = Document(BytesIO(report))
        text = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        self.assertIn("./Synthetic/Uri", text)
        self.assertIn("Not displayed: unsupported value type", text)
        self.assertNotIn("synthetic-untyped-value", text)
        # The core settings keep their returned False and Null values in the main table.
        self.assertIn("Block screen capture\nFalse", text)
        self.assertIn("Require device password\nFalse", text)
        self.assertIn("Block camera\nTrue", text)
        self.assertIn("Required password type\nsynthetic-enum", text)
        paragraphs = "\n".join(p.text for p in document.paragraphs)
        self.assertNotIn("other documented setting", paragraphs)
        # Appendix A was removed on 2026-12-16 (owner decision): the settings grouped by returned value are not printed.
        self.assertNotIn("Windows general settings by returned value", paragraphs)

    def test_windows_compliance_password_type_shape(self):
        source, = collect_mocked_intune(("intune:device-compliance",), {
            COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy"),
                                       passwordRequiredType="synthetic-enum",
                                       passwordMinimumLength=None,
                                       bitLockerEnabled=False)]}}, captured_at=STAMP)
        self.assertEqual(source.status, "captured")
        self.assertEqual(source.records[0]["passwordRequiredType"], "synthetic-enum")
        self.assertIsNone(source.records[0]["passwordMinimumLength"])
        self.assertIs(source.records[0]["bitLockerEnabled"], False)

    def test_documented_assignment_target_and_missing_shapes(self):
        root = CONFIG + "/a100/assignments"
        documented = {"@odata.type": "#microsoft.graph.deviceConfigurationAssignment",
                      "target": {"@odata.type": "microsoft.graph.scopeTagGroupAssignmentTarget",
                                 "targetType": "user",
                                 "entraObjectId": "00000000-0000-0000-0000-000000000001"}}
        source, = collect_mocked_intune(("intune:device-configuration",),
            {CONFIG: {"value": [policy("windows10GeneralConfiguration")]},
             root: {"value": [documented]}}, captured_at=STAMP)
        assignment = source.records[0]["assignments"]
        self.assertEqual(assignment["status"], "captured")
        self.assertEqual(assignment["targets"][0]["targetType"], "user")
        self.assertNotIn("groupId", assignment["targets"][0])
        for malformed in ({"target": None}, {"target": {}},
                          {"target": {"@odata.type": "#microsoft.graph.unknownTarget"}},
                          {"@odata.type": None, "target": {"@odata.type": None}}):
            with self.subTest(malformed=malformed):
                source, = collect_mocked_intune(("intune:device-configuration",),
                    {CONFIG: {"value": [policy("windows10GeneralConfiguration")]},
                     root: {"value": [malformed]}}, captured_at=STAMP)
                self.assertEqual(source.records[0]["assignments"]["status"], "partial")

    def test_live_group_target_shape_without_assignment_discriminator(self):
        group_id = "00000000-0000-0000-0000-000000000001"
        for category, root, subtype in (("intune:device-configuration", CONFIG,
                                         "windows10GeneralConfiguration"),
                                        ("intune:device-compliance", COMPLIANCE,
                                         "windows10CompliancePolicy")):
            with self.subTest(category=category):
                source, = collect_mocked_intune((category,), {
                    root: {"value": [policy(subtype)]},
                    root + "/a100/assignments": {"value": [{
                        "id": "synthetic-assignment",
                        "target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget",
                                   "groupId": group_id}}]},
                }, captured_at=STAMP)
                assignment = source.records[0]["assignments"]
                self.assertEqual(assignment["status"], "captured")
                self.assertEqual(assignment["targets"][0]["assignmentType"], "Not returned")
                self.assertEqual(assignment["targets"][0]["type"], "groupAssignmentTarget")
                self.assertEqual(assignment["targets"][0]["groupId"], group_id)
                self.assertNotIn("targetType", assignment["targets"][0])
                self.assertNotIn("directoryObjectIdStatus", assignment["targets"][0])
                for invalid in ({"@odata.type": None,
                                 "target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget",
                                            "groupId": group_id}},
                                {"target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget"}}):
                    source, = collect_mocked_intune((category,), {
                        root: {"value": [policy(subtype)]},
                        root + "/a100/assignments": {"value": [invalid]},
                    }, captured_at=STAMP)
                    self.assertEqual(source.records[0]["assignments"]["status"], "partial")

    def test_phase3_mocked_collection_to_docx_preserves_coverage(self):
        config_assignment = CONFIG + "/a100/assignments"
        compliance_assignment = COMPLIANCE + "/a100/assignments"
        responses = {
            CONFIG: {"value": [dict(policy("windows10GeneralConfiguration"),
                                    passwordRequired=False, passwordMinimumLength=None),
                               policy("unmappedConfiguration", "b200")]},
            config_assignment: {"value": [{"id": "synthetic-assignment", "target": {
                "@odata.type": "#microsoft.graph.groupAssignmentTarget",
                "groupId": "00000000-0000-0000-0000-000000000001"}}]},
            COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy"),
                                        bitLockerEnabled=False)]},
            compliance_assignment: {"status": "permission_denied"},
            ANDROID: {"value": []},
            IOS: {"value": []},
        }
        sources = collect_mocked_intune(tuple(("intune:device-configuration",
                                               "intune:device-compliance",
                                               "intune:app-protection")),
                                        responses, captured_at=STAMP)
        # A denied assignment read leaves the compliance source partial, never captured.
        self.assertEqual([source.status for source in sources],
                         ["partial", "partial", "empty", "empty"])
        self.assertIn("Assignments were unavailable or incomplete for 1 policy.", sources[1].limitation)
        self.assertEqual(sources[0].records[0]["assignments"]["status"], "captured")
        self.assertEqual(sources[1].records[0]["assignments"]["status"], "permission_denied")
        self.assertIn("Other policy subtypes: 1", sources[0].limitation)
        output = build_m365_report("Synthetic Intune", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_intune_section(sources)])
        with ZipFile(BytesIO(output)) as package:
            self.assertIsNone(package.testzip())
            self.assertFalse(any("vbaProject" in name for name in package.namelist()))
        document = Document(BytesIO(output))
        all_text = "\n".join([paragraph.text for paragraph in document.paragraphs] +
                             [cell.text for table in document.tables for row in table.rows
                              for cell in row.cells])
        self.assertIn("Included group", all_text)
        self.assertIn("Group name unavailable", all_text)
        # Appendix A was removed on 2026-12-16 (owner decision): statuses, unsupported records, group identifiers and
        # scope-tag notes stay in the internal record and are not printed.
        record = internal_record(sources)
        for internal in ("Other policy subtypes: 1", "permission denied (1)", "Scope tags are not collected"):
            self.assertIn(internal, record)
            self.assertNotIn(internal, all_text)
        for internal in ("Unmapped policy inventory", "Unsupported Intune policy records", "unmappedConfiguration",
                         "Intune assignment group identifiers", "Appendix"):
            self.assertNotIn(internal, all_text)
        self.assertIn("Platform\nNumber of Policies\nAndroid\n0\niOS/iPadOS\n0", all_text)
        self.assertTrue(any(paragraph._p.xpath('.//w:hyperlink') for paragraph in document.paragraphs
                            if paragraph.style.name.lower().startswith("toc")))

    def test_phase4_verified_live_adapter_to_existing_docx_builder(self):
        from entra_api import prepare_intune_export
        tenant = "00000000-0000-0000-0000-000000000001"
        operator = "00000000-0000-0000-0000-000000000002"
        policy_id = "00000000-0000-0000-0000-000000000003"
        paths = ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"]
        responses = {CONFIG: {"value": [dict(policy("windows10GeneralConfiguration", policy_id),
                                            passwordRequired=False, __detailStatus="captured")]},
                     CONFIG + "/" + policy_id + "/assignments": {"value": [{"target": {
                         "@odata.type": "#microsoft.graph.groupAssignmentTarget", "groupId": tenant}}]},
                     COMPLIANCE: {"value": []}, ANDROID: {"value": []}, IOS: {"value": []}}
        payload = {"verifiedTenantId": tenant, "verifiedOperatorId": operator,
                   "capturedAt": STAMP.isoformat(), "responses": responses}
        snapshot = json.dumps({"tenant": tenant, "captured": STAMP.isoformat(), "rows": []})
        args, validated = prepare_intune_export("Synthetic Intune", "Synthetic Client",
                                                 json.dumps(paths), snapshot, None, json.dumps(payload))
        self.assertEqual(validated.verified_tenant_id, UUID(tenant))
        self.assertEqual(validated.sources[0].records[0]["passwordRequired"], False)
        self.assertEqual(validated.sources[0].records[0]["detailStatus"], "captured")
        section = build_intune_section(validated.sources, verified_snapshot=validated)
        document = Document(BytesIO(build_m365_report(*args[:3], [section], args[5])))
        text = "\n".join([paragraph.text for paragraph in document.paragraphs] +
                         [cell.text for table in document.tables for row in table.rows for cell in row.cells])
        # Appendix A was removed on 2026-12-16 (owner decision): the live provenance stays in the internal source.
        self.assertEqual(section.source.name, "Delegated Microsoft Graph v1.0")
        self.assertIn("Scope tags are not collected", section.source.description)
        for internal in ("Delegated Microsoft Graph v1.0", "Synthetic Intune policy fixture", "Scope tags are not collected",
                         "Intune policy source details", "Detailed Policy Read", "Appendix"):
            self.assertNotIn(internal, text)
        self.assertIn("No device compliance policies were found.", text)
        for bad in (dict(payload, verifiedTenantId=operator),
                    dict(payload, responses={**responses, "/users": {"value": []}}),
                    dict(payload, responses={**responses,
                        CONFIG + "/00000000-0000-0000-0000-000000000099/assignments": {"value": []}}),
                    dict(payload, verifiedOperatorId="00000000-0000-0000-0000-000000000000")):
            with self.subTest(bad=list(bad.keys())), self.assertRaises(IntuneValidationError):
                validate_live_intune_collection(paths, bad, tenant_id=UUID(tenant))

    def test_normal_mixed_entra_intune_export_preserves_both_sections(self):
        from entra_api import prepare_mixed_intune_export
        tenant = "00000000-0000-0000-0000-000000000001"
        operator = "00000000-0000-0000-0000-000000000002"
        selected = ["domains", "intune:device-compliance"]
        snapshot = json.dumps({"tenant": tenant, "captured": STAMP.isoformat(), "rows": [
            {"category": "domains", "result": {"status": "empty", "message": "No domains returned."}}]})
        collected = json.dumps({"verifiedTenantId": tenant, "verifiedOperatorId": operator,
                                "capturedAt": STAMP.isoformat(), "responses": {COMPLIANCE: {"value": []}}})
        args, exchange, defender, purview, intune = prepare_mixed_intune_export(
            "Synthetic Mixed", "Synthetic Client", json.dumps(selected), snapshot, None, collected)
        self.assertIsNone(exchange)
        self.assertIsNone(defender)
        self.assertIsNone(purview)
        self.assertEqual(len(args[4]), 1)
        self.assertEqual(intune.sources[0].status, "empty")
        section = build_intune_section(intune.sources, verified_snapshot=intune)
        document = Document(BytesIO(build_m365_report(*args[:3], [section], args[5])))
        self.assertTrue(any("Device Compliance" in p.text for p in document.paragraphs))

    def test_reference_style_inventories_and_policy_detail_statuses(self):
        long_name = "Synthetic Windows Configuration " + "Long Policy Name " * 8
        responses = {
            CONFIG: {"value": [dict(policy("windows10GeneralConfiguration", "a100"),
                                    displayName=long_name, lastModifiedDateTime="2026-12-04T08:30:00Z",
                                    passwordRequired=False, passwordMinimumLength=None),
                               policy("windows10CustomConfiguration", "a200"),
                               policy("unmappedConfiguration", "a300")]},
            CONFIG + "/a100/assignments": {"status": "permission_denied"},
            COMPLIANCE: {"value": [policy("androidCompliancePolicy", "b100"),
                                     policy("windows10CompliancePolicy", "b200")]},
            ANDROID: {"value": [dict(policy("androidManagedAppProtection", "c100"),
                                    pinRequired=False, saveAsBlocked=True)]},
            IOS: {"value": []},
        }
        sources = collect_mocked_intune(tuple(CATEGORIES), responses, captured_at=STAMP)
        output = build_m365_report("Synthetic Intune", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_intune_section(sources)])
        document = Document(BytesIO(output))
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        cells = "\n".join(cell.text for table in document.tables for row in table.rows for cell in row.cells)
        self.assertIn("3.1.1 " + long_name, headings)
        self.assertIn("3.1.2 Synthetic Policy", headings)
        self.assertIn("3.2.2 Synthetic Policy", headings)
        self.assertIn("3.3.1 Synthetic Policy", headings)
        self.assertNotIn("Scope Tag", cells)
        self.assertNotIn("Scope tags", cells)
        shown = "\n".join(headings) + "\n" + cells + "\n" + "\n".join(p.text for p in document.paragraphs)
        for value in ("Policy Name", "2026-12-04 08:30 UTC", "Require device password", "Not set",
                      "OMA-URI Settings", "Apps", "Android"):
            self.assertIn(value, shown, value)
        # Appendix A was removed on 2026-12-16 (owner decision): collection statuses and unsupported records are not printed.
        for internal in ("Not collected", "Permission denied", "Unsupported Intune policy records", "Appendix"):
            self.assertNotIn(internal, shown, internal)
        self.assertFalse(any("Corporate-owned" in heading or "BYOD" in heading for heading in headings))

    def test_denied_detail_read_preserves_partial_policy_coverage(self):
        source, = collect_mocked_intune(("intune:device-compliance",), {
            COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy"),
                                       __detailStatus="permission_denied", bitLockerEnabled=False)]},
        }, captured_at=STAMP)
        self.assertEqual(source.status, "partial")
        self.assertIn("1 detailed policy read(s) were unavailable", source.limitation)
        self.assertIs(source.records[0]["bitLockerEnabled"], False)
        report = Document(BytesIO(build_m365_report("Synthetic Intune", "Synthetic Client",
            "00000000-0000-0000-0000-000000000001", [build_intune_section((source,))])))
        text = "\n".join(cell.text for table in report.tables for row in table.rows for cell in row.cells)
        self.assertIn("Not available", text)
        self.assertIn("False", text)
        # Appendix A was removed on 2026-12-16 (owner decision): the detailed-read status stays on the validated record.
        self.assertEqual(source.records[0]["detailStatus"], "permission_denied")
        self.assertFalse([t for t in report.tables if t.rows[0].cells[1].text == "Source Policy Type"])

    def test_repeated_policy_identity_rejected(self):
        with self.assertRaises(IntuneValidationError):
            collect_mocked_intune(("intune:device-compliance",), {
                COMPLIANCE: {"value": [policy("windows10CompliancePolicy"),
                                       policy("windows10CompliancePolicy")]},
            }, captured_at=STAMP)


GROUP_A = "00000000-0000-0000-0000-0000000000a1"
GROUP_B = "00000000-0000-0000-0000-0000000000b2"
ANDROID_MAM = dict(policy("androidManagedAppProtection", "c100"), displayName="Synthetic Android MAM",
                   lastModifiedDateTime="2026-12-01T10:00:00Z", isAssigned=True, deployedAppCount=4,
                   dataBackupBlocked=True, allowedOutboundDataTransferDestinations="managedApps",
                   allowedInboundDataTransferSources="allApps", saveAsBlocked=False,
                   allowedDataStorageLocations=["oneDriveForBusiness", "sharePoint"],
                   allowedOutboundClipboardSharingLevel="managedAppsWithPasteIn", screenCaptureBlocked=True,
                   contactSyncBlocked=False, printBlocked=True, encryptAppData=True,
                   managedBrowser="microsoftEdge", pinRequired=True, pinCharacterSet="numeric",
                   simplePinBlocked=True, minimumPinLength=6, fingerprintBlocked=False,
                   periodBeforePinReset="P90D", periodOnlineBeforeAccessCheck="PT30M",
                   periodOfflineBeforeAccessCheck="PT12H", maximumPinRetries=5,
                   periodOfflineBeforeWipeIsEnforced="P90D", minimumRequiredOsVersion="12.0",
                   minimumWarningAppVersion=None, deviceComplianceRequired=True)
IOS_MAM = dict(policy("iosManagedAppProtection", "c200"), displayName="Synthetic iOS MAM", isAssigned=False,
               deployedAppCount=0, appDataEncryptionType="whenDeviceLocked", faceIdBlocked=True,
               allowedDataStorageLocations=[], pinRequired=False, minimumRequiredSdkVersion="futureValue",
               allowedOutboundClipboardSharingLevel="unknownFutureValue")


def all_text(document):
    return "\n".join([p.text for p in document.paragraphs] +
                     [cell.text for table in document.tables for row in table.rows for cell in row.cells])


def table_with_header(document, first_header):
    return [table for table in document.tables if table.rows[0].cells[0].text == first_header]


def internal_record(sources):
    """The internal collection record (statuses, limitations and coverage notes); since Appendix A was removed on
    2026-12-16 (owner decision) it is not printed in the document."""
    section = build_intune_section(sources)
    return "\n".join([section.source.name, section.source.description] +
                     [result["message"] for category in section.categories for _, result in category.results])


def summary_tables(blocks):
    """App protection policy summary rows from report blocks."""
    from m365_final_config_agents import ReportTable
    return [[list(row) for row in block.rows] for block in blocks
            if isinstance(block, ReportTable) and tuple(block.headers) == ("Platform", "Number of Policies")]


def setting_label_of(key):
    from intune_config import setting_label
    return setting_label(key)


class IntuneDocumentQualityTests(unittest.TestCase):
    def render(self, responses, selected=tuple(CATEGORIES)):
        sources = collect_mocked_intune(tuple(selected), responses, captured_at=STAMP)
        output = build_m365_report("Synthetic Intune", "Synthetic Client",
                                   "00000000-0000-0000-0000-000000000001", [build_intune_section(sources)])
        return sources, output, Document(BytesIO(output))

    def test_app_protection_android_and_ios_policy_details(self):
        sources, _, document = self.render({ANDROID: {"value": [ANDROID_MAM]}, IOS: {"value": [IOS_MAM]}},
                                           ("intune:app-protection",))
        self.assertEqual([source.status for source in sources], ["captured", "captured"])
        self.assertEqual(sources[0].records[0]["allowedDataStorageLocations"], ["oneDriveForBusiness", "sharePoint"])
        headings = [p.text for p in document.paragraphs if p.style.name.startswith("Heading")]
        self.assertIn("3.1.1 Synthetic Android MAM", headings)
        self.assertIn("3.1.2 Synthetic iOS MAM", headings)
        for title in ("Basics", "Apps", "Data Protection", "Access Requirements",
                      "Conditional Launch", "Assignments"):
            self.assertEqual(headings.count(title), 2, title)
        self.assertNotIn("Policy Information", headings)
        inventory = table_with_header(document, "Policy Name")[0]
        self.assertEqual([cell.text for cell in inventory.rows[0].cells],
                         ["Policy Name", "Assigned", "Last Modified", "Platform", "Apps"])
        self.assertEqual([cell.text for cell in inventory.rows[1].cells],
                         ["Synthetic Android MAM", "True", "2026-12-01 10:00 UTC", "Android", "4"])
        self.assertEqual([cell.text for cell in inventory.rows[2].cells][:2], ["Synthetic iOS MAM", "False"])
        settings = {}
        for table in (table_with_header(document, "Setting Name") + table_with_header(document, "Configuration")
                      + table_with_header(document, "Setting")):
            for row in table.rows[1:]:
                settings.setdefault(row.cells[0].text, []).append(row.cells[1].text)
        expected = {"Send organization data to other apps": "Managed apps", "Receive data from other apps": "All apps",
                    "Allowed data storage locations": "OneDrive for Business, SharePoint",
                    "Restrict cut, copy and paste between apps": "Managed apps with paste in",
                    "PIN character set": "Numeric", "PIN reset period": "90 days",
                    "Recheck access requirements when online after": "30 minutes",
                    "Recheck access requirements when offline after": "12 hours",
                    "Wipe app data when offline for": "90 days", "Maximum PIN attempts": "5",
                    "Block Save As": "False", "Managed browser": "Microsoft Edge",
                    "Number of targeted apps": "4",
                    "Minimum app version (warning)": "Not set", "Require compliant device": "True"}
        for label, value in expected.items():
            self.assertEqual(settings[label][0], value, label)
        # iOS: documented empty list, False, readable enum and unrecognized enum text kept verbatim.
        self.assertEqual(settings["Allowed data storage locations"][1], "None")
        self.assertEqual(settings["App data encryption"], ["When device is locked"])
        self.assertEqual(settings["Restrict cut, copy and paste between apps"][1], "unknownFutureValue")
        self.assertEqual(settings["Number of targeted apps"][1], "0")
        self.assertEqual(settings["Block Face ID instead of PIN"], ["True"])
        self.assertEqual(settings["Custom browser package ID"], ["Not available"])  # Android-only field
        self.assertNotIn("Minimum required SDK version", [k for k in settings if settings[k] == ["Not available"]])
        self.assertEqual(settings["Targeted apps"], ["Not available", "Not available"])
        self.assertNotIn("Device targeting", settings)  # Documented only in beta: no permanently empty row.
        self.assertNotIn("Actions for each condition", settings)

    def test_app_protection_rejects_undocumented_list_shapes(self):
        for bad in ([{"nested": "object"}], "oneDriveForBusiness", ["x"] * 21):
            with self.subTest(bad=bad), self.assertRaises(IntuneValidationError):
                collect_mocked_intune(("intune:app-protection",), {
                    ANDROID: {"value": [dict(ANDROID_MAM, allowedDataStorageLocations=bad)]}, IOS: {"value": []}},
                    captured_at=STAMP)

    def test_app_protection_empty_partial_and_denied_sources(self):
        _, _, document = self.render({ANDROID: {"value": []}, IOS: {"value": []}}, ("intune:app-protection",))
        text = all_text(document)
        self.assertIn("Platform\nNumber of Policies\nAndroid\n0\niOS/iPadOS\n0", text)
        self.assertNotIn("returned by the synthetic source", text)
        self.assertFalse(any(p.text.startswith("3.1.1") for p in document.paragraphs))
        self.assertNotIn("Synthetic Android MAM", text)
        next_page = ANDROID + "?$skiptoken=next"
        sources, _, document = self.render({
            ANDROID: {"value": [ANDROID_MAM], "@odata.nextLink": BASE + next_page},
            next_page: {"status": "retrieval_failed"}, IOS: {"status": "permission_denied"}},
            ("intune:app-protection",))
        self.assertEqual([source.status for source in sources], ["partial", "permission_denied"])
        source_table, = table_with_header(document, "Platform")
        self.assertEqual([[cell.text for cell in row.cells] for row in source_table.rows[1:]],
                         [["Android", "At least 1"], ["iOS/iPadOS", "Not available"]])
        self.assertIn("This list may be incomplete.", [p.text for p in document.paragraphs])
        self.assertIn("3.1.1 Synthetic Android MAM", [p.text for p in document.paragraphs])

    def test_unmapped_policy_type_is_listed_with_metadata_not_printed(self):
        sources, _, document = self.render({CONFIG: {"value": [
            dict(policy("windows10GeneralConfiguration"), displayName="Supported Windows Profile"),
            dict(policy("macOSGeneralDeviceConfiguration", "a200"), displayName="Synthetic macOS Restrictions",
                 lastModifiedDateTime="2026-12-02T00:00:00Z", passcodeRequired=True)]}},
            ("intune:device-configuration",))
        self.assertEqual(sources[0].status, "partial")
        self.assertEqual(len(sources[0].unsupported_records), 1)
        self.assertNotIn("passcodeRequired", sources[0].records[1])  # Settings of an unmapped type are not kept.
        paragraphs = [p.text for p in document.paragraphs]
        inventory = table_with_header(document, "Policy Name")[0]
        self.assertEqual([[cell.text for cell in row.cells] for row in inventory.rows[1:]],
                         [["Supported Windows Profile", "Windows", "Windows general configuration", "Not available"],
                          ["Synthetic macOS Restrictions", "Not available", "Other policy type",
                           "2026-12-02 00:00 UTC"]])
        self.assertIn("3.1.2 Synthetic macOS Restrictions", paragraphs)
        self.assertFalse(any("not mapped" in p or "Appendix" in p for p in paragraphs))
        self.assertIn("Settings\nNot available for this policy type", all_text(document))
        # Appendix A was removed on 2026-12-16 (owner decision): the unsupported record stays in the internal record and is
        # not printed.
        self.assertEqual(sources[0].unsupported_records[0]["type"], "#microsoft.graph.macOSGeneralDeviceConfiguration")
        self.assertIn("Other policy subtypes: 1", internal_record(sources))
        self.assertEqual(table_with_header(document, "Category"), [])
        self.assertNotIn("Unsupported Intune policy records", all_text(document))
        self.assertNotIn("Other policy subtypes", all_text(document))

    def test_scope_tags_stay_not_collected_without_documented_source_field(self):
        sources, _, document = self.render({COMPLIANCE: {"value": [
            dict(policy("windows10CompliancePolicy"), roleScopeTagIds=["0"])]}}, ("intune:device-compliance",))
        self.assertNotIn("roleScopeTagIds", sources[0].records[0])
        inventory = table_with_header(document, "Policy Name")[0]
        self.assertEqual([cell.text for cell in inventory.rows[0].cells],
                         ["Policy Name", "Platform / OS", "Policy Type", "Last Modified"])
        text = all_text(document)
        self.assertNotIn("Default", text)
        self.assertNotIn("Scope tags\n", text)
        # Appendix A was removed on 2026-12-16 (owner decision): the scope-tag limitation stays in the internal source.
        self.assertIn("do not document a scope-tag property", internal_record(sources))
        self.assertNotIn("do not document a scope-tag property", text)
        self.assertNotIn("documented only in beta", text)

    def test_assignment_targets_use_readable_labels_and_keep_ids_in_appendix(self):
        root = CONFIG + "/a100/assignments"
        sources, _, document = self.render({
            CONFIG: {"value": [policy("windows10GeneralConfiguration")]},
            root: {"value": [
                {"target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget", "groupId": GROUP_A}},
                {"target": {"@odata.type": "#microsoft.graph.exclusionGroupAssignmentTarget", "groupId": GROUP_B}},
                {"target": {"@odata.type": "#microsoft.graph.allDevicesAssignmentTarget"}},
                {"@odata.type": "#microsoft.graph.deviceConfigurationAssignment",
                 "target": {"@odata.type": "#microsoft.graph.allLicensedUsersAssignmentTarget"}}]}},
            ("intune:device-configuration",))
        targets = sources[0].records[0]["assignments"]["targets"]
        self.assertEqual([target["assignmentType"] for target in targets],
                         ["Not returned", "Not returned", "Not returned", "deviceConfigurationAssignment"])
        assignments, = table_with_header(document, "Assignment Target")
        rows = [[cell.text for cell in row.cells] for row in assignments.rows]
        self.assertEqual(rows, [["Assignment Target", "Group"],
                                ["Included group", "Group name unavailable"],
                                ["Excluded group", "Group name unavailable"],
                                ["All devices", "Not applicable"],
                                ["All licensed users", "Not applicable"]])
        # Appendix A was removed on 2026-12-16 (owner decision): group object IDs stay on the validated record and are never printed.
        self.assertEqual([target.get("groupId") for target in targets[:2]], [GROUP_A, GROUP_B])
        self.assertFalse([table for table in document.tables if len(table.columns) > 2
                          and table.rows[0].cells[2].text == "Group Object ID"])
        self.assertNotIn(GROUP_A, all_text(document))
        self.assertNotIn(GROUP_B, all_text(document))

    def test_long_names_multi_page_tables_numbering_and_pagination_flags(self):
        long_name = "Synthetic Compliance " + "Very Long Policy Name " * 10
        policies = [dict(policy("windows10CompliancePolicy", f"b{index:03d}"),
                         displayName=long_name if index == 0 else f"Synthetic Compliance {index:02d}")
                    for index in range(40)]
        _, output, document = self.render({COMPLIANCE: {"value": policies}}, ("intune:device-compliance",))
        with ZipFile(BytesIO(output)) as package:
            self.assertIsNone(package.testzip())
        headings = [p.text for p in document.paragraphs if p.style.name == "Heading 3"]
        self.assertEqual(headings[0], "3.1.1 " + long_name)
        self.assertEqual(headings[-1], "3.1.40 Synthetic Compliance 39")
        captions = [p.text for p in document.paragraphs if p.style.name == "Caption"]
        self.assertEqual([int(c.split(".")[0].removeprefix("Table ")) for c in captions],
                         list(range(1, len(captions) + 1)))
        inventory = table_with_header(document, "Policy Name")[0]
        self.assertEqual(len(inventory.rows), 41)
        first_row = inventory.rows[0]._tr
        self.assertTrue(first_row.xpath("./w:trPr/w:tblHeader"))
        self.assertTrue(all(row._tr.xpath("./w:trPr/w:cantSplit") for row in inventory.rows))
        toc = [p for p in document.paragraphs if p.style.name.lower().startswith("toc")]
        self.assertTrue(all(p._p.xpath(".//w:hyperlink") for p in toc))
        self.assertTrue(any("3.1.40 Synthetic Compliance 39" in p.text for p in toc))

    def test_readable_values_and_neutral_wording(self):
        _, _, document = self.render({COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy"),
            passwordRequiredType="deviceDefault", passwordRequired=False, passwordMinimumLength=None)]}},
            ("intune:device-compliance",))
        text = all_text(document)
        self.assertIn("Required password type\nDevice default", text)
        self.assertNotIn("deviceDefault", text.replace("windows10CompliancePolicy", ""))
        self.assertIn("Require device password\nFalse", text)
        self.assertIn("Minimum password length\nNot set", text)
        self.assertNotIn("Delegated Microsoft Graph v1.0 policy collection.", text)
        self.assertNotIn("Corporate-owned", text)
        self.assertIn("This document describes the final configuration of Synthetic Intune for Synthetic Client.", text)

    def test_live_category_introductions_are_descriptive(self):
        from m365_final_config_agents import report_blocks
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        sources = collect_mocked_intune(("intune:device-compliance",),
                                        {COMPLIANCE: {"value": [policy("windows10CompliancePolicy")]}},
                                        captured_at=STAMP)
        from intune_config import IntuneSnapshot
        snapshot = IntuneSnapshot(tenant, UUID("00000000-0000-0000-0000-000000000002"), sources)
        blocks = report_blocks("Fixture", "Synthetic", str(tenant), [build_intune_section(sources,
                                                                                          verified_snapshot=snapshot)])
        text = "\n".join(getattr(block, "value", "") for block in blocks)
        self.assertIn("The following table lists the device compliance policies.", text)
        self.assertNotIn("This section documents the Microsoft Intune policies returned", text)
        self.assertNotIn("Collection scope, source limitations and technical identifiers", text)
        self.assertIn("Below are the Microsoft Intune configurations for Synthetic.", text)
        # Appendix A was removed on 2026-12-16 (owner decision): the source name is internal only.
        self.assertNotIn("Delegated Microsoft Graph v1.0", text)
        empty = collect_mocked_intune(("intune:app-protection",), {ANDROID: {"value": []}, IOS: {"value": []}},
                                      captured_at=STAMP)
        empty_snapshot = IntuneSnapshot(tenant, UUID("00000000-0000-0000-0000-000000000002"), empty)
        blocks = report_blocks("Fixture", "Synthetic", str(tenant),
                               [build_intune_section(empty, verified_snapshot=empty_snapshot)])
        text = "\n".join(getattr(block, "value", "") for block in blocks)
        self.assertNotIn("app protection policies were returned", text)
        self.assertNotIn("The following table lists the Android and iOS app protection policies.", text)
        self.assertEqual(summary_tables(blocks), [[["Android", "0"], ["iOS/iPadOS", "0"]]])


G1 = "11111111-1111-4111-8111-111111111111"
G2 = "22222222-2222-4222-8222-222222222222"
OMA_PREFIX = "#microsoft.graph.omaSetting"
SECRETS = ("synthetic-secret-value", "PayloadSentinel", "-----BEGIN SYNTHETIC", "MASKEDSENTINEL")


def oma(kind, name, uri, *value, description=None):
    item = {"@odata.type": OMA_PREFIX + kind, "displayName": name, "omaUri": uri}
    if value:
        item["value"] = value[0]
    if description is not None:
        item["description"] = description
    return item


def rows_of(table):
    return [[cell.text for cell in row.cells] for row in table.rows]


def package_text(output):
    with ZipFile(BytesIO(output)) as package:
        return "\n".join(package.read(name).decode("utf-8", "ignore") for name in package.namelist()
                         if name.endswith(".xml"))


class IntuneReferenceAlignmentTests(unittest.TestCase):
    """Phase 5 reference alignment: synthetic fixtures only, no network or tenant access."""

    render = IntuneDocumentQualityTests.render

    def test_oma_types_false_zero_and_redaction(self):
        settings = [
            oma("String", "Allowed sign-in domain", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Domain",
                "synthetic.example", description="Synthetic description"),
            oma("Integer", "Offline days", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Days", 0),
            oma("Boolean", "Allow feature", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Allow", False),
            oma("FloatingPoint", "Ratio", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Ratio", 1.5),
            oma("DateTime", "Start", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Start", "2026-12-01T10:00:00Z"),
            oma("StringXml", "Edge policy XML", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Xml", "PayloadSentinel"),
            oma("Base64", "Tag payload", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Tag", "PayloadSentinel"),
            oma("String", "Wi-Fi password", "./Device/Vendor/MSFT/Synthetic/Key", "synthetic-secret-value"),
            oma("String", "Masked", "./Device/Vendor/MSFT/Synthetic/Masked", "********"),
            oma("String", "Long", "./Device/Vendor/MSFT/Synthetic/Long", "MASKEDSENTINEL" + "x" * 1100),
            oma("String", "Certificate", "./Device/Vendor/MSFT/Synthetic/Pem", "-----BEGIN SYNTHETIC-----"),
            oma("Integer", "Wrong shape", "./Device/Vendor/MSFT/Synthetic/Shape", "5"),
            oma("String", "Null value", "./Device/Vendor/MSFT/Synthetic/Null", None),
            oma("String", "Withheld upstream", "./Device/Vendor/MSFT/Synthetic/Missing"),
        ]
        sources, output, document = self.render({CONFIG: {"value": [dict(
            policy("windows10CustomConfiguration"), displayName="[Test] Synthetic OMA", omaSettings=settings)]}},
            ("intune:device-configuration",))
        statuses = [row["status"] for row in sources[0].records[0]["omaSettings"]]
        self.assertEqual(statuses, ["returned", "returned", "returned", "returned", "returned", "payload", "payload",
                                    "sensitive", "protected", "long", "sensitive", "invalid", "null",
                                    "not_returned"])
        self.assertIs(sources[0].records[0]["omaSettings"][2]["value"], False)
        self.assertEqual(sources[0].records[0]["omaSettings"][1]["value"], 0)
        table, = [t for t in document.tables if t.rows[0].cells[0].text == "Setting Name"
                  and t.rows[0].cells[1].text == "OMA-URI"]
        rows = rows_of(table)
        self.assertEqual(rows[0], ["Setting Name", "OMA-URI", "Data Type", "Configured Value"])
        self.assertEqual(rows[1], ["Allowed sign-in domain\nSynthetic description",
                                   "./Device/Vendor/MSFT/Policy/Config/Synthetic/Domain", "String",
                                   "synthetic.example"])
        self.assertEqual([row[3] for row in rows[2:6]], ["0", "False", "1.5", "2026-12-01 10:00 UTC"])
        self.assertEqual([row[2] for row in rows[6:8]], ["XML", "Base64"])
        self.assertEqual([row[3] for row in rows[6:]], [
            "File content not shown", "File content not shown",
            "Not displayed: potentially sensitive value", "Protected value",
            "Not displayed: value exceeds 1,024 characters", "Not displayed: potentially sensitive value",
            "Not displayed: unrecognized value", "Not set", "Not available"])
        self.assertIn("OMA-URI value(s) are not displayed", sources[0].limitation)
        raw = package_text(output)
        for secret in SECRETS:
            self.assertNotIn(secret, raw)

    def test_shared_safety_rules(self):
        from intune_config import text_safety
        self.assertEqual(text_safety("plain"), "returned")
        self.assertEqual(text_safety(""), "returned")
        self.assertEqual(text_safety("***"), "protected")
        self.assertEqual(text_safety("x" * 1025), "long")
        self.assertEqual(text_safety("value", "./Vendor/MSFT/WiFi/Profile/Synthetic/WlanXml"), "sensitive")
        self.assertEqual(text_safety("Server=x;Password=y"), "sensitive")
        self.assertEqual(text_safety("eyJabcdefghijkl.abcdefghijklmn"), "sensitive")
        self.assertEqual(text_safety("a\x00b"), "invalid")
        self.assertEqual(text_safety(5), "invalid")

    def test_windows_general_lists_redact_sensitive_text(self):
        from intune_config import _general_settings
        source, = collect_mocked_intune(("intune:device-configuration",), {CONFIG: {"value": [dict(
            policy("windows10GeneralConfiguration"), edgeHomepageUrls={"redacted": "sensitive"},
            defenderProcessesToExclude=["synthetic.exe", "other.exe"],
            enterpriseCloudPrintDiscoveryEndPoint={"redacted": "long"},
            edgeFirstRunUrl="Password=synthetic-secret-value")]}}, captured_at=STAMP)
        record = source.records[0]
        self.assertEqual(record["enterpriseCloudPrintDiscoveryEndPoint"], {"redacted": "long"})
        self.assertEqual(record["edgeHomepageUrls"], {"redacted": "sensitive"})
        configured = dict(_general_settings(record)[0])
        self.assertEqual(configured["Microsoft Defender: Processes to exclude"], "synthetic.exe\nother.exe")
        self.assertNotIn("synthetic-secret-value", "".join(configured.values()))
        self.assertEqual(configured["Microsoft Edge: First run URL"], "Not displayed: potentially sensitive value")
        self.assertEqual(configured["Microsoft Edge: Homepage URLs"], "Not displayed: potentially sensitive value")
        with self.assertRaises(IntuneValidationError):
            collect_mocked_intune(("intune:device-configuration",), {CONFIG: {"value": [dict(
                policy("windows10GeneralConfiguration"), edgeHomepageUrls=[{"redacted": "plaintext"}])]}},
                captured_at=STAMP)

    def test_descriptions_null_empty_whitespace_missing_and_text(self):
        from intune_config import _description
        cases = [({"description": None}, "No Description"), ({"description": ""}, "No Description"),
                 ({"description": "   "}, "No Description"), ({}, "Not available"),
                 ({"description": "Synthetic text"}, "Synthetic text")]
        for record, expected in cases:
            with self.subTest(record=record):
                self.assertEqual(_description(record), expected)
        _, _, document = self.render({COMPLIANCE: {"value": [
            dict(policy("windows10CompliancePolicy", "b100"), displayName="One", description="  "),
            dict(policy("windows10CompliancePolicy", "b200"), displayName="Two")]}},
            ("intune:device-compliance",))
        values = [row.cells[1].text for table in table_with_header(document, "Configuration")
                  for row in table.rows if row.cells[0].text == "Description"]
        self.assertEqual(values, ["No Description", "Not available"])

    def test_group_names_resolved_failed_and_unavailable(self):
        root = CONFIG + "/a100/assignments"
        responses = {
            CONFIG: {"value": [policy("windows10GeneralConfiguration")]},
            root: {"value": [
                {"target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget", "groupId": G1}},
                {"target": {"@odata.type": "#microsoft.graph.exclusionGroupAssignmentTarget", "groupId": G1}},
                {"target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget", "groupId": G2}},
                {"target": {"@odata.type": "#microsoft.graph.allLicensedUsersAssignmentTarget"}}]},
            f"/groups/{G1}": {"id": G1, "displayName": "Synthetic Pilot Devices"},
            f"/groups/{G2}": {"status": "permission_denied"},
        }
        sources, output, document = self.render(responses, ("intune:device-configuration",))
        targets = sources[0].records[0]["assignments"]["targets"]
        self.assertEqual([t.get("groupNameStatus") for t in targets], ["resolved", "resolved", "permission_denied", None])
        assignments, = table_with_header(document, "Assignment Target")
        self.assertEqual(rows_of(assignments)[1:], [
            ["Included group", "Synthetic Pilot Devices"],
            ["Excluded group", "Synthetic Pilot Devices"],
            ["Included group", "Group name unavailable"],
            ["All licensed users", "Not applicable"]])
        # Appendix A was removed on 2026-12-16 (owner decision): group IDs and name-resolution statuses stay on the
        # validated record and are never printed.
        self.assertFalse([t for t in document.tables if len(t.columns) > 2 and t.rows[0].cells[2].text == "Group Object ID"])
        self.assertFalse(G1 in all_text(document) or G2 in all_text(document))
        for status, label in (("retrieval_failed", "Retrieval failed"), ("not_authorized", "Group read scope not in token")):
            with self.subTest(status=status):
                sources, _, document = self.render(dict(responses, **{f"/groups/{G2}": {"status": status}}),
                                                   ("intune:device-configuration",))
                self.assertEqual(sources[0].records[0]["assignments"]["targets"][2]["groupNameStatus"], status)
                self.assertNotIn(label, all_text(document))
                self.assertIn("Group name unavailable", all_text(document))
        for bad in ({"id": G2, "displayName": "x", "mail": "x"}, {"id": G1, "displayName": "Wrong id"},
                    {"status": "captured"}):
            with self.subTest(bad=bad), self.assertRaises(IntuneValidationError):
                collect_mocked_intune(("intune:device-configuration",), dict(responses, **{f"/groups/{G2}": bad}),
                                      captured_at=STAMP)
        blank, = collect_mocked_intune(("intune:device-configuration",),
                                       dict(responses, **{f"/groups/{G2}": {"id": G2, "displayName": " "}}),
                                       captured_at=STAMP)
        self.assertEqual(blank.records[0]["assignments"]["targets"][2]["groupNameStatus"], "retrieval_failed")

    def test_compliance_actions_captured_empty_denied(self):
        rules = COMPLIANCE + "/b100/scheduledActionsForRule"
        configs = rules + "/r1/scheduledActionConfigurations"
        nil = "00000000-0000-0000-0000-000000000000"
        responses = {
            COMPLIANCE: {"value": [policy("windows10CompliancePolicy", "b100")]},
            rules: {"value": [{"id": "r1", "ruleName": "PasswordRequired"}]},
            configs: {"value": [
                {"actionType": "block", "gracePeriodHours": 0, "notificationTemplateId": nil,
                 "notificationMessageCCList": []},
                {"actionType": "notification", "gracePeriodHours": 72, "notificationTemplateId": G1,
                 "notificationMessageCCList": [G2]},
                {"actionType": "retire", "gracePeriodHours": 720}]},
        }
        sources, _, document = self.render(responses, ("intune:device-compliance",))
        self.assertEqual(sources[0].records[0]["complianceActions"]["status"], "captured")
        actions, = table_with_header(document, "Action")
        self.assertEqual(rows_of(actions)[1:], [
            ["Block the device in Microsoft Entra ID", "0 hours", "None", "None"],
            ["Send notification", "72 hours (3 days)", "Configured", "1 group"],
            ["Retire the device", "720 hours (30 days)", "Not available", "Not available"]])
        # Appendix A was removed on 2026-12-16 (owner decision): the source action values and identifiers stay on the
        # validated record and are never printed.
        self.assertEqual([(action["actionType"], action.get("notificationTemplateId"))
                          for action in sources[0].records[0]["complianceActions"]["actions"]],
                         [("block", nil), ("notification", G1), ("retire", None)])
        self.assertFalse([t for t in document.tables if t.rows[0].cells[-1].text == "Additional Recipient Groups"])
        self.assertFalse(G1 in all_text(document) or G2 in all_text(document) or nil in all_text(document))
        for state, rule_response, expected in (
                ("empty", {"value": []}, "None"), ("permission_denied", {"status": "permission_denied"},
                                                   "Not available")):
            with self.subTest(state=state):
                sources, _, document = self.render(dict(responses, **{rules: rule_response}),
                                                   ("intune:device-compliance",))
                self.assertEqual(sources[0].records[0]["complianceActions"]["status"], state)
                self.assertEqual(table_with_header(document, "Action"), [])
                status = [rows_of(t) for t in table_with_header(document, "Configuration")
                          if t.rows[1].cells[0].text == "Actions for noncompliance"]
                self.assertEqual(status, [[["Configuration", "Value"], ["Actions for noncompliance", expected]]])
        partial = dict(responses)
        del partial[configs]
        source, = collect_mocked_intune(("intune:device-compliance",), partial, captured_at=STAMP)
        self.assertEqual(source.records[0]["complianceActions"]["status"], "partial")
        with self.assertRaises(IntuneValidationError):
            collect_mocked_intune(("intune:device-compliance",), dict(responses, **{configs: {"value": [
                {"actionType": "block", "gracePeriodHours": "72"}]}}), captured_at=STAMP)

    def test_android_and_ios_mam_with_multiple_apps_and_conditional_launch(self):
        android_id, ios_id = "T_" + G1, "T_" + G2
        android = dict(ANDROID_MAM, id=android_id, displayName="Synthetic Android MAM", deployedAppCount=3)
        ios = dict(IOS_MAM, id=ios_id, displayName="Synthetic iOS MAM", deployedAppCount=2, isAssigned=True)
        android_apps = ANDROID + f"/{android_id}/apps"
        long_package = "com.synthetic." + "long" * 50
        responses = {
            ANDROID: {"value": [android]}, IOS: {"value": [ios]},
            android_apps: {"value": [
                {"mobileAppIdentifier": {"@odata.type": "#microsoft.graph.androidMobileAppIdentifier",
                                         "packageId": "com.microsoft.office.outlook"}},
                {"mobileAppIdentifier": {"@odata.type": "#microsoft.graph.androidMobileAppIdentifier",
                                         "packageId": long_package}}],
                "@odata.nextLink": BASE + android_apps + "?$skiptoken=2"},
            android_apps + "?$skiptoken=2": {"value": [
                {"mobileAppIdentifier": {"@odata.type": "#microsoft.graph.futureIdentifier", "x": "y"}}]},
            IOS + f"/{ios_id}/apps": {"value": [
                {"mobileAppIdentifier": {"@odata.type": "#microsoft.graph.iosMobileAppIdentifier",
                                         "bundleId": "com.microsoft.Office.Outlook"}},
                {"mobileAppIdentifier": {"@odata.type": "#microsoft.graph.iosMobileAppIdentifier",
                                         "bundleId": "com.microsoft.skydrive"}}]},
        }
        sources, _, document = self.render(responses, ("intune:app-protection",))
        self.assertEqual([s.records[0]["apps"]["status"] for s in sources], ["captured", "captured"])
        apps = table_with_header(document, "App Identifier")
        self.assertEqual([rows_of(t)[1:] for t in apps], [
            [["com.microsoft.office.outlook", "Package ID"], [long_package, "Package ID"],
             ["Not available", "Not available"]],
            [["com.microsoft.Office.Outlook", "Bundle ID"], ["com.microsoft.skydrive", "Bundle ID"]]])
        inventory = table_with_header(document, "Policy Name")[0]
        self.assertEqual([row[:2] + row[3:] for row in rows_of(inventory)[1:]],
                         [["Synthetic Android MAM", "True", "Android", "3"], ["Synthetic iOS MAM", "True", "iOS", "2"]])
        launch = table_with_header(document, "Setting")
        self.assertEqual(rows_of(launch[0])[0], ["Setting", "Value", "Action"])
        actions = {row[0]: row[2] for row in rows_of(launch[0])[1:]}
        self.assertIn("Not available", actions.values())
        # Only actions that the v1.0 property descriptions document; the selected remediation action is beta only.
        self.assertLessEqual(set(actions.values()), {"Block access", "Warn", "Wipe data", "Block access or wipe data",
                                                     "Not applicable", "Not available"})
        self.assertEqual((actions["Maximum PIN attempts"], actions["Require compliant device"]),
                         ("Block access or wipe data", "Not available"))
        cells = [cell.text for table in document.tables for row in table.rows for cell in row.cells]
        self.assertFalse(any("Scope tag" in cell or "Scope Tag" in cell for cell in cells))
        failed = dict(responses)
        del failed[android_apps + "?$skiptoken=2"]
        sources = collect_mocked_intune(("intune:app-protection",), failed, captured_at=STAMP)
        self.assertEqual(sources[0].records[0]["apps"]["status"], "partial")
        denied = dict(responses, **{android_apps: {"status": "permission_denied"}})
        sources = collect_mocked_intune(("intune:app-protection",), denied, captured_at=STAMP)
        self.assertEqual(sources[0].records[0]["apps"], {"status": "permission_denied", "apps": []})
        with self.assertRaises(IntuneValidationError):
            collect_mocked_intune(("intune:app-protection",), dict(responses, **{IOS + f"/{ios_id}/apps": {"value": [
                {"mobileAppIdentifier": {"@odata.type": "#microsoft.graph.iosMobileAppIdentifier",
                                         "bundleId": "bad id with spaces"}}]}}), captured_at=STAMP)

    def test_macos_custom_configuration_never_exposes_payload(self):
        sources, output, document = self.render({CONFIG: {"value": [dict(
            policy("macOSCustomConfiguration"), displayName="macOS Synthetic preferences",
            payloadName="com.synthetic.preferences", payloadFileName="synthetic.mobileconfig",
            payload="UGF5bG9hZFNlbnRpbmVs")]}}, ("intune:device-configuration",))
        self.assertEqual(sources[0].status, "captured")
        self.assertNotIn("payload", sources[0].records[0])
        text = all_text(document)
        for value in ("com.synthetic.preferences", "synthetic.mobileconfig", "macOS custom configuration",
                      "Payload content\nFile content not shown"):
            self.assertIn(value, text)
        self.assertNotIn("UGF5bG9hZFNlbnRpbmVs", package_text(output))

    def test_live_path_allowlist_for_child_reads(self):
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        policy_id = G1
        responses = {
            COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy", policy_id))]},
            f"{COMPLIANCE}/{policy_id}/assignments": {"value": [{"target": {
                "@odata.type": "#microsoft.graph.groupAssignmentTarget", "groupId": G2}}]},
            f"{COMPLIANCE}/{policy_id}/scheduledActionsForRule": {"value": [{"id": "r1", "ruleName": None}]},
            f"{COMPLIANCE}/{policy_id}/scheduledActionsForRule/r1/scheduledActionConfigurations": {"value": []},
            f"/groups/{G2}": {"id": G2, "displayName": "Synthetic"},
        }

        def payload(items):
            return {"verifiedTenantId": str(tenant), "verifiedOperatorId": "00000000-0000-0000-0000-000000000002",
                    "capturedAt": "2026-12-13T00:00:00Z", "responses": items}

        snapshot = validate_live_intune_collection(("intune:device-compliance",), payload(responses), tenant_id=tenant)
        record = snapshot.sources[0].records[0]
        self.assertEqual(record["assignments"]["targets"][0]["groupName"], "Synthetic")
        for extra in ({f"/groups/{G1}": {"id": G1, "displayName": "Unreferenced"}},
                      {f"{COMPLIANCE}/{policy_id}/scheduledActionsForRule/r2/scheduledActionConfigurations":
                       {"value": []}},
                      {f"{COMPLIANCE}/{policy_id}/apps": {"value": []}},
                      {f"/groups/{G2}?$select=id,displayName": {"id": G2, "displayName": "x"}},
                      {"/users/" + G2: {"value": []}}):
            with self.subTest(extra=list(extra)), self.assertRaises(IntuneValidationError):
                validate_live_intune_collection(("intune:device-compliance",), payload(dict(responses, **extra)),
                                                tenant_id=tenant)
        app_id = "T_" + G1
        app = {ANDROID: {"value": [dict(ANDROID_MAM, id=app_id)]}, IOS: {"value": []},
               f"{ANDROID}/{app_id}/apps": {"value": []}}
        snapshot = validate_live_intune_collection(("intune:app-protection",), payload(app), tenant_id=tenant)
        self.assertEqual(snapshot.sources[0].records[0]["apps"]["status"], "empty")

    def test_typescript_projection_lists_match_python(self):
        import os
        import re as regex
        from intune_config import WINDOWS_GENERAL, SAFE_VALUE_LENGTH, SENSITIVE_NAME, SENSITIVE_VALUE
        path = os.path.join(os.path.dirname(__file__), "..", "nextjs-frontend", "app", "api", "m365", "intune",
                            "controlled-generate", "collector.ts")
        with open(path, encoding="utf-8") as handle:
            source = handle.read()
        block = regex.search(r"export const WINDOWS_GENERAL_FIELDS = \[(.*?)\] as const;", source, regex.S).group(1)
        self.assertEqual(regex.findall(r'"([A-Za-z0-9]+)"', block), list(WINDOWS_GENERAL))
        self.assertIn(f"const SAFE_VALUE_LENGTH = {SAFE_VALUE_LENGTH};", source)

        def ts_pattern(name):
            body = regex.search(rf"const {name} = new RegExp\((.*?), \"i\"\);", source, regex.S).group(1)
            return "".join(json.loads(part) for part in regex.findall(r'"(?:[^"\\]|\\.)*"', body))

        self.assertEqual(ts_pattern("SENSITIVE_NAME"), SENSITIVE_NAME.pattern)
        self.assertEqual(ts_pattern("SENSITIVE_VALUE"), SENSITIVE_VALUE.pattern)

    def test_live_service_text_has_no_appendix_or_collection_wording(self):
        from m365_final_config_agents import report_blocks
        from intune_config import IntuneSnapshot
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        sources = collect_mocked_intune(tuple(CATEGORIES), {
            CONFIG: {"value": [policy("windows10GeneralConfiguration")]}, COMPLIANCE: {"value": []},
            ANDROID: {"value": []}, IOS: {"value": []}}, captured_at=STAMP)
        snapshot = IntuneSnapshot(tenant, UUID("00000000-0000-0000-0000-000000000002"), sources)
        blocks = report_blocks("Fixture", "Synthetic", str(tenant),
                               [build_intune_section(sources, verified_snapshot=snapshot)])
        values = [getattr(block, "value", "") for block in blocks]
        # Appendix A was removed on 2026-12-16 (owner decision): the whole document is client-facing.
        body = "\n".join(value for value in values if isinstance(value, str))
        for phrase in ("Collection scope", "technical identifiers", "Appendix", "Scope Tag"):
            self.assertNotIn(phrase, body)
        self.assertNotIn("returned for the selected", body)
        self.assertEqual(summary_tables(blocks), [[["Android", "0"], ["iOS/iPadOS", "0"]]])


class IntuneLiveValidationFollowupTests(unittest.TestCase):
    """2026-12-13 live validation follow-up; synthetic fixtures only."""

    render = IntuneDocumentQualityTests.render

    def test_failed_action_collection_is_reported_for_the_whole_collection(self):
        rules = COMPLIANCE + "/b100/scheduledActionsForRule"
        sources, _, document = self.render({
            COMPLIANCE: {"value": [policy("windows10CompliancePolicy", "b100")]},
            COMPLIANCE + "/b100/assignments": {"value": [
                {"target": {"@odata.type": "#microsoft.graph.allDevicesAssignmentTarget"}}]},
            rules: {"status": "retrieval_failed"}}, ("intune:device-compliance",))
        self.assertEqual(sources[0].status, "partial")
        self.assertIn("Noncompliance actions were unavailable or incomplete for 1 policy.", sources[0].limitation)
        self.assertEqual(table_with_header(document, "Action"), [])
        self.assertFalse(any("Additional Recipients" in cell.text for table in document.tables
                             for cell in table.rows[0].cells))
        status, = [rows_of(t) for t in table_with_header(document, "Configuration")
                   if t.rows[1].cells[0].text == "Actions for noncompliance"]
        self.assertEqual(status[1], ["Actions for noncompliance", "Not available"])
        text = all_text(document)
        # Appendix A was removed on 2026-12-16 (owner decision): the coverage note is internal; the table shows Not available.
        self.assertIn("Noncompliance action coverage: retrieval failed (1).", internal_record(sources))
        self.assertNotIn("Noncompliance action coverage", text)
        self.assertNotIn("Device Compliance Policy: captured", text)
        # Assignments and other sections are unchanged.
        self.assertIn("All devices", text)

    def test_partial_action_collection_keeps_listed_actions_with_a_status_note(self):
        rules = COMPLIANCE + "/b100/scheduledActionsForRule"
        sources, _, document = self.render({
            COMPLIANCE: {"value": [policy("windows10CompliancePolicy", "b100")]},
            rules: {"value": [{"id": "r1"}, {"id": "r2"}]},
            rules + "/r1/scheduledActionConfigurations": {"value": [{"actionType": "block", "gracePeriodHours": 0}]},
            rules + "/r2/scheduledActionConfigurations": {"status": "retrieval_failed"}},
            ("intune:device-compliance",))
        self.assertEqual(sources[0].records[0]["complianceActions"]["status"], "partial")
        self.assertEqual(rows_of(table_with_header(document, "Action")[0])[1][:2],
                         ["Block the device in Microsoft Entra ID", "0 hours"])
        self.assertIn("This list may be incomplete.", [p.text for p in document.paragraphs])

    def test_rule_identifier_outside_url_safe_form_is_incomplete_not_fatal(self):
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        policy_id = "33333333-3333-4333-8333-333333333333"
        responses = {COMPLIANCE: {"value": [policy("windows10CompliancePolicy", policy_id)]},
                     f"{COMPLIANCE}/{policy_id}/scheduledActionsForRule": {"value": [{"id": "rule/with space"}]}}
        snapshot = validate_live_intune_collection(("intune:device-compliance",), {
            "verifiedTenantId": str(tenant), "verifiedOperatorId": "00000000-0000-0000-0000-000000000002",
            "capturedAt": "2026-12-13T00:00:00Z", "responses": responses}, tenant_id=tenant)
        self.assertEqual(snapshot.sources[0].records[0]["complianceActions"], {"status": "partial", "actions": []})
        self.assertEqual(snapshot.sources[0].status, "partial")

    def test_windows_general_core_values_ambiguous_values_and_appendix_groups(self):
        from intune_config import WINDOWS_GENERAL, WINDOWS_GENERAL_CORE, setting_label
        record = dict(policy("windows10GeneralConfiguration"),
                      displayName="ConfigProfile - Set Default Domain For Sign In Screen",
                      passwordRequired=False, passwordMinimumLength=0, passwordRequiredType="deviceDefault",
                      screenCaptureBlocked=False, cameraBlocked=None, edgeBlocked=True, wiFiScanInterval=0,
                      lockScreenTimeoutInSeconds=300, defenderScanType="userDefined",
                      edgeCookiePolicy="blockThirdParty", lockScreenBlockCortana=False, edgeHomepageUrls=[],
                      defenderScheduledScanTime=None)
        sources, _, document = self.render({CONFIG: {"value": [record]}}, ("intune:device-configuration",))
        settings, = table_with_header(document, "Setting Name")
        rows = rows_of(settings)[1:]
        self.assertEqual(rows[:5], [[setting_label("passwordRequired"), "False"],
                                    [setting_label("passwordMinimumLength"), "0"],
                                    [setting_label("passwordRequiredType"), "Device default"],
                                    [setting_label("screenCaptureBlocked"), "False"],
                                    [setting_label("cameraBlocked"), "Not set"]])
        self.assertEqual(sorted(row[0] for row in rows[5:]), sorted(setting_label(key) for key in (
            "edgeBlocked", "lockScreenTimeoutInSeconds", "edgeCookiePolicy")))
        listed = {row[0] for row in rows}
        for key in ("wiFiScanInterval", "lockScreenBlockCortana", "defenderScanType", "edgeHomepageUrls"):
            self.assertNotIn(setting_label(key), listed)
        missing = len(WINDOWS_GENERAL) - len(WINDOWS_GENERAL_CORE) - 8
        paragraphs = [p.text for p in document.paragraphs]
        # The document has no summary paragraph for these settings. Appendix A was removed on 2026-12-16 (owner decision): the
        # settings grouped by returned value are not printed; the values stay on the validated record.
        self.assertFalse(any("other documented setting" in p or "does not distinguish" in p for p in paragraphs))
        self.assertFalse([t for t in document.tables if len(t.columns) == 3 and t.rows[0].cells[1].text == "Returned Value"])
        self.assertEqual([sources[0].records[0].get(key) for key in ("wiFiScanInterval", "defenderScanType")],
                         [0, "userDefined"])
        self.assertGreater(missing, 0)
        text = all_text(document)
        self.assertNotIn("Default domain", text.replace("Set Default Domain", ""))
        # The beta-only limitation is kept in the internal source and not printed.
        self.assertIn("preferred Microsoft Entra tenant domain for sign-in", internal_record(sources))
        self.assertNotIn("preferred Microsoft Entra tenant domain for sign-in", text)

    def test_windows_general_failed_detail_read_lists_no_value_groups(self):
        _, _, document = self.render({CONFIG: {"value": [dict(policy("windows10GeneralConfiguration"),
                                                              __detailStatus="retrieval_failed")]}},
                                     ("intune:device-configuration",))
        self.assertIn(setting_label_of("passwordRequired") + "\nNot available", all_text(document))
        # Appendix A was removed on 2026-12-16 (owner decision): the detailed-read status is not printed.
        self.assertFalse([t for t in document.tables if t.rows[0].cells[1].text == "Source Policy Type"])
        self.assertNotIn("Retrieval failed", all_text(document))
        self.assertFalse(any(len(t.columns) == 3 and t.rows[0].cells[1].text == "Returned Value"
                             for t in document.tables))

    def test_device_compliance_overview_rejects_enforcement_without_conditional_access(self):
        from m365_final_config_agents import OVERVIEW_SYSTEM_PROMPT, parse_m365_overviews
        self.assertIn("Conditional Access", OVERVIEW_SYSTEM_PROMPT)
        labels = ("Microsoft Intune", "Device Compliance Policy", "Device Configuration Policy")

        def parse(values):
            return parse_m365_overviews({"choices": [{"finish_reason": "stop",
                                                      "message": {"content": json.dumps(values)}}]}, labels)

        overstated = parse({
            "Microsoft Intune": "Microsoft Intune manages devices and apps. Its compliance policies ensure that only "
                                "compliant devices can access company resources.",
            "Device Compliance Policy": "Device compliance policies make sure only compliant devices reach company "
                                        "data. They support security reviews.",
            "Device Configuration Policy": "Device configuration profiles apply settings to managed devices. They "
                                           "can block access to features such as the camera."})
        self.assertEqual(set(overstated), {"Device Configuration Policy"})
        self.assertEqual(overstated.diagnostics["reasons"], {"overstated_enforcement": 2})
        accurate = parse({
            "Microsoft Intune": "Microsoft Intune manages devices and apps for an organization. It applies settings "
                                "and evaluates devices against organizational requirements.",
            "Device Compliance Policy": "Device compliance policies evaluate devices against organizational "
                                        "requirements such as encryption and password rules. Conditional Access can "
                                        "use the compliance result to decide whether a device may access resources.",
            "Device Configuration Policy": "Device configuration profiles apply settings to managed devices. They "
                                           "help keep devices consistent."})
        self.assertEqual(set(accurate), set(labels))


class IntuneNoncomplianceActionExpansionTests(unittest.TestCase):
    """Actions read through the expanded compliance policy GET; responses shaped as the collector stores them."""

    render = IntuneDocumentQualityTests.render
    POLICY = "44444444-4444-4444-4444-444444444444"
    RULE = "aaaaaaaa-1111-4111-8111-111111111111"

    def responses(self, rules, configs=None, extra=None):
        base = f"{COMPLIANCE}/{self.POLICY}/scheduledActionsForRule"
        responses = {COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy", self.POLICY),
                                                 bitLockerEnabled=True)]},
                     base: rules}
        for rule, value in (configs or {}).items():
            responses[f"{base}/{rule}/scheduledActionConfigurations"] = value
        responses.update(extra or {})
        return responses

    def action_rows(self, document):
        tables = table_with_header(document, "Action")
        return rows_of(tables[0])[1:] if tables else None

    def test_live_diagnostic_structure_validates_and_renders(self):
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        responses = self.responses({"value": [{"id": self.RULE, "ruleName": None}]}, {self.RULE: {"value": [
            {"id": "a1", "gracePeriodHours": 0, "actionType": "block",
             "notificationTemplateId": "00000000-0000-0000-0000-000000000000", "notificationMessageCCList": []}]}})
        snapshot = validate_live_intune_collection(("intune:device-compliance",), {
            "verifiedTenantId": str(tenant), "verifiedOperatorId": "00000000-0000-0000-0000-000000000002",
            "capturedAt": "2026-12-13T00:00:00Z", "responses": responses}, tenant_id=tenant)
        source = snapshot.sources[0]
        self.assertEqual(source.records[0]["complianceActions"], {"status": "captured", "actions": [
            {"ruleName": None, "actionType": "block", "gracePeriodHours": 0,
             "notificationTemplateId": "00000000-0000-0000-0000-000000000000", "notificationMessageCCList": []}]})
        self.assertNotIn("Noncompliance actions were unavailable", source.limitation)
        _, _, document = self.render(responses, ("intune:device-compliance",))
        self.assertEqual(self.action_rows(document), [["Block the device in Microsoft Entra ID", "0 hours", "None",
                                                       "None"]])
        text = all_text(document)
        # Appendix A was removed on 2026-12-16 (owner decision): the coverage note stays in the internal record.
        self.assertIn("Noncompliance action coverage: captured (1).", internal_record(snapshot.sources))
        for internal in ("Device Compliance Policy: captured", "Noncompliance action coverage",
                         "does not map the block action type"):
            self.assertNotIn(internal, text)
        self.assertNotIn("Mark device noncompliant (", text)  # Not used as an action label.

    def test_multiple_rules_actions_duplicates_and_explicit_nulls(self):
        second = "aaaaaaaa-2222-4222-8222-222222222222"
        responses = self.responses({"value": [{"id": self.RULE, "ruleName": None}, {"id": second, "ruleName": "R2"}]}, {
            self.RULE: {"value": [
                {"id": "a1", "actionType": "notification", "gracePeriodHours": 24, "notificationTemplateId": None,
                 "notificationMessageCCList": None},
                {"id": "A1", "actionType": "notification", "gracePeriodHours": 24},
                {"id": "a2", "actionType": None, "gracePeriodHours": None}]},
            second: {"value": [{"id": "b1", "actionType": "futureAction"}, {"id": "b2", "actionType": "wipe",
                                                                            "gracePeriodHours": 8760}]}})
        _, _, document = self.render(responses, ("intune:device-compliance",))
        self.assertEqual(self.action_rows(document), [
            ["Send notification", "24 hours (1 day)", "Not set", "Not set"],
            ["Not set", "Not set", "Not available", "Not available"],
            ["Future action", "Not available", "Not available", "Not available"],
            ["Wipe the device", "8760 hours (365 days)", "Not available", "Not available"]])
        # Appendix A was removed on 2026-12-16 (owner decision): the source action values are not printed.
        self.assertFalse([t for t in document.tables if t.rows[0].cells[1].text == "Source Action Type"])
        self.assertNotIn("futureAction", all_text(document))

    def test_empty_missing_incomplete_and_failed_states(self):
        cases = [
            ({"value": []}, None, "empty", "captured"),
            ({"value": [{"id": self.RULE, "ruleName": None}]}, None, "partial", "partial"),  # Missing action collection.
            ({"value": [{"id": self.RULE}]}, {self.RULE: {"value": [{"id": "a1", "actionType": "block",
                                                                      "gracePeriodHours": 0}], "incomplete": True}},
             "partial", "partial"),
            ({"value": [{"id": self.RULE}], "incomplete": True}, {self.RULE: {"value": []}}, "partial", "partial"),
            ({"value": [{"id": self.RULE}]}, {self.RULE: {"status": "retrieval_failed"}}, "partial", "partial"),
            ({"status": "retrieval_failed"}, None, "retrieval_failed", "partial"),
            ({"status": "permission_denied"}, None, "permission_denied", "partial"),
        ]
        for rules, configs, state, source_status in cases:
            with self.subTest(rules=rules, configs=configs):
                sources, _, document = self.render(self.responses(rules, configs), ("intune:device-compliance",))
                self.assertEqual(sources[0].records[0]["complianceActions"]["status"], state)
                self.assertEqual(sources[0].status, source_status)
                text = all_text(document)
                # Appendix A was removed on 2026-12-16 (owner decision): the coverage note is internal only.
                self.assertIn(f"Noncompliance action coverage: {state.replace('_', ' ')} (1).", internal_record(sources))
                self.assertNotIn("Noncompliance action coverage", text)
                if state == "partial" and sources[0].records[0]["complianceActions"]["actions"]:
                    self.assertIn("This list may be incomplete.", text)
                if not sources[0].records[0]["complianceActions"]["actions"]:
                    self.assertIsNone(self.action_rows(document))  # No invented default action.
                    self.assertIn("Actions for noncompliance\n" + ("None" if state == "empty" else "Not available"),
                                  text)
        source, = collect_mocked_intune(("intune:device-compliance",),
                                        {COMPLIANCE: {"value": [policy("windows10CompliancePolicy")]}}, captured_at=STAMP)
        self.assertEqual((source.records[0]["complianceActions"]["status"], source.status), ("not_collected", "captured"))

    def test_malformed_nested_responses_are_rejected(self):
        for rules, configs in (({"value": [{"id": self.RULE}], "incomplete": False}, None),
                               ({"value": [{"id": self.RULE}]}, {self.RULE: {"value": [{"id": "a1"}], "incomplete": "yes"}}),
                               ({"value": ["not-a-rule"]}, None),
                               ({"value": [{"id": self.RULE}]}, {self.RULE: {"value": ["not-an-action"]}}),
                               ({"value": [{"id": self.RULE}]}, {self.RULE: {"value": [{"gracePeriodHours": "24"}]}}),
                               ({"value": [{"id": f"r{index}"} for index in range(6)]}, None)):
            with self.subTest(rules=rules, configs=configs), self.assertRaises(IntuneValidationError):
                collect_mocked_intune(("intune:device-compliance",), self.responses(rules, configs), captured_at=STAMP)


TENANT_DESCRIPTION = "Returned by the source via Graph v1.0 API endpoint; captured records and coverage notes (tenant text)"
CLIENT_FACING_BANNED = (
    r"\breturned\b|\bGraph\b|\bv1\.0\b|\bbeta\b|\bAPI\b|\bendpoints?\b|\bHTTP\b|\bstatus code|\bretriev\w*|\bcaptured\b|"
    r"\bvalidated\b|\bselected operator\b|\bcoverage\b|\bsource propert\w*|\bnil identifier|\bmethodology\b|"
    r"\bAppendix A\b|\bprojection\b|\binternal validation\b|\bSource policy type\b|\bDetailed policy read\b|"
    r"\bCollection Status\b|\bPolicies Returned\b|\baction type\b|\bNull\b|\bNot returned\b|\bNot collected\b|"
    r"\bodata\b|#microsoft|\bdeployedAppCount\b|\bpermission denied\b|\bunverified\b|\bnot mapped\b|\bdetailed read\b")


# Tenant-authored text in the fixture (names, descriptions, OMA names, URIs and values) is kept verbatim.
TENANT_TEXT = (TENANT_DESCRIPTION, "[Tenant] Graph API Baseline", "synthetic.example", "Null value", "Withheld")


def generator_lines(lines):
    """Lines with tenant-authored text removed, so only generator-authored wording is checked."""
    cleaned = []
    for line in lines:
        if line.startswith("./Device/"):
            continue
        for value in TENANT_TEXT:
            line = line.replace(value, "")
        cleaned.append(line)
    return cleaned


class IntuneClientFacingPresentationTests(unittest.TestCase):
    """Client-facing main document; technical evidence only in Appendix A. Synthetic fixtures only."""

    NIL = "00000000-0000-0000-0000-000000000000"

    def sources(self):
        actions = COMPLIANCE + "/b100/scheduledActionsForRule"
        responses = {
            CONFIG: {"value": [
                dict(policy("windows10CustomConfiguration", "a100"), displayName="[Tenant] Graph API Baseline",
                     description=TENANT_DESCRIPTION, omaSettings=[
                         oma("String", "Allowed domain", "./Device/Vendor/MSFT/Policy/Config/Synthetic/Domain",
                             "synthetic.example"),
                         oma("String", "Masked", "./Device/Vendor/MSFT/Synthetic/Masked", "********"),
                         oma("Base64", "Tag payload", "./Device/Vendor/MSFT/Synthetic/Tag", "PayloadSentinel"),
                         oma("String", "Wi-Fi password", "./Device/Vendor/MSFT/Synthetic/Key",
                             "synthetic-secret-value"),
                         oma("String", "Null value", "./Device/Vendor/MSFT/Synthetic/Null", None),
                         oma("String", "Withheld", "./Device/Vendor/MSFT/Synthetic/Missing")]),
                dict(policy("windows10GeneralConfiguration", "a200"), displayName="Synthetic Windows General",
                     passwordRequired=False, passwordMinimumLength=0, cameraBlocked=None, edgeBlocked=True,
                     edgeHomepageUrls=[], wiFiScanInterval=0),
                dict(policy("macOSCustomConfiguration", "a300"), displayName="Synthetic macOS",
                     payloadName="com.synthetic.preferences", payloadFileName="synthetic.mobileconfig",
                     payload="UGF5bG9hZFNlbnRpbmVs"),
                dict(policy("macOSGeneralDeviceConfiguration", "a400"), displayName="Synthetic Unmapped"),
                {"id": "a500", "@odata.type": "not-a-graph-type", "displayName": "Unverified Record"}]},
            CONFIG + "/a100/assignments": {"value": [
                {"target": {"@odata.type": "#microsoft.graph.groupAssignmentTarget", "groupId": G1}},
                {"target": {"@odata.type": "#microsoft.graph.exclusionGroupAssignmentTarget", "groupId": G2}}]},
            CONFIG + "/a200/assignments": {"status": "permission_denied"},
            CONFIG + "/a300/assignments": {"value": []},
            f"/groups/{G1}": {"id": G1, "displayName": "Synthetic Pilot Devices"},
            f"/groups/{G2}": {"status": "permission_denied"},
            COMPLIANCE: {"value": [dict(policy("windows10CompliancePolicy", "b100"), displayName="Synthetic Compliance",
                                        bitLockerEnabled=True, passwordMinimumLength=None),
                                   dict(policy("windows10CompliancePolicy", "b200"), displayName="Failed Actions")]},
            actions: {"value": [{"id": "r1", "ruleName": None}]},
            actions + "/r1/scheduledActionConfigurations": {"value": [
                {"id": "x1", "actionType": "block", "gracePeriodHours": 0, "notificationTemplateId": self.NIL,
                 "notificationMessageCCList": []},
                {"id": "x2", "actionType": "notification", "gracePeriodHours": 24, "notificationTemplateId": G1,
                 "notificationMessageCCList": [G2]}]},
            COMPLIANCE + "/b200/scheduledActionsForRule": {"status": "retrieval_failed"},
            ANDROID: {"status": "retrieval_failed"}, IOS: {"value": []},
        }
        return collect_mocked_intune(tuple(CATEGORIES), responses, captured_at=STAMP)

    def blocks(self, sources=None, overviews=None, category_overviews=None):
        from dataclasses import replace
        from intune_config import IntuneSnapshot
        from m365_final_config_agents import report_blocks
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        sources = sources or self.sources()
        snapshot = IntuneSnapshot(tenant, UUID("00000000-0000-0000-0000-000000000002"), sources)
        section = build_intune_section(sources, verified_snapshot=snapshot)
        if category_overviews:
            section = replace(section, categories=tuple(replace(c, overview=category_overviews.get(c.label))
                                                        for c in section.categories))
        return report_blocks("Fixture", "Synthetic", str(tenant), [section], overviews=overviews or {})

    @staticmethod
    def split(blocks):
        """(Intune service section text, technical appendix text). Appendix A was removed on 2026-12-16 (owner
        decision): the section runs to the end of the document and the technical part is always empty."""
        from m365_final_config_agents import ReportTable
        lines = []
        for block in blocks:
            if isinstance(block, ReportTable):
                lines += list(block.headers) + [cell for row in block.rows for cell in row]
            elif isinstance(getattr(block, "value", None), str):
                lines.append(block.value)
        start = next(i for i, line in enumerate(lines) if __import__("re").fullmatch(r"\d+\s+Microsoft Intune", line))
        return lines[start:], []

    def test_main_document_has_no_generator_authored_collection_text(self):
        import re as regex
        main, _ = self.split(self.blocks())
        hits = [line for line in generator_lines(main) if regex.search(CLIENT_FACING_BANNED, line, regex.I)]
        self.assertEqual(hits, [])
        self.assertIn("Below are the Microsoft Intune configurations for Synthetic.", main)
        self.assertIn("The following table lists the device configuration policies. Each policy is then described "
                      "with its information, configured settings and assignments.", main)
        self.assertFalse(any("could not be collected" in line for line in main))  # Shared availability note off.
        for gid in (G1, G2, self.NIL):
            self.assertFalse(any(gid in line for line in main), gid)

    def test_tenant_text_is_unchanged(self):
        main, _ = self.split(self.blocks())
        self.assertIn(TENANT_DESCRIPTION, main)
        self.assertIn("[Tenant] Graph API Baseline", main)
        self.assertIn("./Device/Vendor/MSFT/Policy/Config/Synthetic/Domain", main)
        self.assertIn("synthetic.example", main)

    def test_policy_information_rows_and_assignments(self):
        from m365_final_config_agents import ReportTable
        tables = [block for block in self.blocks() if isinstance(block, ReportTable)]
        info = [dict(t.rows) for t in tables if t.headers == ("Configuration", "Value") and t.rows
                and t.rows[0][0] == "Policy name"]
        self.assertTrue(info)
        self.assertTrue(all(list(rows) == ["Policy name", "Description", "Platform", "Policy type", "Created date",
                                           "Last modified", "Version"] for rows in info))
        assignments = [[list(row) for row in t.rows] for t in tables if t.headers == ("Assignment Target", "Group")]
        self.assertEqual(assignments[0], [["Included group", "Synthetic Pilot Devices"],
                                          ["Excluded group", "Group name unavailable"]])
        # A denied assignment read is unavailable, never "No assignments"; a successful empty read is.
        self.assertEqual(assignments[1], [["Assignment information unavailable", "Not available"]])
        self.assertEqual(assignments[2], [["No assignments", "Not applicable"]])
        self.assertEqual(assignments[4], [["Assignment information unavailable", "Not available"]])  # not collected

    def test_failed_collections_are_not_shown_as_successful_or_empty(self):
        from m365_final_config_agents import ReportTable
        blocks = self.blocks()
        main, _ = self.split(blocks)
        self.assertEqual(summary_tables(blocks), [[["Android", "Not available"], ["iOS/iPadOS", "0"]]])
        actions = [[list(row) for row in t.rows] for t in blocks if isinstance(t, ReportTable)
                   and t.rows and t.rows[0][0] == "Actions for noncompliance"]
        self.assertEqual(actions, [[["Actions for noncompliance", "Not available"]]])
        self.assertIn("This list may be incomplete.", main)  # The unverified record is not in the inventory.
        self.assertNotIn("No device configuration policies were found.", main)

    def test_values_oma_protections_and_noncompliance_actions(self):
        from m365_final_config_agents import ReportTable
        sources = self.sources()
        blocks = self.blocks(sources)
        tables = {}
        for block in blocks:
            if isinstance(block, ReportTable):
                tables.setdefault(block.headers, []).append([list(row) for row in block.rows])
        oma_rows = tables[("Setting Name", "OMA-URI", "Data Type", "Configured Value")][0]
        self.assertEqual([row[3] for row in oma_rows], [
            "synthetic.example", "Protected value", "File content not shown",
            "Not displayed: potentially sensitive value", "Not set", "Not available"])
        self.assertEqual([row["status"] for row in sources[0].records[0]["omaSettings"]],
                         ["returned", "protected", "payload", "sensitive", "null", "not_returned"])
        general = dict(map(tuple, tables[("Setting Name", "Configuration Value")][0]))
        self.assertEqual((general[setting_label_of("passwordRequired")], general[setting_label_of("passwordMinimumLength")],
                          general[setting_label_of("cameraBlocked")], general[setting_label_of("edgeBlocked")]),
                         ("False", "0", "Not set", "True"))
        macos = dict(map(tuple, tables[("Setting Name", "Configuration Value")][1]))
        self.assertEqual(macos["Payload content"], "File content not shown")
        self.assertEqual(tables[("Action", "Grace Period", "Notification Template", "Additional Recipients")], [[
            ["Block the device in Microsoft Entra ID", "0 hours", "None", "None"],
            ["Send notification", "24 hours (1 day)", "Configured", "1 group"]]])
        compliance, = [dict(map(tuple, rows)) for rows in tables[("Setting Name", "Configuration Value")]
                       if rows[0] == ["Require BitLocker health", "True"]]
        self.assertEqual(compliance["Require BitLocker health"], "True")
        self.assertEqual(compliance["Minimum password length"], "Not set")

    def test_technical_evidence_is_not_printed(self):
        # Appendix A was removed on 2026-12-16 (owner decision): the technical evidence it carried stays internal and
        # appears nowhere in the document.
        blocks = self.blocks()
        main, appendix = self.split(blocks)
        self.assertEqual(appendix, [])
        text = "\n".join(main)
        for value in ("Delegated Microsoft Graph v1.0", "windows10CustomConfiguration", "Intune policy source details",
                      "Assignments: Permission denied", "Noncompliance actions: Retrieval failed",
                      G1, G2, self.NIL, "nil identifier", "Windows general settings by returned value",
                      "protected values are not returned in plain text", "Unsupported Intune policy records",
                      "Unverified subtype", "documented only in beta", "Device Configuration Policy: partial (1)",
                      "App Protection Policies: retrieval failed (1), empty (1)", "Appendix"):
            self.assertNotIn(value, text, value)

    def test_ai_overviews_with_collection_terms_are_rejected(self):
        from m365_final_config_agents import parse_m365_overviews
        labels = ("Microsoft Intune", "Device Configuration Policy", "Device Compliance Policy",
                  "App Protection Policies", "Security Defaults")
        technical = ("They were returned by the source for the selected operator.", "They are read from Microsoft Graph.",
                     "Some records were retrieved from the beta API.", "The collection coverage was partial.",
                     "A nil identifier marks no template.", "Captured records are listed.")

        def parse(values):
            return parse_m365_overviews({"choices": [{"finish_reason": "stop",
                                                      "message": {"content": json.dumps(values)}}]}, labels)

        base = "These policies apply organizational settings to managed devices and apps. "
        for sentence in technical:
            with self.subTest(sentence=sentence):
                result = parse({label: base + sentence for label in labels})
                self.assertNotIn("Microsoft Intune", result)
                self.assertNotIn("Device Configuration Policy", result)
                self.assertGreaterEqual(result.diagnostics["reasons"].get("implementation_detail", 0), 4)
        clean = {"Microsoft Intune": "Microsoft Intune manages devices and apps for an organization. It applies "
                                     "settings and evaluates devices against organizational requirements.",
                 "Device Configuration Policy": "Device configuration profiles apply settings to managed devices. "
                                                "They help keep devices consistent.",
                 "Device Compliance Policy": "Device compliance policies evaluate devices against organizational "
                                             "requirements such as encryption. Conditional Access can use the result.",
                 "App Protection Policies": "App protection policies protect organization data within apps. They "
                                            "apply data transfer and access requirements.",
                 "Security Defaults": "Security defaults provide baseline sign-in protection for an organization. "
                                      "They require multifactor authentication registration."}
        accepted = parse(clean)
        self.assertEqual(set(accepted), set(labels))
        main, _ = self.split(self.blocks(overviews={"Microsoft Intune": accepted["Microsoft Intune"]},
                                         category_overviews=dict(accepted)))
        self.assertIn(accepted["Microsoft Intune"], main)
        self.assertIn(accepted["Device Configuration Policy"], main)
        self.assertNotIn("Below are the Microsoft Intune configurations for Synthetic.", main)
        import re as regex
        self.assertEqual([line for line in generator_lines(main)
                          if regex.search(CLIENT_FACING_BANNED, line, regex.I)], [])

    def test_secrets_never_reach_the_document(self):
        from intune_config import IntuneSnapshot
        sources = self.sources()
        tenant = UUID("00000000-0000-0000-0000-000000000001")
        snapshot = IntuneSnapshot(tenant, UUID("00000000-0000-0000-0000-000000000002"), sources)
        output = build_m365_report("Synthetic Intune", "Synthetic Client", str(tenant),
                                   [build_intune_section(sources, verified_snapshot=snapshot)])
        raw = package_text(output)
        for secret in SECRETS + ("UGF5bG9hZFNlbnRpbmVs",):
            self.assertNotIn(secret, raw)


class IntuneOverviewTests(unittest.TestCase):
    """The AI overview request is mocked; no provider call is made."""

    def call(self, labels, response):
        from unittest.mock import patch
        import entra_api
        import m365_final_config_agents
        with patch.multiple(m365_final_config_agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid",
                            AGENT_OPENAI_KEY="fixture-key"), \
                patch("m365_final_config_agents.requests.post", **response) as post:
            return entra_api.generate_entra_overviews(labels), post

    @staticmethod
    def completion(labels):
        from unittest.mock import Mock
        response = Mock(status_code=200)
        response.json.return_value = {
            "choices": [{"finish_reason": "stop", "message": {"content": json.dumps(
                {label: f"Fixture description of {label}." for label in labels})}}],
            "usage": {"prompt_tokens": 20, "completion_tokens": 10}}
        return response

    def test_intune_only_and_mixed_labels_reach_the_provider(self):
        intune = tuple(CATEGORIES.values())
        for labels in (intune, ("Security Defaults",) + intune):
            with self.subTest(labels=labels):
                # Each request is answered with its own category labels.
                def respond(*_, **kwargs):
                    return self.completion([label for label in json.loads(kwargs["json"]["messages"][1]["content"])
                                            if label in labels])
                (descriptions, metrics, _), post = self.call(labels, {"side_effect": respond})
                self.assertEqual(set(descriptions), set(labels))
                # Stage B (D5, 2026-12-16): one request per selected service; the document labels go with the first.
                requests = 2 if "Security Defaults" in labels else 1
                self.assertEqual(post.call_count, requests)
                self.assertEqual(metrics, {"llm_tokens_prompt": 20 * requests, "llm_tokens_completion": 10 * requests})
                sent = sorted((json.loads(call.kwargs["json"]["messages"][1]["content"]) for call in post.call_args_list),
                              key=lambda content: "Executive Summary" not in content)
                # Approved labels only: document sections, the service name, then that service's category labels.
                expected = [["Executive Summary", "Document Objective", "Microsoft Intune", *intune]]
                if "Security Defaults" in labels:
                    expected = [["Executive Summary", "Document Objective", "Microsoft Entra ID", "Security Defaults"],
                                ["Microsoft Intune", *intune]]
                self.assertEqual(sent, expected)

    def test_provider_failure_and_unknown_labels_fall_back_without_success(self):
        from unittest.mock import Mock
        import m365_final_config_agents
        labels = tuple(CATEGORIES.values())
        (descriptions, metrics, _), post = self.call(labels, {"return_value": Mock(status_code=500)})
        self.assertEqual((descriptions, metrics), ({}, None))
        post.assert_called_once()
        (descriptions, _, _), post = self.call(labels, {"side_effect": m365_final_config_agents.requests.Timeout})
        self.assertEqual(descriptions, {})
        (descriptions, _, _), post = self.call(labels + ("Unapproved Label",),
                                                {"return_value": self.completion(labels)})
        self.assertEqual(descriptions, {})
        post.assert_not_called()

    def test_tests_run_without_cloud_storage_or_ai_configuration(self):
        import config
        self.assertIsNone(config.cosmos_client)
        self.assertEqual((config.AGENT_OPENAI_ENDPOINT, config.AGENT_OPENAI_KEY), ("", ""))


if __name__ == "__main__":
    unittest.main()
