"""Exchange Online final configuration refinement: All_Mailboxes.xlsx, Groups.xlsx worksheets and group field states.

Synthetic fixtures only; no tenant is queried.
"""

import test_offline  # noqa: F401  (first: keeps tests offline)
import io
import unittest
import zipfile
from unittest.mock import patch
from uuid import UUID
from xml.etree import ElementTree as ET

from docx import Document

with patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                               "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import entra_api
    import m365_final_config_agents
    import m365_final_config_docx
    from exchange_config import (GROUP_COMMANDS, MAILBOX_WORKBOOK, VerifiedExchangeOperator, build_exchange_section,
                                 normalize_group_results, normalize_mailbox_result)
    from group_excel_embed import (COLUMNS, FIELD_LIMITATIONS, GROUP_WIDTHS, MAILBOX_COLUMNS, MAILBOX_WIDTHS,
                                   build_groups_workbook, build_mailboxes_workbook)
    from m365_final_config_agents import ReportParagraph, ReportTable
    from test_group_excel_embed import embedded_workbook, sheet_rows

NS = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
OPERATOR = VerifiedExchangeOperator(UUID(int=2), UUID(int=3))
CAPTURED = "2026-12-01T01:00:00Z"
NO_LAYOUT = patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture"))


def mailbox(index, **values):
    return {"ExternalDirectoryObjectId": str(UUID(int=index + 1)), "DisplayName": f"Mailbox {index}",
            "PrimarySmtpAddress": f"mailbox{index}@example.test", "RecipientTypeDetails": "UserMailbox",
            "ArchiveStatus": "None", "WhenChangedUTC": "2025-09-30T06:17:49Z", **values}


def group(index, **values):
    return {"ExternalDirectoryObjectId": str(UUID(int=100 + index)), "DisplayName": f"Group {index}",
            "Alias": f"group{index}", "PrimarySmtpAddress": f"group{index}@example.test",
            "EmailAddresses": [f"SMTP:group{index}@example.test"], "IsDirSynced": False,
            "WhenCreatedUTC": "2025-01-02T03:04:05Z", **values}


def groups_snapshot(distribution=(), unified=(), dynamic=(), statuses=None):
    records = dict(zip(GROUP_COMMANDS, (list(distribution), list(unified), list(dynamic))))
    sources = {command: {"capturedAt": CAPTURED, "records": records[command]} for command in GROUP_COMMANDS}
    states = statuses or {command: "captured" if records[command] else "empty" for command in GROUP_COMMANDS}
    return normalize_group_results(sources, states, verified_operator=OPERATOR)


def sheet_xml(workbook, sheet=1):
    with zipfile.ZipFile(io.BytesIO(workbook)) as archive:
        return archive.read(f"xl/worksheets/sheet{sheet}.xml"), archive.read("xl/workbook.xml")


def widths(root):
    """Column widths in order; xlsxwriter stores adjacent equal widths as one range."""
    return [round(float(item.get("width"))) for item in root.findall(".//x:col", NS)
            for _ in range(int(item.get("min")), int(item.get("max")) + 1)]


def column(rows, label):
    index = rows[0].index(label)
    return [row[index] for row in rows[1:]]


class MailboxWorkbookTests(unittest.TestCase):
    def section(self, records, status="captured"):
        return build_exchange_section(normalize_mailbox_result(records, status, CAPTURED, verified_operator=OPERATOR))

    def test_single_record_is_embedded_without_word_table(self):
        section = self.section([mailbox(0)])
        self.assertEqual([item[:3] for item in section.embedded_workbooks], [MAILBOX_WORKBOOK])
        rows = sheet_rows(section.embedded_workbooks[0][3])
        self.assertEqual(rows, [list(MAILBOX_COLUMNS),
                                ["Mailbox 0", "mailbox0@example.test", "UserMailbox", "None", "2025-09-30T06:17:49Z"]])
        blocks = m365_final_config_agents.report_blocks("Project", "Client", str(UUID(int=2)), [section])
        self.assertFalse(any(isinstance(block, ReportTable) and block.headers == MAILBOX_COLUMNS for block in blocks))
        texts = [block.value for block in blocks if isinstance(block, ReportParagraph)]
        heading = texts.index("Detailed Mailbox Inventory")
        self.assertEqual(texts[heading + 1:heading + 3], list(MAILBOX_WORKBOOK[1:]))

    def test_every_record_and_value_markers_are_kept(self):
        records = [mailbox(index) for index in range(2000)]
        records[0].update(DisplayName="", ArchiveStatus=None, WhenChangedUTC=None)
        del records[1]["RecipientTypeDetails"]
        records[2]["DisplayName"] = "=HYPERLINK(\"http://example.test\")"
        section = self.section(records)
        workbook = section.embedded_workbooks[0][3]
        rows = sheet_rows(workbook)
        self.assertEqual(len(rows), 2001)
        self.assertEqual(rows[1], ["None", "mailbox0@example.test", "UserMailbox", "Not set", "Not available"])
        self.assertEqual(rows[2][2], "Not available")
        self.assertEqual(rows[3][0], "=HYPERLINK(\"http://example.test\")")
        self.assertEqual(rows[-1][0], "Mailbox 1999")
        xml, _ = sheet_xml(workbook)
        self.assertNotIn(b"<f>", xml)
        self.assertNotIn(b"hyperlink", xml.lower())
        self.assertLessEqual(len(workbook), 7 * 1024 * 1024)

    def test_formatting_freeze_filter_widths(self):
        xml, book = sheet_xml(build_mailboxes_workbook([("A", "a@example.test", "UserMailbox", "None", "Unavailable")]))
        root = ET.fromstring(xml)
        pane = root.find(".//x:pane", NS)
        self.assertEqual((pane.get("ySplit"), pane.get("state")), ("1", "frozen"))
        self.assertEqual(root.find("x:autoFilter", NS).get("ref"), "A1:E2")
        self.assertEqual(widths(root), [width + 1 for width in MAILBOX_WIDTHS])  # xlsxwriter adds cell padding.
        self.assertIn(b'name="All Mailboxes"', book)
        self.assertRaises(ValueError, build_mailboxes_workbook, [("A",) * 5] * 2001)

    def test_denied_empty_and_failed_keep_status_without_workbook(self):
        for status in ("permission_denied", "empty", "retrieval_failed"):
            with self.subTest(status=status):
                section = self.section([], status)
                self.assertEqual(section.embedded_workbooks, ())
                blocks = m365_final_config_agents.report_blocks("Project", "Client", str(UUID(int=2)), [section])
                texts = [block.value for block in blocks if isinstance(block, ReportParagraph)]
                self.assertNotIn("Detailed Mailbox Inventory", texts)
                self.assertTrue(any(isinstance(block, ReportTable) and block.kind == "status" for block in blocks))

    def test_partial_keeps_records_and_limitation_notice(self):
        section = self.section([mailbox(0), mailbox(1, WhenChangedUTC="invalid")], "partial")
        self.assertEqual(len(sheet_rows(section.embedded_workbooks[0][3])), 3)
        blocks = m365_final_config_agents.report_blocks("Project", "Client", str(UUID(int=2)), [section])
        self.assertIn("Some configuration information is not available.",
                      [block.value for block in blocks if isinstance(block, ReportParagraph)])


class WorkbookBudgetTests(unittest.TestCase):
    def named_tables(self, count):
        blocks = []
        for index in range(count):
            blocks.append(ReportTable([("a", "b")], ("H1", "H2"), workbook=(f"Named_{index}.xlsx", "Sheet")))
            blocks.append(ReportParagraph(f"Table {index + 1}. Named {index}", style="Caption"))
        return blocks

    def test_mandatory_workbooks_reserve_slots_before_named_tables(self):
        # The embedded-workbook limit is 16 (owner decision D4, 2026-12-16; previously 8).
        prepared, workbooks = m365_final_config_docx.prepare_embedded_tables(self.named_tables(16), reserved=2)
        self.assertEqual(len(workbooks), 14)
        self.assertEqual(sum(isinstance(block, ReportTable) for block in prepared), 2)  # Kept as complete Word tables.

    def test_report_counts_groups_and_mailbox_workbooks(self):
        section = build_exchange_section(groups_snapshot(distribution=[group(1, Description=[])]),
                                         embed_group_workbook=True)
        mailboxes = build_exchange_section(normalize_mailbox_result([mailbox(0)], "captured", CAPTURED,
                                                                    verified_operator=OPERATOR))
        exchange = m365_final_config_agents.ServiceSection(
            "exchange", "Exchange Online", (*mailboxes.categories, *section.categories), section.source,
            add_content=section.add_content, embedded_workbooks=mailboxes.embedded_workbooks)
        workbook = entra_api.exchange_groups_workbook(exchange)
        original = m365_final_config_docx.prepare_embedded_tables
        with NO_LAYOUT, patch("m365_final_config_docx.prepare_embedded_tables", side_effect=original) as prepare:
            data = m365_final_config_docx.build_m365_report("Project", "Client", str(UUID(int=2)), [exchange],
                                                            group_workbook=workbook)
        self.assertEqual(prepare.call_args.args[1], 2)
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = archive.namelist()
            self.assertIn("word/embeddings/All_Mailboxes.xlsx", names)
            self.assertIn("word/embeddings/Groups.xlsx", names)
            xml = archive.read("word/document.xml")
            self.assertEqual(xml.count(b"Excel.Sheet.12"), 2)
            self.assertNotIn(b"WORKBOOK_OBJECT", xml)
            self.assertNotIn(b"WORKBOOK_LABEL", xml)
            self.assertIsNone(archive.testzip())
        document = Document(io.BytesIO(data))
        paragraphs = [p.text.strip() for p in document.paragraphs]
        self.assertLess(paragraphs.index("Detailed Mailbox Inventory"), paragraphs.index("All_Mailboxes.xlsx"))
        self.assertLess(paragraphs.index("Detailed Group Inventory"), paragraphs.index("Groups.xlsx"))
        self.assertFalse(any("Double-click" in text or "Download the DOCX" in text for text in paragraphs))
        self.assertEqual(sheet_rows(embedded_workbook(data, "All_Mailboxes.xlsx"))[1][0], "Mailbox 0")

    def test_toc_reservation_includes_mailbox_markers(self):
        section = build_exchange_section(normalize_mailbox_result([mailbox(0)], "captured", CAPTURED,
                                                                  verified_operator=OPERATOR))
        original = m365_final_config_docx.reserve_workbook_icons
        with NO_LAYOUT, patch("m365_final_config_docx.reserve_workbook_icons", side_effect=original) as reserve:
            m365_final_config_docx.build_m365_report("Project", "Client", str(UUID(int=2)), [section])
        self.assertIn(tuple(MAILBOX_WORKBOOK[1:]), [tuple(item) for item in reserve.call_args.args[1]])


class GroupFieldTests(unittest.TestCase):
    def rows(self, **commands):
        snapshot = groups_snapshot(**commands)
        records = [record for result in snapshot.results for record in result.records]
        return snapshot, sheet_rows(build_groups_workbook(records))

    def test_alias_states_none_versus_not_available(self):
        snapshot, rows = self.rows(distribution=[
            group(1, Description=[]),
            group(2, Description=[], EmailAddresses=["SMTP:group2@example.test", "smtp:alt2@example.test",
                                                     "X500:/o=Example/cn=group2", "smtp:GROUP2@example.test"]),
            group(3, Description=[], EmailAddresses=None),
            {key: value for key, value in group(4, Description=[]).items() if key != "EmailAddresses"},
        ])
        self.assertEqual(column(rows, "Group email aliases"), ["None", "alt2@example.test", "Not available",
                                                               "Not available"])
        self.assertNotIn("Empty list", column(rows, "Group email aliases"))

    def test_unvalidated_alias_entry_is_not_reported_as_none(self):
        snapshot, rows = self.rows(distribution=[
            group(1, Description=[], EmailAddresses=["SMTP:group1@example.test", {"invalidType": True}])])
        self.assertEqual(column(rows, "Group email aliases"), ["Not available"])
        self.assertEqual(snapshot.results[0].status, "partial")
        self.assertIn("EmailAddresses (1)", snapshot.results[0].coverage)

    def test_description_collection_is_joined_and_invalid_stays_partial(self):
        snapshot, rows = self.rows(distribution=[
            group(1, Description=["First line", "Second line"], RecipientTypeDetails="MailUniversalDistributionGroup"),
            group(2, Description=[], RecipientTypeDetails="MailUniversalDistributionGroup")])
        self.assertEqual(column(rows, "Description"), ["First line\nSecond line", "None"])
        self.assertEqual(snapshot.results[0].status, "captured")
        self.assertNotIn("Invalid properties", snapshot.results[0].coverage)
        for invalid in ({"invalidType": True}, ["text", 5], ["x" * 16_001]):
            with self.subTest(invalid=invalid):
                snapshot, rows = self.rows(distribution=[group(1, Description=invalid)])
                self.assertEqual(snapshot.results[0].status, "partial")
                self.assertIn("Invalid properties: Description (1).", snapshot.results[0].coverage)
                self.assertEqual(column(rows, "Description"), ["Not available"])

    def test_has_teams_and_directory_field_states_by_group_type(self):
        _, rows = self.rows(
            distribution=[group(1, Description=[], RecipientTypeDetails="MailUniversalDistributionGroup"),
                          group(2, Description=[], RecipientTypeDetails="MailUniversalSecurityGroup")],
            unified=[group(3, Notes=None, AccessType="Private", ResourceProvisioningOptions=["Team"],
                           IsMembershipDynamic=True),
                     group(4, Notes=None, AccessType="Public", ResourceProvisioningOptions=[], IsMembershipDynamic=False),
                     group(5, Notes=None, AccessType="Public")],
            dynamic=[group(6, Description=[])])
        self.assertEqual(column(rows, "Group type"), ["Distribution", "Mail-enabled security", "Microsoft 365",
                                                      "Microsoft 365", "Microsoft 365", "Dynamic distribution"])
        expected = {
            "Has Teams": ["Not applicable", "Not applicable", "True", "Unknown", "Unknown", "Not applicable"],
            "Dynamic membership": ["False", "False", "True", "False", "Not available", "Not applicable"],
            "Group privacy": ["Not applicable", "Not applicable", "Private", "Public", "Public", "Not applicable"],
        }
        for label, values in expected.items():
            with self.subTest(label=label):
                self.assertEqual(column(rows, label), values)
        self.assertNotIn("False", column(rows, "Has Teams"))
        # A Microsoft 365 Group's security setting cannot be read, and the other types already state it.
        self.assertNotIn("Security enabled", rows[0])
        self.assertIn("Group type", [field for field, _, _ in FIELD_LIMITATIONS])

    def test_is_membership_dynamic_keeps_the_returned_value_or_its_state(self):
        values = {1: True, 2: False, 3: None, 4: "missing", 5: "True", 6: 1, 7: {"invalidType": True}}
        unified = []
        for index, value in values.items():
            record = group(index, Notes="Notes text", AccessType="Private", ResourceProvisioningOptions=[])
            if value != "missing":
                record["IsMembershipDynamic"] = value
            unified.append(record)
        snapshot, rows = self.rows(unified=unified, dynamic=[group(8, Description=[])])
        unified_result = next(result for result in snapshot.results if result.command == "Get-UnifiedGroup")
        stored = [record.get("isMembershipDynamic", "absent") for record in unified_result.records]
        self.assertEqual(stored, [True, False, None, "absent", "absent", "absent", "absent"])
        self.assertIs(type(stored[0]), bool)
        self.assertEqual(column(rows, "Dynamic membership"),
                         ["True", "False", "Not set", "Not available", "Not available", "Not available", "Not available",
                          "Not applicable"])
        self.assertEqual(unified_result.status, "partial")
        self.assertIn("Missing properties: IsMembershipDynamic (1).", unified_result.coverage)
        self.assertIn("Invalid properties: IsMembershipDynamic (3).", unified_result.coverage)
        # Microsoft 365 descriptions come from Notes; nothing is fabricated from the empty Description collection.
        self.assertEqual(column(rows, "Description")[:7], ["Notes text"] * 7)

    def test_is_membership_dynamic_all_valid_is_captured_and_not_hardcoded(self):
        for value in (True, False):
            with self.subTest(value=value):
                snapshot, rows = self.rows(unified=[group(index, Notes="", AccessType="Public",
                                                          ResourceProvisioningOptions=[], IsMembershipDynamic=value)
                                                    for index in range(1, 4)])
                self.assertEqual(snapshot.results[1].status, "captured")
                self.assertEqual(column(rows, "Dynamic membership"), [str(value)] * 3)

    def test_is_membership_dynamic_is_not_read_for_other_group_commands(self):
        snapshot, rows = self.rows(distribution=[group(1, Description=[], RecipientTypeDetails="MailUniversalSecurityGroup")])
        self.assertEqual(column(rows, "Dynamic membership"), ["False"])
        with self.assertRaisesRegex(Exception, "allowlist"):
            groups_snapshot(distribution=[group(1, Description=[], IsMembershipDynamic=True)])

    def test_verified_projection_values_take_precedence(self):
        record = {"id": "g", "groupType": "Microsoft 365", "graphDynamicMembership": "True",
                  "graphSecurityEnabled": "Denied"}
        rows = sheet_rows(build_groups_workbook([record]))
        self.assertEqual(column(rows, "Dynamic membership"), ["True"])
        self.assertNotIn("Denied", rows[1])


class GroupsWorkbookLayoutTests(unittest.TestCase):
    coverage = [("Get-DistributionGroup", "Partial", "1", "Invalid properties: Description (1)."),
                ("Get-UnifiedGroup", "Captured", "71", "The command returned the groups visible to the operator."),
                ("Get-DynamicDistributionGroup", "Permission denied", "0", "The selected operator lacks access.")]

    def workbook(self, records=({"id": "g", "displayName": "=SUM(1)", "groupType": "Distribution"},)):
        return build_groups_workbook(list(records), coverage=self.coverage)

    def test_groups_sheet_holds_inventory_rows_only(self):
        rows = sheet_rows(self.workbook())
        self.assertEqual(rows[0], [label for label, _ in COLUMNS])
        self.assertEqual(len(rows), 2)
        self.assertEqual(rows[1][1], "=SUM(1)")
        xml, book = sheet_xml(self.workbook())
        root = ET.fromstring(xml)
        self.assertNotIn(b"<f>", xml)
        self.assertEqual(root.find("x:autoFilter", NS).get("ref"), "A1:M2")
        self.assertEqual(root.find(".//x:pane", NS).get("state"), "frozen")
        self.assertEqual(widths(root), [width + 1 for width in GROUP_WIDTHS])
        self.assertTrue(all(row.get("customHeight") == "1" for row in root.iter("{%s}row" % NS["x"])
                            if row.get("r") != "1"))
        self.assertIn(b'name="Groups"', book)
        self.assertIn(b'name="Field Notes"', book)
        self.assertNotIn(b'name="Collection Coverage"', book)

    def test_client_field_notes_exclude_internal_coverage(self):
        rows = sheet_rows(self.workbook(), 2)
        self.assertEqual(rows[0], ["Field", "Status", "Explanation"])
        self.assertEqual([row[0] for row in rows[1:]], [field for field, _, _ in FIELD_LIMITATIONS])
        self.assertTrue(all(row[2] for row in rows[1:]))
        self.assertNotIn("Get-", str(rows))
        self.assertNotIn("Invalid properties: Description", str(rows))
        xml, _ = sheet_xml(self.workbook(), 2)
        self.assertNotIn(b"<f>", xml)
        self.assertEqual(ET.fromstring(xml).find(".//x:pane", NS).get("state"), "frozen")

    def test_row_height_is_capped_for_long_text(self):
        record = {"id": "g", "groupType": "Distribution", "description": "word " * 2000}
        root = ET.fromstring(sheet_xml(self.workbook([record]))[0])
        heights = [float(row.get("ht")) for row in root.iter("{%s}row" % NS["x"]) if row.get("r") == "2"]
        self.assertEqual(heights, [120.0])

    def test_rejects_unstructured_coverage(self):
        self.assertRaises(ValueError, build_groups_workbook, [], coverage="Complete")
        self.assertRaises(ValueError, build_groups_workbook, [], coverage=[("only", "three", "cells")])

    def test_export_coverage_stays_internal(self):
        snapshot = groups_snapshot(
            distribution=[group(1, Description={"invalidType": True})],
            statuses={"Get-DistributionGroup": "captured", "Get-UnifiedGroup": "permission_denied",
                      "Get-DynamicDistributionGroup": "retrieval_failed"})
        self.assertEqual([result.status for result in snapshot.results],
                         ["partial", "permission_denied", "retrieval_failed"])
        self.assertIn("Invalid properties: Description (1).", snapshot.results[0].coverage)
        section = build_exchange_section(snapshot, embed_group_workbook=True)
        rows = sheet_rows(entra_api.exchange_groups_workbook(section), 2)
        self.assertEqual(rows[0], ["Field", "Status", "Explanation"])
        self.assertNotIn("Get-", str(rows))
        self.assertNotIn("Invalid properties: Description", str(rows))


if __name__ == "__main__":
    unittest.main()
