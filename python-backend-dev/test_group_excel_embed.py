import test_offline  # noqa: F401  (first: keeps tests offline)
import io
import unittest
import zipfile
from datetime import datetime, timezone
from unittest.mock import patch
from uuid import UUID
from xml.etree import ElementTree as ET

from docx import Document

from unittest.mock import patch as _offline_patch

# Load shared configuration with cloud storage and the AI provider disabled, even when .env is present.
with _offline_patch.dict("os.environ", {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
                                         "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}):
    import config  # noqa: F401


from group_excel_embed import (COLUMNS, build_groups_workbook,
                               build_tabular_workbook, embed_excel_workbook, embed_groups_workbook)

def sheet_rows(workbook, sheet=1):
    """Cell text of one worksheet, row by row (text-only workbooks)."""
    ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(io.BytesIO(workbook)) as archive:
        strings = ["".join(item.itertext()) for item in ET.fromstring(
            archive.read("xl/sharedStrings.xml")).findall("x:si", ns)] if "xl/sharedStrings.xml" in archive.namelist() else []
        root = ET.fromstring(archive.read(f"xl/worksheets/sheet{sheet}.xml"))
    rows = []
    for row in root.iter("{%s}row" % ns["x"]):
        values = []
        for cell in row.findall("x:c", ns):
            value = cell.find("x:v", ns)
            values.append(strings[int(value.text)] if cell.get("t") == "s" and value is not None
                          else value.text if value is not None else "")
        rows.append(values)
    return rows


def embedded_workbook(docx, filename):
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        return archive.read(f"word/embeddings/{filename}")



class GroupExcelEmbedTests(unittest.TestCase):
    def test_reusable_presentation_and_multiple_embedded_workbooks(self):
        from m365_final_config_agents import ReportParagraph, ReportTable
        from m365_final_config_docx import prepare_embedded_tables, table_presentation
        self.assertEqual(table_presentation(ReportTable([("On", "True")] * 5)), "word")
        self.assertEqual(table_presentation(ReportTable([("x",) * 12] * 5,
                                                        tuple(f"Setting {i}" for i in range(12)))), "excel")
        self.assertEqual(table_presentation(ReportTable([("x",)] * 500, ("User",), kind="inventory")), "excel")
        self.assertEqual(table_presentation(ReportTable([("x",) * 10] * 5,
                                                        tuple(f"Field {i}" for i in range(10)),
                                             kind="detail")), "excel")
        small = ReportTable([("Enabled", "True")], ("Setting", "Value"))
        large = ReportTable([(f"user-{i}", "Null") for i in range(100)], ("User", "Status"), kind="inventory")
        wide = ReportTable([tuple(str(i) for i in range(10))] * 5,
                           tuple(f"Field {i}" for i in range(10)), kind="detail")
        blocks, workbooks = prepare_embedded_tables([
            small, ReportParagraph("Table 1. Small settings", style="Caption"),
            large, ReportParagraph("Table 2. Users", style="Caption"),
            wide, ReportParagraph("Table 3. Details", style="Caption")])
        self.assertEqual(len(workbooks), 2)
        self.assertEqual(blocks[1].value, "Table 1. Small settings")
        self.assertEqual(sum(isinstance(item, ReportTable) for item in blocks), 1)
        doc = Document()
        for _, marker, label, _ in workbooks:
            doc.add_paragraph(marker)
            doc.add_paragraph(label)
        memory = io.BytesIO(); doc.save(memory); content = memory.getvalue()
        for filename, marker, label, workbook in workbooks:
            content = embed_excel_workbook(content, workbook, filename=filename,
                                           marker=marker, label_marker=label)
        with zipfile.ZipFile(io.BytesIO(content)) as archive:
            self.assertEqual(len([name for name in archive.namelist()
                                  if name.startswith("word/embeddings/")]), 2)
            for filename, _, _, workbook in workbooks:
                self.assertEqual(archive.read(f"word/embeddings/{filename}"), workbook)
            xml = archive.read("word/document.xml")
            self.assertEqual(xml.count(b"Excel.Sheet.12"), 2)
            self.assertNotIn(b"M365_EXCEL_OBJECT", xml)
            root = ET.fromstring(xml)
            objects = [node for node in root.iter() if node.tag.endswith("}OLEObject")]
            self.assertEqual(len({node.get("ObjectID") for node in objects}), 2)
            self.assertEqual(len({node.get("ShapeID") for node in objects}), 2)
            rel_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            self.assertEqual(len({node.get(rel_attr) for node in objects}), 2)

    def test_multi_sheet_workbook_optional_column_widths(self):
        from group_excel_embed import build_multi_sheet_workbook
        namespace = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

        def widths(workbook):
            with zipfile.ZipFile(io.BytesIO(workbook)) as archive:
                root = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            return [round(float(column.get("width"))) for column in root.findall(".//s:col", namespace)]

        rows = [("=SUM(1,2)", "x")]
        # Three-item sheets keep the existing header-based widths (equal adjacent columns share one <col>);
        # four-item sheets set them explicitly.
        self.assertEqual(widths(build_multi_sheet_workbook((("Sheet", ("id", "identities"), rows),))), [19])
        custom = build_multi_sheet_workbook((("Sheet", ("id", "identities"), rows, (38, 100)),))
        self.assertEqual(widths(custom), [39, 101])
        with zipfile.ZipFile(io.BytesIO(custom)) as archive:
            self.assertNotIn(b"<f>", archive.read("xl/worksheets/sheet1.xml"))
        for bad in ((38,), (38, 500), (38, "100"), "38,100"):
            with self.subTest(widths=bad), self.assertRaises(ValueError):
                build_multi_sheet_workbook((("Sheet", ("id", "identities"), rows, bad),))

    def test_reusable_workbook_types_and_formula_safety(self):
        workbook = build_tabular_workbook(
            ("Text", "Boolean", "Number", "Date", "Missing"),
            [("=HYPERLINK(\"https://example.test\")", False, 42,
              datetime(2026, 12, 2, tzinfo=timezone.utc), None)])
        with zipfile.ZipFile(io.BytesIO(workbook)) as archive:
            sheet = archive.read("xl/worksheets/sheet1.xml")
            self.assertNotIn(b"<f>", sheet)
            self.assertIn(b't="b"', sheet)
            self.assertIn(b"42", sheet)
            self.assertIn(b"Not set", archive.read("xl/sharedStrings.xml"))
            self.assertFalse(any("vba" in name.lower() or "externalLink" in name
                                 for name in archive.namelist()))
        with self.assertRaises(ValueError):
            build_tabular_workbook(("A",), [("x",)] * 2001)

    def test_reusable_workbook_optional_widths_and_number_formats(self):
        namespace = {"s": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        workbook = build_tabular_workbook(("Name", "Count", "Size (GB)"), [("a", 3, 0.0), ("b", 0, 1.5), ("c", "n/a", 2)],
                                          widths=(30, 12, 18), formats=(None, "0", "0.00"))
        with zipfile.ZipFile(io.BytesIO(workbook)) as archive:
            sheet = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            styles = ET.fromstring(archive.read("xl/styles.xml"))
        self.assertEqual([round(float(column.get("width"))) for column in sheet.findall(".//s:col", namespace)],
                         [31, 13, 19])
        codes = {"0": "General", "1": "0", "2": "0.00"}  # built-in number formats, plus the workbook's own
        codes.update({item.get("numFmtId"): item.get("formatCode") for item in styles.iter("{%s}numFmt" % namespace["s"])})
        number_formats = [codes[xf.get("numFmtId")] for xf in styles.find("s:cellXfs", namespace)]
        cells = {cell.get("r"): (cell.get("t"), number_formats[int(cell.get("s", 0))], cell.findtext("s:v", None, namespace))
                 for cell in sheet.iter("{%s}c" % namespace["s"])}
        # The number formats apply to numbers only; valid zeros stay numeric.
        self.assertEqual(cells["B2"], (None, "0", "3"))
        self.assertEqual(cells["B3"], (None, "0", "0"))
        self.assertEqual(cells["C2"], (None, "0.00", "0"))
        self.assertEqual(cells["C3"], (None, "0.00", "1.5"))
        self.assertEqual(cells["C4"], (None, "0.00", "2"))
        self.assertEqual(cells["B4"][0:2], ("s", "General"))
        for bad in ({"widths": (30, 12)}, {"widths": (30, 12, 7)}, {"widths": (30, 12, 18.0)},
                    {"formats": (None, "0")}, {"formats": (None, "0", "0.000")}, {"formats": (None, "@", None)}):
            with self.subTest(**{key: str(value) for key, value in bad.items()}), self.assertRaises(ValueError):
                build_tabular_workbook(("Name", "Count", "Size (GB)"), [("a", 3, 0.0)], **bad)

    def test_offline_graph_projection_is_exact_id_and_fail_closed(self):
        from exchange_config import (ExchangeValidationError, VerifiedExchangeOperator,
                                     graph_group_read_path, project_offline_group_graph_evidence)
        operator = VerifiedExchangeOperator(UUID(int=2), UUID(int=3))
        group_id = str(UUID(int=4))
        self.assertEqual(graph_group_read_path(group_id),
                         f"/v1.0/groups/{group_id}?$select=id,groupTypes,isAssignableToRole,securityEnabled")
        for invalid_id in ("", str(UUID(int=0)), "fixture@example.test"):
            with self.assertRaises(ExchangeValidationError):
                graph_group_read_path(invalid_id)
        rows = [{"groupId": group_id, "groupType": "Microsoft 365",
                 "resourceProvisioningOptions": ["Team"]},
                {"groupId": str(UUID(int=5)), "groupType": "Microsoft 365",
                 "resourceProvisioningOptions": []}]
        response = {group_id: {"status": "captured", "data": {
            "id": group_id, "groupTypes": ["Unified", "DynamicMembership"],
            "isAssignableToRole": None, "securityEnabled": True}}}
        kwargs = {"verified_operator": operator, "evidence_tenant_id": operator.tenant_id,
                  "evidence_operator_id": operator.operator_id}
        result = project_offline_group_graph_evidence(rows, response, **kwargs)
        self.assertEqual(result[0]["graphDynamicMembership"], "True")
        self.assertEqual(result[0]["graphAssignableToRole"], "Null")
        self.assertEqual(result[0]["graphSecurityEnabled"], "True")
        self.assertEqual(result[1]["graphDynamicMembership"], "Not returned")
        self.assertEqual(result[0]["resourceProvisioningOptions"], ["Team"])
        self.assertNotIn("graphDynamicMembership", rows[0])
        static = {group_id: {"status": "captured", "data": {
            "id": group_id, "groupTypes": [], "isAssignableToRole": False,
            "securityEnabled": False}}}
        result = project_offline_group_graph_evidence(rows, static, **kwargs)
        self.assertEqual((result[0]["graphDynamicMembership"], result[0]["graphAssignableToRole"],
                          result[0]["graphSecurityEnabled"]), ("False", "False", "False"))
        invalid = {group_id: {"status": "captured", "data": {
            "id": group_id, "groupTypes": "DynamicMembership",
            "isAssignableToRole": "false", "securityEnabled": None}}}
        result = project_offline_group_graph_evidence(rows, invalid, **kwargs)
        self.assertEqual((result[0]["graphDynamicMembership"], result[0]["graphAssignableToRole"],
                          result[0]["graphSecurityEnabled"]), ("Invalid", "Invalid", "Null"))
        for status, expected in (("permission_denied", "Denied"), ("throttled", "Partial"),
                                 ("timeout", "Partial"), ("partial", "Partial"),
                                 ("not_found", "Not returned")):
            result = project_offline_group_graph_evidence(
                rows, {group_id: {"status": status, "data": None}}, **kwargs)
            self.assertEqual(result[0]["graphDynamicMembership"], expected)
        for malformed in ({"id": str(UUID(int=6)), "groupTypes": []},
                          {"id": group_id, "groupTypes": [], "displayName": "outside allowlist"}):
            with self.assertRaises(ExchangeValidationError):
                project_offline_group_graph_evidence(
                    rows, {group_id: {"status": "captured", "data": malformed}}, **kwargs)
        with self.assertRaises(ExchangeValidationError):
            project_offline_group_graph_evidence(rows, response, **{**kwargs,
                "evidence_operator_id": UUID(int=9)})
        with self.assertRaises(ExchangeValidationError):
            project_offline_group_graph_evidence(rows + [rows[0]], response, **kwargs)
        with self.assertRaises(ExchangeValidationError):
            project_offline_group_graph_evidence(rows, {str(UUID(int=9)): response[group_id]}, **kwargs)
        community = {"pages": [[{"groupId": group_id}], []], "complete": True}
        result = project_offline_group_graph_evidence(rows, {}, communities=community,
                                                      native_mode_confirmed=True, **kwargs)
        self.assertEqual((result[0]["graphIsYammerGroup"], result[1]["graphIsYammerGroup"]),
                         ("True", "False"))
        result = project_offline_group_graph_evidence(rows, {}, communities=community,
                                                      native_mode_confirmed=False, **kwargs)
        self.assertEqual(result[1]["graphIsYammerGroup"], "Unknown")
        with zipfile.ZipFile(io.BytesIO(build_groups_workbook(result))) as archive:
            self.assertIn(b"Dynamic membership", archive.read("xl/sharedStrings.xml"))

    @staticmethod
    def _has_teams_cell(workbook):
        with zipfile.ZipFile(io.BytesIO(workbook)) as archive:
            ns = {"x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
            strings = ["".join(item.itertext()) for item in ET.fromstring(
                archive.read("xl/sharedStrings.xml")).findall("x:si", ns)]
            sheet = ET.fromstring(archive.read("xl/worksheets/sheet1.xml"))
            cell = sheet.find(".//x:c[@r='L2']", ns)
            value = cell.find("x:v", ns)
            return strings[int(value.text)] if cell.get("t") == "s" else value.text

    def test_has_teams_is_true_only_for_explicit_validated_team(self):
        from exchange_config import (GROUP_COMMANDS, VerifiedExchangeOperator,
                                     normalize_group_results)

        operator = VerifiedExchangeOperator(UUID(int=2), UUID(int=3))
        captured = "2026-12-01T01:00:00Z"
        base = {"ExternalDirectoryObjectId": str(UUID(int=4)), "DisplayName": "Fixture group",
                "Alias": "fixture", "PrimarySmtpAddress": "fixture@example.test",
                "EmailAddresses": [], "IsDirSynced": False,
                "WhenCreatedUTC": "2025-01-02T03:04:05Z", "Notes": None, "AccessType": "Private",
                "IsMembershipDynamic": False}

        def collect(value, *, present=True, status="captured"):
            rows = [] if status in {"permission_denied", "empty"} else [dict(base)]
            if rows and present:
                rows[0]["ResourceProvisioningOptions"] = value
            sources = {command: {"capturedAt": captured, "records": []} for command in GROUP_COMMANDS}
            sources["Get-UnifiedGroup"]["records"] = rows
            statuses = {command: "empty" for command in GROUP_COMMANDS}
            statuses["Get-UnifiedGroup"] = status
            result = next(item for item in normalize_group_results(
                sources, statuses, verified_operator=operator).results
                if item.command == "Get-UnifiedGroup")
            cell = self._has_teams_cell(build_groups_workbook(result.records)) if result.records else None
            return result, cell

        # Only an explicit Team value establishes True; nothing establishes False.
        for source, expected in ((["Team"], "True"), (["Other"], "Unknown"),
                                 ([], "Unknown"), (None, "Unknown"),
                                 ("Team", "Unknown"),
                                 ([{"invalidType": True}], "Unknown")):
            with self.subTest(source=source):
                result, cell = collect(source)
                self.assertEqual(cell, expected)
                self.assertNotIn("hasTeams", result.records[0])
                self.assertEqual(result.status, "partial" if source == "Team" or isinstance(source, list)
                                 and source and not all(isinstance(item, str) for item in source) else "captured")
        missing, cell = collect(None, present=False)
        self.assertEqual(cell, "Unknown")
        self.assertIn("ResourceProvisioningOptions (1)", missing.coverage)
        denied, cell = collect(None, status="permission_denied")
        self.assertIsNone(cell)
        self.assertEqual(denied.status, "permission_denied")
        empty, cell = collect(None, status="empty")
        self.assertIsNone(cell)
        self.assertEqual(empty.status, "empty")
        partial, cell = collect(["Team"], status="partial")
        self.assertEqual((partial.status, cell), ("partial", "True"))

    def test_workbook_schema_and_missing_values(self):
        data = build_groups_workbook([{"displayName": "=SYNTHETIC()", "primarySmtpAddress": "group@example.test",
                                      "alias": "", "emailAddresses": [],
                                      "isDirSynced": False,
                                      "createdAt": None}],
                                    coverage=[("Get-DistributionGroup", "Partial", "1", "Partial synthetic collection")])
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            self.assertFalse(any("vba" in name.lower() for name in archive.namelist()))
            self.assertFalse(any("externalLink" in name or "hyperlink" in name for name in archive.namelist()))
            self.assertNotIn(b"<f>", archive.read("xl/worksheets/sheet1.xml"))
            shared = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            strings = ["".join(node.itertext()) for node in shared]
            self.assertEqual(strings[:len(COLUMNS)], [name for name, _ in COLUMNS])
            self.assertIn("Not set", strings)
            self.assertIn("Not available", strings)
            # Columns without any supported source are gone, with their notes; no collection wording is left.
            for text in ("IsYammerGroup", "IsPLCGroup", "CreatedByAppId", "Assignable to roles", "Unsupported",
                         "Not collected", "Not returned", "Null"):
                self.assertNotIn(text, strings)
            self.assertNotIn("approved information", " ".join(strings))
            self.assertIn("False", strings)
            self.assertIn("None", strings)
            self.assertNotIn("Empty list", strings)
            self.assertNotIn("Empty string", strings)
            self.assertNotIn("Partial synthetic collection", strings)

    def test_embedded_package_relationship_and_integrity(self):
        source = Document()
        source.add_heading("Groups", 1)
        source.add_paragraph("GROUPS_WORKBOOK_OBJECT")
        source.add_paragraph("GROUPS_WORKBOOK_LABEL")
        buffer = io.BytesIO()
        source.save(buffer)
        workbook = build_groups_workbook([])
        result = embed_groups_workbook(buffer.getvalue(), workbook)
        another = embed_groups_workbook(buffer.getvalue(), workbook)
        self.assertEqual(len(Document(io.BytesIO(result)).paragraphs), 3)
        self.assertEqual(Document(io.BytesIO(result)).paragraphs[-1].text.strip(), "Groups.xlsx")
        with zipfile.ZipFile(io.BytesIO(result)) as archive:
            self.assertEqual(archive.read("word/embeddings/Groups.xlsx"), workbook)
            self.assertFalse(any("vbaProject" in name for name in archive.namelist()))
            icon = archive.read("word/media/groups_excel_icon.emf")
            self.assertNotIn("Groups.xlsx".encode("utf-16le"), icon)
            self.assertNotIn("GroupData.xlsx".encode("utf-16le"), icon)
            self.assertNotIn("exel test.xlsx".encode("utf-16le"), icon)
            relationships = ET.fromstring(archive.read("word/_rels/document.xml.rels"))
            targets = {item.get("Id"): item.get("Target") for item in relationships}
            root = ET.fromstring(archive.read("word/document.xml"))
            obj = root.find(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}object")
            ole = next(item for item in obj.iter() if item.tag.endswith("}OLEObject"))
            shape = next(item for item in obj.iter() if item.tag.endswith("}shape"))
            image = next(item for item in obj.iter() if item.tag.endswith("}imagedata"))
            rel_id = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
            self.assertEqual(targets[ole.get(rel_id)], "embeddings/Groups.xlsx")
            self.assertEqual(targets[image.get(rel_id)], "media/groups_excel_icon.emf")
            self.assertEqual(ole.get("ProgID"), "Excel.Sheet.12")
            self.assertEqual(ole.get("ShapeID"), shape.get("id"))
            self.assertEqual(shape.get("type"), "#_x0000_t75")
            # Cropped to the visible icon: same width, height reduced by the cropped fraction (no distortion).
            self.assertEqual(shape.get("style"), "width:76.15pt;height:24.08pt")
            self.assertEqual((image.get("croptop"), image.get("cropbottom")), ("2621f", "30802f"))
            self.assertEqual(len([item for item in obj.iter() if item.tag.endswith("}f")]), 12)
            object_id = ole.get("ObjectID")
            anchor_id = obj.get("{http://schemas.microsoft.com/office/word/2010/wordml}anchorId")
            self.assertTrue(any(item.get("Extension") == "emf" and item.get("ContentType") == "image/x-emf"
                                for item in ET.fromstring(archive.read("[Content_Types].xml"))))
        with zipfile.ZipFile(io.BytesIO(another)) as archive:
            root = ET.fromstring(archive.read("word/document.xml"))
            obj = root.find(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}object")
            second_ole = next(item for item in obj.iter() if item.tag.endswith("}OLEObject"))
            second_shape = next(item for item in obj.iter() if item.tag.endswith("}shape"))
            self.assertNotEqual(object_id, second_ole.get("ObjectID"))
            self.assertNotEqual(shape.get("id"), second_shape.get("id"))
            self.assertNotEqual(anchor_id, obj.get("{http://schemas.microsoft.com/office/word/2010/wordml}anchorId"))

    def test_rejects_bad_marker_and_record_limit(self):
        self.assertRaises(ValueError, build_groups_workbook, [{}] * 2001)
        source = Document()
        buffer = io.BytesIO()
        source.save(buffer)
        self.assertRaises(ValueError, embed_groups_workbook, buffer.getvalue(), build_groups_workbook([]))

    def test_shared_report_groups_only_and_mixed_embedding(self):
        import entra_api
        import m365_doc_styles
        import m365_final_config_agents
        import m365_final_config_docx
        from exchange_config import (GROUPS, GROUP_COMMANDS, LIVE_MAIL_FLOW_SOURCE,
                                     ExchangeSnapshot, ExchangeSourceResult, build_exchange_section)

        when = datetime(2026, 12, 1, 1, tzinfo=timezone.utc)
        tenant = UUID("00000000-0000-0000-0000-000000000002")
        rows = ({"id": "fixture-group-1", "displayName": "Synthetic Group",
                 "groupType": "Microsoft 365", "isDirSynced": False, "createdAt": None,
                 "resourceProvisioningOptions": ["Team"]},)
        source_results = tuple(ExchangeSourceResult(
            GROUPS, command, LIVE_MAIL_FLOW_SOURCE, when,
            "captured" if index == 1 else "empty", rows if index == 1 else (), None,
            "Synthetic coverage; no tenant was queried.",
        ) for index, command in enumerate(GROUP_COMMANDS))
        snapshot = ExchangeSnapshot("exchange", tenant, source_results, tenant)
        exchange = build_exchange_section(snapshot, embed_group_workbook=True)
        workbook = entra_api.exchange_groups_workbook(exchange)
        self.assertIsNotNone(workbook)
        self.assertEqual(self._has_teams_cell(workbook), "True")
        entra = m365_final_config_agents.ServiceSection(
            "entra", "Microsoft Entra ID", (),
            m365_final_config_agents.CollectionSource("Synthetic fixture", "No tenant was queried."),
        )
        for services in ([exchange], [entra, exchange]):
            with self.subTest(mixed=len(services) == 2), patch(
                "m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture"),
            ):
                data = m365_final_config_docx.build_m365_report(
                    "Fixture Project", "Fixture Client", str(tenant), services,
                    group_workbook=workbook,
                )
                document = Document(io.BytesIO(data))
                paragraphs = [p.text.strip() for p in document.paragraphs]
                self.assertIn("Detailed Group Inventory", paragraphs)
                self.assertIn("Groups.xlsx", paragraphs)
                self.assertGreater(paragraphs.index("Groups.xlsx"), paragraphs.index("Detailed Group Inventory"))
                self.assertFalse(any(table.cell(0, 0).text in ("Group name", "Group")
                                     for table in document.tables))
                self.assertFalse(any("Double-click" in p.text or "Download the DOCX" in p.text
                                     for p in document.paragraphs))
                with zipfile.ZipFile(io.BytesIO(data)) as archive:
                    self.assertEqual(archive.read("word/embeddings/Groups.xlsx"), workbook)
                    xml = archive.read("word/document.xml")
                    self.assertEqual(xml.count(b"Excel.Sheet.12"), 1)
                    self.assertIn(b'<w:tab w:pos="760" w:val="center"/>', xml)
                    self.assertNotIn(b"GROUPS_WORKBOOK_LABEL", xml)
                    self.assertNotIn("Groups.xlsx".encode("utf-16le"),
                                     archive.read("word/media/groups_excel_icon.emf"))
        self.assertIsNone(entra_api.exchange_groups_workbook(entra))
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            unrelated = m365_final_config_docx.build_m365_report(
                "Fixture Project", "Fixture Client", str(tenant), [entra],
            )
        with zipfile.ZipFile(io.BytesIO(unrelated)) as archive:
            self.assertFalse(any(name.startswith("word/embeddings/") for name in archive.namelist()))


if __name__ == "__main__":
    unittest.main()
