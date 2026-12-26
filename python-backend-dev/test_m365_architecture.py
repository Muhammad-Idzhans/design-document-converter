"""Microsoft 365 document generation architecture: module boundaries, the M365_FINAL_CONFIG_DOCUMENT.md workspace,
Pandoc input, and AI overview integration. Offline only: no tenant, DNS or AI provider is contacted."""
import test_offline  # noqa: F401  (first: keeps tests offline)
import importlib.util
import json
import os
import subprocess
import sys
import tempfile
import threading
import unittest
from contextlib import redirect_stdout
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import StringIO
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from unittest.mock import Mock, patch

from docx import Document
from docx.table import Table

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": ""}
with patch.dict("os.environ", ENV):
    import chat_request
    import config
    import entra_api
    import task_manager
    import m365_doc_styles
    import m365_final_config_agents as agents
    import m365_final_config_docx as m365_docx

HERE = Path(__file__).parent
TENANT = "12345678-0000-0000-0000-000000000000"
TASK = "entra-" + "a" * 32
CAPTURED = datetime(2026, 12, 10, tzinfo=timezone.utc)
SECTIONS = [
    ("Security Defaults", "", {"status": "captured", "message": None,
                               "data": {"isEnabled": True, "description": "Deterministic value | 42"}}),
    ("Conditional Access Policies", "Policy", {"status": "captured", "message": None, "data": {
        "id": "12345678-0000-0000-0000-000000000001", "displayName": "Require MFA for admins", "state": "enabled"}}),
]
OVERVIEWS = {
    "Executive Summary": "A dated configuration record gives administrators a shared reference across the "
                         "selected Microsoft 365 services.",
    "Document Objective": "Administrators use the record to support daily operations and to assess proposed changes.",
    "Microsoft Entra ID": "Microsoft Entra ID provides identity and access management for Microsoft 365.",
    "Security Defaults": "Security Defaults provide a baseline set of identity protections for an organisation.",
    "Conditional Access Policies": "Conditional Access policies evaluate sign-in signals before access is granted.",
}


def paragraphs(document):
    return [(p.style.name, p.text) for p in Document(BytesIO(document)).paragraphs]


class Spy:
    """Records each Pandoc call and the Markdown file it reads, then runs the real converter."""

    def __init__(self, fail=None):
        self.calls, self.fail, self.real = [], fail, subprocess.run

    def __call__(self, args, **kwargs):
        path = Path(args[-1])
        self.calls.append({"args": args, "kwargs": kwargs, "path": path, "exists": path.is_file(),
                           "markdown": path.read_text(encoding="utf-8")})
        if self.fail:
            raise self.fail
        return self.real(args, **kwargs)


def render(overviews=None, *, spy=None, task_id=TASK):
    with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")), \
            patch("m365_doc_styles.subprocess.run", side_effect=spy or Spy()):
        return m365_docx.build_report("Configuration baseline", "Contoso", TENANT, CAPTURED, SECTIONS,
                                      overviews=overviews, task_id=task_id)


class SharedTableFormatter(unittest.TestCase):
    def test_large_table_reuses_the_complete_cell_list(self):
        doc = Document()
        table = doc.add_table(rows=1, cols=3)
        for cell, value in zip(table.rows[0].cells, ("No", "Description", "Configuration Status")):
            cell.text = value
        for _ in range(120):
            table.add_row()

        original_cells = Table._cells.fget
        calls = 0

        def counted_cells(instance):
            nonlocal calls
            calls += 1
            return original_cells(instance)

        with patch.object(Table, "_cells", property(counted_cells)):
            m365_doc_styles.fix_tables(doc)

        # One full-table build per layout phase, plus a few first-row inspections.
        self.assertLess(calls, 20)
        self.assertEqual(len(table.rows), 121)
        self.assertTrue(table.rows[0]._tr.xpath("./w:trPr/w:tblHeader"))

    def test_header_removal_and_merged_cells_keep_their_layout(self):
        doc = Document()
        horizontal = doc.add_table(rows=1, cols=2)
        horizontal.cell(0, 0).text = "Field"
        horizontal.cell(0, 1).text = "Detail"
        for label, value in (("Total user", "5"), ("Shared", "Example")):
            row = horizontal.add_row()
            row.cells[0].text = label
            row.cells[1].text = value
        merged = doc.add_table(rows=2, cols=3)
        merged.rows[0].cells[0].text = "No"
        merged.rows[0].cells[1].text = "Description"
        merged.rows[0].cells[2].text = "Configuration Status"
        merged.rows[1].cells[1].merge(merged.rows[1].cells[2]).text = "Merged note"

        m365_doc_styles.fix_tables(doc)

        self.assertEqual(len(horizontal.rows), 2)
        self.assertEqual(horizontal.cell(0, 0).text, "Total user")
        self.assertEqual(horizontal.cell(1, 0).text, "Shared")
        self.assertEqual(merged.cell(1, 1).text, "Merged note")
        self.assertTrue(merged.rows[1]._tr.xpath("./w:tc[2]/w:tcPr/w:gridSpan[@w:val='2']"))


class ModuleBoundaries(unittest.TestCase):
    def run_python(self, code):
        env = {**os.environ, **ENV, "PYTHONIOENCODING": "utf-8"}
        return subprocess.run([sys.executable, "-c", code], cwd=HERE, env=env, capture_output=True, text=True,
                              timeout=120)

    def test_each_module_imports_first_without_circular_imports(self):
        for module in ("m365_final_config_agents", "m365_doc_styles", "m365_final_config_docx", "entra_api"):
            with self.subTest(module=module):
                result = self.run_python(f"import {module}")
                self.assertEqual(result.returncode, 0, result.stderr[-2000:])

    def test_dependencies_point_one_way(self):
        result = self.run_python(
            "import sys, m365_final_config_agents; print(sorted(m for m in sys.modules if m.startswith('m365_')))")
        self.assertEqual(result.returncode, 0, result.stderr[-2000:])
        self.assertEqual(result.stdout.split("\n")[-2], "['m365_final_config_agents']")
        result = self.run_python(
            "import sys, m365_doc_styles; print(sorted(m for m in sys.modules if m.startswith('m365_')))")
        self.assertEqual(result.stdout.split("\n")[-2], "['m365_doc_styles', 'm365_final_config_agents']")

    def test_obsolete_renderer_is_removed_and_public_contracts_remain(self):
        self.assertIsNone(importlib.util.find_spec("entra_report"))
        self.assertIs(entra_api.build_report, m365_docx.build_report)
        self.assertIs(entra_api.build_m365_report, m365_docx.build_m365_report)
        self.assertIs(entra_api.entra_service_section, agents.entra_service_section)
        for name in ("report_blocks", "build_markdown", "markdown_literal", "ServiceSection", "ReportCategory"):
            self.assertTrue(hasattr(agents, name), name)
        for name in ("convert_markdown_file", "format_converted_body", "apply_typography", "apply_page_numbering"):
            self.assertTrue(hasattr(m365_doc_styles, name), name)
        for name in ("add_contents", "cache_toc_pages", "prepare_embedded_tables", "add_cover", "add_document_control"):
            self.assertTrue(hasattr(m365_docx, name), name)


class UploadRoot(unittest.TestCase):
    """Each test runs against its own temporary config.UPLOAD_DIR."""

    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.upload = Path(folder.name) / "api_uploads"
        self.upload.mkdir()
        patcher = patch.object(config, "UPLOAD_DIR", self.upload)
        patcher.start()
        self.addCleanup(patcher.stop)
        self.root = self.upload / m365_docx.WORKSPACE_ROOT


class MarkdownWorkspace(UploadRoot):
    def test_markdown_file_is_written_read_by_pandoc_and_removed(self):
        spy = Spy()
        document = render(spy=spy)
        self.assertEqual(len(spy.calls), 1)
        call = spy.calls[0]
        self.assertTrue(call["exists"])
        # OUTPUT_DIR/api_uploads/entra-m365-workspaces/<task_id>/M365_FINAL_CONFIG_DOCUMENT.md
        self.assertEqual(call["path"], self.root / TASK / "M365_FINAL_CONFIG_DOCUMENT.md")
        # Pandoc reads the file named on its command line, through the allow-list filter, with no standard input.
        self.assertEqual(call["args"][-1], str(call["path"].resolve()))
        self.assertIn(f"--lua-filter={m365_doc_styles.MARKDOWN_FILTER}", call["args"])
        self.assertNotIn("input", call["kwargs"])
        self.assertIs(call["kwargs"]["stdin"], subprocess.DEVNULL)
        # UTF-8 Markdown with every value literal-encoded.
        self.assertIn(agents.markdown_literal("Deterministic value | 42"), call["markdown"])
        self.assertNotIn("Deterministic value | 42", call["markdown"])
        self.assertFalse(call["path"].parent.exists())
        self.assertEqual(list(self.root.iterdir()), [])
        self.assertIn("Deterministic value | 42",
                      [c.text for t in Document(BytesIO(document)).tables for r in t.rows for c in r.cells])

    def test_workspace_is_removed_when_pandoc_fails(self):
        spy = Spy(fail=subprocess.CalledProcessError(1, "pandoc", stderr=b"Private diagnostic"))
        with self.assertRaises(RuntimeError) as caught:
            render(spy=spy)
        self.assertNotIn("Private diagnostic", str(caught.exception))
        self.assertFalse(spy.calls[0]["path"].parent.exists())
        self.assertEqual(list(self.root.iterdir()), [])

    def test_workspace_is_removed_when_document_formatting_fails(self):
        with patch("m365_final_config_docx.convert_markdown_file", side_effect=ValueError("format failure")), \
                self.assertRaises(ValueError):
            render()
        self.assertEqual(list(self.root.iterdir()), [])

    def test_each_generation_uses_its_own_workspace(self):
        spy = Spy()
        render(spy=spy, task_id=TASK)
        render(spy=spy, task_id="entra-" + "b" * 32)
        render(spy=spy, task_id="../not-a-task")
        render(spy=spy, task_id=None)
        folders = [call["path"].parent for call in spy.calls]
        self.assertEqual(len(set(folders)), 4)
        self.assertEqual(folders[1], self.root / ("entra-" + "b" * 32))
        # An unrecognised task label is never placed in the path: a random name under the same root is used.
        for folder in folders[2:]:
            self.assertEqual(folder.parent, self.root)
            self.assertRegex(folder.name, r"^[0-9a-f]{32}$")
        self.assertTrue(all(not folder.exists() for folder in folders))

    def test_an_existing_workspace_is_never_shared_or_overwritten(self):
        existing = self.root / TASK
        existing.mkdir(parents=True)
        (existing / "M365_FINAL_CONFIG_DOCUMENT.md").write_text("other generation", encoding="utf-8")
        with self.assertRaises(FileExistsError):
            render()
        self.assertEqual((existing / "M365_FINAL_CONFIG_DOCUMENT.md").read_text(encoding="utf-8"), "other generation")

    def test_markdown_file_is_created_exclusively(self):
        with m365_docx.generation_workspace(TASK) as workspace:
            path = agents.write_markdown_file([agents.ReportParagraph("Café 中文")], workspace)
            self.assertEqual(path.read_text(encoding="utf-8"), agents.markdown_literal("Café 中文") + "\n")
            with self.assertRaises(FileExistsError):
                agents.write_markdown_file([agents.ReportParagraph("Other")], workspace)
        self.assertFalse(Path(workspace).exists())

    def test_azure_task_folders_and_routes_are_not_affected(self):
        azure = self.upload / "dev-0123456789ab"
        azure.mkdir()
        (azure / "FINAL_CONFIG_DOCUMENT.md").write_text("azure markdown", encoding="utf-8")
        (azure / "azure_resources.json").write_text("{}", encoding="utf-8")
        seen = []

        class Watch(Spy):
            def __call__(inner, args, **kwargs):
                # While Pandoc runs, nothing is placed in UPLOAD_DIR/<task_id>/, which Azure's thumbnail route
                # serves without an ownership check.
                seen.append(sorted(path.name for path in self.upload.iterdir()))
                seen.append((self.upload / TASK).exists())
                return super().__call__(args, **kwargs)

        render(spy=Watch())
        self.assertEqual(seen, [sorted(["dev-0123456789ab", m365_docx.WORKSPACE_ROOT]), False])
        self.assertEqual(sorted(path.name for path in azure.iterdir()), ["FINAL_CONFIG_DOCUMENT.md",
                                                                         "azure_resources.json"])
        self.assertEqual((azure / "FINAL_CONFIG_DOCUMENT.md").read_text(encoding="utf-8"), "azure markdown")
        # Azure's task delete and cleanup refuse "entra-" names, so the shared workspace root cannot be removed
        # through them; Azure task IDs never start with "entra-".
        self.assertTrue(task_manager.is_entra_task(m365_docx.WORKSPACE_ROOT))
        self.assertIsNone(task_manager.get_task(m365_docx.WORKSPACE_ROOT))

    def test_workspace_root_follows_output_dir(self):
        with tempfile.TemporaryDirectory() as output:
            code = ("import m365_final_config_docx as d; "
                    f"w = d.generation_workspace({TASK!r}); path = w.__enter__(); print(path); w.__exit__(None, None, None); "
                    "print(path.exists())")
            env = {**os.environ, **ENV, "OUTPUT_DIR": output, "PYTHONIOENCODING": "utf-8"}
            result = subprocess.run([sys.executable, "-c", code], cwd=HERE, env=env, capture_output=True, text=True,
                                    timeout=120)
            self.assertEqual(result.returncode, 0, result.stderr[-2000:])
            lines = result.stdout.strip().splitlines()
            self.assertEqual(Path(lines[-2]), Path(output) / "api_uploads" / "entra-m365-workspaces" / TASK)
            self.assertEqual(lines[-1], "False")


class MarkdownFilter(unittest.TestCase):
    """The allow-list filter used in place of Pandoc's --sandbox: the report's own elements pass, anything else stops
    the conversion before Pandoc can read or fetch a resource."""

    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name)

    def convert(self, markdown):
        path = self.folder / "report.md"
        path.write_text(markdown, encoding="utf-8")
        return m365_doc_styles.convert_markdown_file(path)

    def web_server(self):
        requests = []

        class Handler(BaseHTTPRequestHandler):
            def do_GET(handler):
                requests.append(handler.path)
                handler.send_response(200)
                handler.end_headers()

            def log_message(handler, *args):
                pass

        server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        threading.Thread(target=server.serve_forever, daemon=True).start()
        self.addCleanup(server.server_close)
        self.addCleanup(server.shutdown)
        return f"http://127.0.0.1:{server.server_port}/resource", requests

    def test_report_elements_and_encoded_values_are_converted(self):
        value = "![a](/etc/hostname) <img src=x> `<w:br/>`{=openxml} [b](http://127.0.0.1/c) --- % $x$"
        encoded = agents.markdown_literal(value)
        document = self.convert(f"# Title\n\n{encoded}\n\n- item\n\n| Setting | Value |\n|---|---|\n| a | {encoded} |\n")
        self.assertEqual([p.text for p in document.paragraphs], ["Title", value, "item"])
        self.assertEqual(document.tables[0].cell(1, 1).text, value)
        self.assertEqual(len(document.inline_shapes), 0)

    def test_anything_else_is_refused_without_reading_or_fetching_it(self):
        url, requests = self.web_server()
        secret = self.folder / "secret.txt"
        secret.write_text("not for the report", encoding="utf-8")
        local = secret.as_posix()
        refused = {
            "local image": f"![a]({local})", "web image": f"![a]({url})", "reference image": f"![a][r]\n\n[r]: {url}",
            "image in a table cell": f"| h |\n|---|\n| ![a]({url}) |",
            "image in a table header": f"| ![a]({url}) |\n|---|\n| v |", "image in a heading": f"# t ![a]({url})",
            "image in a footnote": f"x[^1]\n\n[^1]: ![a]({url})", "metadata": "---\ntitle: plain\n---\n\nbody",
            "metadata image": f"---\ntitle: '![a]({url})'\n---\n\nbody", "title block": "% Title\n\nbody",
            "raw block": "```{=openxml}\n<w:p/>\n```", "raw inline": "a `<w:br/>`{=openxml}", "link": f"[a]({url})",
            "div": "::: {custom-style=\"X\"}\na\n:::", "heading attributes": "# t {custom-style=\"X\"}",
            "code": "`a`", "code block": "```\na\n```", "math": "$a$", "emphasis": "**a**", "numbered list": "1. a",
        }
        for label, markdown in refused.items():
            with self.subTest(label), self.assertRaisesRegex(RuntimeError, "Pandoc conversion failed"):
                self.convert(markdown)
        self.assertEqual(requests, [])

    def test_a_missing_or_altered_filter_stops_the_conversion(self):
        approved = m365_doc_styles.MARKDOWN_FILTER.read_bytes()
        altered = self.folder / "m365_allow.lua"
        for label, content in (("missing", None), ("empty", b""), ("truncated", approved[:200]),
                               ("edited", approved + b"-- edited\n"), ("not Lua", b"this is not Lua (")):
            if content is None:
                altered.unlink(missing_ok=True)
            else:
                altered.write_bytes(content)
            with self.subTest(label), patch.object(m365_doc_styles, "MARKDOWN_FILTER", altered), \
                    self.assertRaisesRegex(RuntimeError, "Pandoc conversion failed"):
                self.convert("plain")
        # The same file with either line ending is the approved one.
        for content in (approved.replace(b"\r\n", b"\n"), approved.replace(b"\r\n", b"\n").replace(b"\n", b"\r\n")):
            altered.write_bytes(content)
            with patch.object(m365_doc_styles, "MARKDOWN_FILTER", altered):
                self.assertEqual([p.text for p in self.convert("plain").paragraphs], ["plain"])


class OverviewIntegration(UploadRoot):
    def test_ai_prose_appears_in_markdown_and_docx_without_changing_facts(self):
        spy = Spy()
        document = render(OVERVIEWS, spy=spy)
        markdown = spy.calls[0]["markdown"]
        for value in OVERVIEWS.values():
            self.assertIn(agents.markdown_literal(value), markdown)
        rows = paragraphs(document)
        texts = [text for _, text in rows]
        for label, value in OVERVIEWS.items():
            if label != "Document Objective":  # joined to the deterministic first sentence, checked below
                self.assertIn(("Body Text", value), rows)
        # Deterministic tenant facts stay; AI prose is placed in the existing sections only.
        first = texts.index("This Final Configuration document provides an overview of the Microsoft 365 "
                            "environment for Contoso as part of Configuration baseline.")
        self.assertEqual(texts[first + 1], OVERVIEWS["Executive Summary"])
        self.assertIn("The objective of this document is to provide a reference for the Microsoft 365 configurations "
                      "implemented within Contoso. " + OVERVIEWS["Document Objective"], texts)
        service = next(i for i, (style, text) in enumerate(rows) if style == "Heading 1" and text == "3 Microsoft Entra ID")
        self.assertEqual(texts[service + 1], OVERVIEWS["Microsoft Entra ID"])
        # The AI overview is not followed by a repetitive fixed "Below are..." introduction.
        self.assertEqual(rows[service + 2][0], "Heading 2")
        policies = rows.index(("Heading 2", "3.2 Conditional Access Policies"))
        self.assertEqual(texts[policies + 1], OVERVIEWS["Conditional Access Policies"])
        self.assertFalse(any(text.startswith("Below are") for text in texts))
        # The fallback paragraphs are replaced, not repeated; the hierarchy and TOC are unchanged.
        self.assertNotIn(agents.EXECUTIVE_SUMMARY_FALLBACK, texts)
        self.assertFalse(any(agents.DOCUMENT_OBJECTIVE_FALLBACK in text for text in texts))
        headings = [text for style, text in rows if style.startswith("Heading")]
        baseline = [text for style, text in paragraphs(render()) if style.startswith("Heading")]
        self.assertEqual(headings, baseline)
        cells = [c.text for t in Document(BytesIO(document)).tables for r in t.rows for c in r.cells]
        self.assertIn("Deterministic value | 42", cells)
        self.assertIn("3.2.1 Require MFA for admins", texts)

    def test_without_ai_the_deterministic_wording_is_used(self):
        texts = [text for _, text in paragraphs(render())]
        self.assertIn(agents.EXECUTIVE_SUMMARY_FALLBACK, texts)
        self.assertIn("The objective of this document is to provide a reference for the Microsoft 365 configurations "
                      "implemented within Contoso. " + agents.DOCUMENT_OBJECTIVE_FALLBACK, texts)
        # Overview fallbacks describe the record itself; Appendix A is not discussed in overview prose.
        self.assertFalse(any(text.startswith("The objective of this document") and "Appendix" in text for text in texts))
        for value in OVERVIEWS.values():
            self.assertNotIn(value, texts)

    def test_mixed_service_report_places_each_service_overview(self):
        category = agents.ReportCategory("future:policy", "Future Policies",
                                         (("", {"status": "captured", "data": {"enabled": True}}),),
                                         overview="Future policies describe a synthetic configuration area.")
        future = agents.ServiceSection("future", "Example Service", (category,),
                                       agents.CollectionSource("Fixture", "Synthetic configuration."))
        entra = agents.entra_service_section("Contoso", CAPTURED, SECTIONS, OVERVIEWS)
        overviews = {**OVERVIEWS, "Example Service": "Example Service is a synthetic service used in this fixture."}
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")):
            document = m365_docx.build_m365_report("Configuration baseline", "Contoso", TENANT, [entra, future],
                                                   overviews=overviews, task_id=TASK)
        rows = paragraphs(document)
        texts = [text for _, text in rows]
        example = rows.index(("Heading 1", "4 Example Service"))
        self.assertEqual(texts[example + 1], overviews["Example Service"])
        self.assertEqual(rows[example + 2], ("Heading 2", "4.1 Future Policies"))
        self.assertEqual(texts[example + 3], category.overview)
        doc = Document(BytesIO(document))
        self.assertEqual(doc.element.body.xpath(".//w:hyperlink/@w:anchor"),
                         doc.element.body.xpath(".//w:bookmarkStart/@w:name"))

    def test_untrusted_prose_is_validated(self):
        valid = "Conditional Access policies evaluate sign-in signals before access is granted."
        self.assertEqual(agents.overview_text("  " + valid.replace(" ", "\n ", 2) + " "), valid)
        for value in (None, 42, "Too short.", "x" * 901 + ".", "# Heading text that is long enough to pass.",
                      "See https://learn.microsoft.com for the details of this configuration area.",
                      "| Setting | Value | appears as a Markdown table row in this sentence.",
                      "Contact admin@contoso.com about this configuration area of the service.",
                      "Policy 12345678-0000-0000-0000-000000000001 controls access to the service.",
                      "This setting is enabled for every user in the organisation today.",
                      "Values were retrieved through Microsoft Graph for the purpose of this record.",
                      "We recommend reviewing this configuration area on a regular basis now.",
                      "Run `Get-Policy` to inspect the configuration area of this service.",
                      "One. Two. Three. Four. Five sentences are too many for an overview here.",
                      "A sentence without closing punctuation that is otherwise long enough",
                      "Control characters \x07 are not accepted in a document overview sentence."):
            with self.subTest(value=value):
                self.assertIsNone(agents.overview_text(value))
        payload = lambda content, reason="stop": {"choices": [{"finish_reason": reason, "message": {"content": content}}]}
        labels = ("Executive Summary", "Security Defaults")
        self.assertEqual(agents.parse_m365_overviews(payload(json.dumps({"Security Defaults": valid})), labels),
                         {"Security Defaults": valid})
        self.assertEqual(agents.parse_m365_overviews(payload(json.dumps({"Security Defaults": valid}), "length"),
                                                     labels), {})
        self.assertEqual(agents.parse_m365_overviews(payload(json.dumps([valid])), labels), {})
        self.assertEqual(agents.parse_m365_overviews(payload(json.dumps({"Unexpected": valid})), labels), {})
        self.assertEqual(agents.parse_m365_overviews(payload(json.dumps({"Executive Summary": "y" * 1101 + "."})),
                                                     labels), {})

    def test_request_sends_approved_labels_only(self):
        response = Mock(status_code=200)
        response.json.return_value = {"choices": [{"finish_reason": "stop", "message": {"content": json.dumps(
            {"Security Defaults": OVERVIEWS["Security Defaults"], "Executive Summary": "# Not prose"})}}],
            "usage": {"prompt_tokens": 30, "completion_tokens": 12}}
        with patch.multiple(agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid", AGENT_OPENAI_KEY="fixture-key"), \
                patch("m365_final_config_agents.requests.post", return_value=response) as post:
            overviews, metrics, standard = entra_api.generate_entra_overviews(("Security Defaults", "Mail Flow Settings"))
            # Stage B (D5): one request per selected service; the document labels go with the first service.
            sent = sorted((json.loads(call.kwargs["json"]["messages"][1]["content"]) for call in post.call_args_list),
                          key=len, reverse=True)
            self.assertEqual(sent, [["Executive Summary", "Document Objective", "Microsoft Entra ID", "Security Defaults"],
                                    ["Exchange Online", "Mail Flow Settings"]])
            for call in post.call_args_list:
                self.assertEqual(call.kwargs["allow_redirects"], False)
                self.assertEqual(call.kwargs["json"]["response_format"], {"type": "json_object"})
                self.assertLessEqual(call.kwargs["json"]["max_tokens"], 3000)
            # Invalid prose is dropped; usage is kept for cost tracking.
            self.assertEqual(overviews, {"Security Defaults": OVERVIEWS["Security Defaults"]})
            self.assertEqual(metrics, {"llm_tokens_prompt": 60, "llm_tokens_completion": 24})
            self.assertTrue(standard)
            post.reset_mock()
            self.assertEqual(entra_api.generate_entra_overviews(("Security Defaults", "Contoso private label")),
                             ({}, None, False))
            post.assert_not_called()
        with patch("m365_final_config_agents.requests.post") as post:
            self.assertEqual(entra_api.generate_entra_overviews(("Security Defaults",)), ({}, None, False))
            post.assert_not_called()

STATUS_FILL = "D6E4F0"
NO_CONDITIONS = {"id": "12345678-0000-0000-0000-000000000002", "displayName": "Baseline policy", "state": "enabled",
                 "conditions": {"users": {"includeUsers": ["All"], "excludeUsers": []},
                                "applications": {"includeApplications": ["All"], "excludeApplications": []},
                                "clientAppTypes": ["all"]},
                 "grantControls": {"builtInControls": ["mfa"], "operator": "OR"}, "sessionControls": None}
STATUS_SECTIONS = [
    ("Users", "", {"status": "captured", "message": None, "data": {"value": []}}),
    ("Deleted Users", "", {"status": "empty", "message": None}),
    ("Conditional Access Policies", "Policy", {"status": "captured", "message": None, "data": NO_CONDITIONS}),
    ("Named Locations", "", {"status": "permission_denied", "message": "Denied"}),
]


def status_rows(doc):
    """(label, value, fill, bold, header) for every compact status table row."""
    rows = []
    for table in doc.tables:
        first = table.rows[0].cells[0]
        if first.text != "Status" or len(table.columns) != 2:
            continue
        for row in table.rows:
            left = row.cells[0]
            fill = left._tc.xpath("./w:tcPr/w:shd/@w:fill")
            rows.append((left.text, row.cells[1].text, fill[0] if fill else None,
                         all(run.bold for p in left.paragraphs for run in p.runs),
                         bool(row._tr.xpath("./w:trPr/w:tblHeader"))))
    return rows


class StatusTables(UploadRoot):
    def render_status(self, sections=STATUS_SECTIONS, **kwargs):
        spy = Spy()
        with patch("m365_final_config_docx._get_soffice", side_effect=RuntimeError("No layout runtime in fixture")), \
                patch("m365_doc_styles.subprocess.run", side_effect=spy):
            document = m365_docx.build_report("Configuration baseline", "Contoso", TENANT, CAPTURED, sections,
                                              task_id=TASK, **kwargs)
        return document, spy.calls[0]["markdown"]

    def test_status_paragraphs_become_compact_native_tables(self):
        document, markdown = self.render_status()
        self.assertIn("| Status | " + agents.markdown_literal("No records") + " |\n| --- | --- |", markdown)
        self.assertNotIn("| Status | No records |", markdown)
        doc = Document(BytesIO(document))
        rows = status_rows(doc)
        values = [(label, value) for label, value, *_ in rows]
        for expected in (("Status", "No records"), ("Status", "None"), ("Status", "Not configured"),
                         ("Status", "Not available")):
            self.assertIn(expected, values)
        # The extra information is kept as a detail row: | Client apps | All client apps |.
        self.assertIn(("Client apps", "All client apps"), values)
        self.assertEqual(values.count(("Status", "Not configured")), 3)  # Network, Conditions and Session
        for label, value, fill, bold, header in rows:
            self.assertEqual(fill, STATUS_FILL)
            self.assertTrue(bold)
            self.assertFalse(header)
            self.assertFalse(value.endswith("."))
        for table in doc.tables:
            if table.rows[0].cells[0].text == "Status":
                for cell in table.rows[0].cells[1:]:
                    self.assertEqual(cell._tc.xpath("./w:tcPr/w:shd/@w:fill"), [])
                    self.assertFalse(any(run.bold for p in cell.paragraphs for run in p.runs))
        texts = [p.text for p in doc.paragraphs]
        for old in ("No records.", "None.", "Not configured.", "Permission denied.",
                    "Not configured. The policy applies to all client apps."):
            self.assertNotIn(old, texts)

    def test_status_tables_have_no_caption_number_or_contents_entry(self):
        document, _ = self.render_status()
        doc = Document(BytesIO(document))
        body = list(doc.iter_inner_content())
        captions = [p.text for p in doc.paragraphs if p.style.name == "Caption"]
        numbers = [int(caption.split(".")[0].split()[1]) for caption in captions if caption.startswith("Table ")]
        self.assertEqual(numbers, list(range(1, len(numbers) + 1)))
        for index, element in enumerate(body):
            if hasattr(element, "rows") and element.rows[0].cells[0].text == "Status":
                following = body[index + 1] if index + 1 < len(body) else None
                self.assertFalse(getattr(following, "style", None) is not None
                                 and following.style.name == "Caption")
                # The heading before keeps with the status table.
                self.assertTrue(body[index - 1].style.name.startswith(("Heading", "Body Heading")))
        self.assertFalse(any(p.text.strip() in {"Status", "Status\tNo records"} for p in doc.paragraphs
                             if p.style.name.startswith("TOC")))
        # Status tables keep with their heading but are not chained onwards.
        for table in doc.tables:
            if table.rows[0].cells[0].text == "Status":
                last = table.rows[-1].cells[0].paragraphs[0]
                self.assertFalse(last.paragraph_format.keep_with_next)
                self.assertTrue(all(row._tr.xpath("./w:trPr/w:cantSplit") for row in table.rows))

    def test_status_semantics_stay_distinct(self):
        blocks = []
        category = agents.ReportCategory("future:policy", "Future", (
            ("a", {"status": "empty"}), ("b", {"status": "permission_denied"}), ("c", {"status": "retrieval_failed"}),
            ("d", {"status": "unsupported"}), ("e", {"status": "unavailable"}), ("f", {"status": "partial"})))
        agents.add_category_availability(blocks, category, False)
        # Adjacent statuses share one compact table (Pandoc would separate adjacent tables with an empty paragraph).
        self.assertEqual(len(blocks), 1)
        self.assertEqual(blocks[0].kind, "status")
        rows = [blocks[0].headers, *blocks[0].rows]
        # Client-facing: denied, failed and unavailable reads are Not available; the exact status stays in Appendix A.
        self.assertEqual(rows, [("Status", value) for value in (
            "No records", "Not available", "Not available", "Not supported", "Not available", "Incomplete")])
        # A failed, denied or unsupported read is never shown as None or Not configured.
        self.assertFalse({"None", "Not configured"} & {value for _, value in rows})
        blocks = []
        agents.add_category_availability(blocks, category, True)
        self.assertEqual([block.value for block in blocks], ["Some configuration information is not available."])
        notes = []
        agents.add_collection_notes(notes, category)
        self.assertEqual([note.value for note in notes], [f"{label}: Collection status: {status}." for label, status in (
            ("a", "empty"), ("b", "permission denied"), ("c", "retrieval failed"), ("d", "unsupported"),
            ("e", "unavailable"), ("f", "partial"))])
        missing = dict(NO_CONDITIONS)
        del missing["conditions"], missing["grantControls"], missing["sessionControls"]
        document, _ = self.render_status([("Conditional Access Policies", "Policy",
                                           {"status": "captured", "message": None, "data": missing})])
        values = [value for label, value, *_ in status_rows(Document(BytesIO(document))) if label == "Status"]
        # Missing data is Not available, never None or Not configured; Network has no source field.
        self.assertEqual(values, ["Not available"] * 4 + ["Not configured", "Not configured", "Not available",
                                                          "Not available"])

    def test_status_tables_do_not_unnecessarily_lengthen_the_document(self):
        blocks = agents.report_blocks("Configuration baseline", "Contoso", TENANT, [
            agents.entra_service_section("Contoso", CAPTURED, STATUS_SECTIONS)])
        tables = [block for block in blocks if isinstance(block, agents.ReportTable) and block.kind == "status"]
        self.assertTrue(tables)
        # One compact row replaces each status paragraph; only the client apps detail adds a second row.
        self.assertEqual(sum(len(table.rows) + 1 for table in tables), len(tables) + 1)
        # Status tables always stay in Word and never take part in workbook placement.
        self.assertEqual(m365_docx.table_presentation(tables[0]), "word")
        prepared, _ = m365_docx.prepare_embedded_tables(blocks)
        self.assertEqual([block for block in prepared if isinstance(block, agents.ReportTable)
                          and block.kind == "status"], tables)


class OverviewDiagnostics(unittest.TestCase):
    LABELS = ("Executive Summary", "Document Objective", "Microsoft Entra ID", "Security Defaults",
              "Password Reset (SSPR)", "Conditional Access Policies", "Named Locations")

    @staticmethod
    def payload(content, reason="stop"):
        return {"choices": [{"finish_reason": reason, "message": {"content": content}}]}

    def test_partial_results_report_counts_and_reason_categories_only(self):
        secret = "Contoso Private Tenant"
        prose = {
            "Executive Summary": "A dated configuration record gives administrators one shared reference point. "
                                 "It supports later reviews of the selected services.",
            "Document Objective": "x" * 1200 + ".",
            "Microsoft Entra ID": f"Administrators should review {secret} settings. It manages identities.",
            "security defaults": "When security defaults are enabled, users register for multi-factor "
                                 "authentication. They give a baseline of identity protection.",
            "Conditional Access Policies": "Policies are enabled for the tenant today. They evaluate sign-in signals.",
            "Unexpected label": "This label was not requested by the generator at all here.",
        }
        overviews = agents.parse_m365_overviews(self.payload(json.dumps(prose)), self.LABELS)
        self.assertEqual(set(overviews), {"Executive Summary", "Security Defaults"})
        self.assertEqual(overviews.diagnostics, {
            "state": "ok", "requested": 7, "accepted": 2, "rejected": 3, "missing": 2,
            "reasons": {"length": 1, "advice": 1, "tenant_claim": 1}, "unexpected": 1})
        self.assertEqual(entra_api.overview_status(overviews, self.LABELS), "partial")
        output = StringIO()
        with redirect_stdout(output):
            entra_api.log_overview_diagnostics(overviews)
        line = output.getvalue()
        self.assertEqual(line.strip(), "[M365 AI] overviews state=ok requested=7 accepted=2 missing=2 rejected=3 "
                                       "unexpected=1 reasons=advice:1,length:1,tenant_claim:1")
        for private in (secret, "Security Defaults", "Executive Summary", "dated configuration", "x" * 20):
            self.assertNotIn(private, line)
            self.assertNotIn(private, json.dumps(overviews.diagnostics))

    def test_general_purpose_wording_is_no_longer_rejected(self):
        accepted = (
            "When security defaults are enabled, users register for multi-factor authentication. They provide a "
            "baseline of identity protection.",
            "Conditional Access evaluates sign-in signals to decide whether access should be granted. It applies "
            "controls such as multi-factor authentication.",
            "Self-service password reset lets users regain access without contacting the help desk, e.g. after a "
            "forgotten password. It reduces support effort.",
            "A dated configuration record documents settings captured at a point in time. It supports audits and "
            "later reviews.",
            # "Snapshot" and plain "validation" are ordinary words, not implementation detail.
            "A dated snapshot of the configuration gives administrators a shared reference. It supports later "
            "reviews of the selected services.",
            "Domains and DNS records support domain validation and mail delivery for Microsoft 365. They also help "
            "protect the organisation's domains from spoofing.",
            # About 800 characters: longer than the previous 600 character limit, within the new 900.
            "Named locations define " + "trusted network ranges, " * 30 + "and countries. Policies reference them.",
        )
        for value in accepted:
            with self.subTest(value=value[:40]):
                self.assertEqual(agents.overview_check(value), (value, None))
        rejected = {
            "Security defaults are enabled for every user. They protect sign-ins.": "tenant_claim",
            "Settings collected from the tenant appear here. They support reviews.": "tenant_claim",
            "Administrators should review these policies. They protect sign-ins.": "advice",
            "Policies should be reviewed on a schedule. They protect sign-ins.": "advice",
            "We recommend reviewing these policies. They protect sign-ins.": "advice",
            "The Graph endpoint returns these settings. They protect sign-ins.": "implementation_detail",
            "The collector reads these settings each day. They protect sign-ins.": "implementation_detail",
            "Data validation confirms these settings. They protect sign-ins.": "implementation_detail",
            "A validator checks each of these settings. They protect sign-ins.": "implementation_detail",
            "DMARC uses the _dmarc record name. It protects mail domains.": "markup_or_link",
            "Collection scope and limits are recorded in Appendix A. They support reviews.": "implementation_detail",
            "Technical identifiers are listed later. They support reviews.": "implementation_detail",
            "It needs delegated permissions to read. They support reviews.": "implementation_detail",
            "The document generator lists these policies. They support reviews.": "implementation_detail",
        }
        for value, reason in rejected.items():
            with self.subTest(value=value[:40]):
                self.assertEqual(agents.overview_check(value), (None, reason))

    def test_returned_labels_differing_only_in_case_spacing_or_ampersand_are_matched(self):
        valid = "Self-service password reset lets users regain access to their accounts. It reduces support calls."
        labels = ("Password Reset (SSPR)", "Tenant Allow/Block List & Rules")
        overviews = agents.parse_m365_overviews(self.payload(json.dumps({
            " password  reset (sspr) ": valid, "tenant allow/block list and rules": valid})), labels)
        self.assertEqual(dict(overviews), dict.fromkeys(labels, valid))
        # An ambiguous match is not guessed.
        overviews = agents.parse_m365_overviews(self.payload(json.dumps({
            "password reset (sspr)": valid, "PASSWORD RESET (SSPR)": valid})), labels[:1])
        self.assertEqual(dict(overviews), {})
        self.assertEqual(overviews.diagnostics["missing"], 1)

    def test_response_states(self):
        labels = self.LABELS[:2]
        self.assertEqual(agents.parse_m365_overviews(self.payload("{}", "length"), labels).diagnostics["state"],
                         "truncated")
        self.assertEqual(agents.parse_m365_overviews(self.payload("not json"), labels).diagnostics["state"],
                         "invalid_json")
        with patch.multiple(agents, AGENT_OPENAI_ENDPOINT="", AGENT_OPENAI_KEY=""), \
                patch("m365_final_config_agents.requests.post") as post:
            overviews, metrics, standard = agents.request_m365_overviews(labels)
            post.assert_not_called()
        self.assertEqual((overviews.diagnostics["state"], metrics, standard), ("not_configured", None, False))
        self.assertEqual(entra_api.overview_status(overviews, labels), "disabled")
        cases = ((Mock(status_code=500), "http_error"),
                 (agents.requests.ConnectionError("private host detail"), "request_failed"))
        for outcome, state in cases:
            with patch.multiple(agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid", AGENT_OPENAI_KEY="key"), \
                    patch("m365_final_config_agents.requests.post", side_effect=[outcome]) as post:
                overviews, _, _ = agents.request_m365_overviews(labels)
                self.assertEqual(post.call_count, 1)  # never retried
            self.assertEqual(overviews.diagnostics["state"], state)
            self.assertEqual(entra_api.overview_status(overviews, labels), "unavailable")
            self.assertNotIn("private host detail", json.dumps(overviews.diagnostics))

    def test_status_is_complete_only_when_every_requested_overview_was_accepted(self):
        labels = ("Executive Summary", "Security Defaults")
        complete = agents.Overviews(dict.fromkeys(labels, "Prose."), agents.overview_diagnostics("ok", labels, labels))
        self.assertEqual(entra_api.overview_status(complete, labels), "completed")
        self.assertEqual(entra_api.overview_status(agents.Overviews({"Security Defaults": "Prose."}), labels),
                         "partial")
        self.assertEqual(entra_api.overview_status({"Other": "Prose.", "More": "Prose."}, labels), "partial")
        self.assertEqual(entra_api.overview_status({}, labels), "unavailable")
        self.assertEqual(entra_api.overview_status(complete, ()), "partial")


class OverviewRequestFormat(unittest.TestCase):
    """WRITER_REASONING_EFFORT selects the GPT-5.6 request format; unset, the existing request is sent unchanged. The
    deployment is always WRITER_DEPLOYMENT, and a failed request is reported, never substituted."""

    LABELS = ("Executive Summary", "Document Objective", "Microsoft Entra ID", "Security Defaults")
    EFF = "WRITER_REASONING_EFFORT"
    LEGACY_KEYS = {"model", "messages", "temperature", "max_tokens", "response_format"}
    REASONING_KEYS = {"model", "messages", "max_completion_tokens", "reasoning_effort", "response_format"}
    USAGE = {"prompt_tokens": 600, "completion_tokens": 450, "total_tokens": 1050,
             "prompt_tokens_details": {"cached_tokens": 0}, "completion_tokens_details": {"reasoning_tokens": 300}}

    def request(self, effort=None, usage=None, finish="stop", outcome=None):
        """request_m365_overviews with the provider replaced. Returns the result and the post mock."""
        if outcome is None:
            outcome = Mock(status_code=200)
            outcome.json.return_value = {
                "choices": [{"finish_reason": finish, "message": {"content": json.dumps(
                    {"Security Defaults": OVERVIEWS["Security Defaults"]})}}],
                "usage": {"prompt_tokens": 30, "completion_tokens": 12} if usage is None else usage}
        with patch.dict("os.environ"):
            os.environ.pop(self.EFF, None)
            if effort is not None:
                os.environ[self.EFF] = effort
            with patch.multiple(agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid", AGENT_OPENAI_KEY="fixture-key",
                                WRITER_DEPLOYMENT="fixture-default"), \
                    patch("m365_final_config_agents.requests.post", side_effect=[outcome]) as post:
                return agents.request_m365_overviews(self.LABELS), post

    def body(self, post):
        return post.call_args.kwargs["json"]

    def test_unset_setting_sends_the_existing_request_unchanged(self):
        for effort in (None, "", "  "):
            with self.subTest(effort=effort):
                (overviews, metrics, standard), post = self.request(effort)
                body = self.body(post)
                self.assertEqual(set(body), self.LEGACY_KEYS)
                self.assertEqual((body["model"], body["temperature"], body["response_format"]),
                                 ("fixture-default", 0.2, {"type": "json_object"}))
                self.assertEqual(body["max_tokens"], min(3000, 300 + 110 * len(self.LABELS)))
                self.assertEqual(body["messages"], [{"role": "system", "content": agents.OVERVIEW_SYSTEM_PROMPT},
                                                    {"role": "user", "content": json.dumps(list(self.LABELS))}])
                self.assertEqual((metrics, standard), ({"llm_tokens_prompt": 30, "llm_tokens_completion": 12}, True))

    def test_an_effort_sends_the_reasoning_parameters_and_no_temperature(self):
        limit = min(3000, 300 + 110 * len(self.LABELS))
        for effort, headroom in chat_request.REASONING_HEADROOM.items():
            for spelled in (effort, f" {effort.upper()} "):
                with self.subTest(effort=spelled):
                    (overviews, _, standard), post = self.request(spelled)
                    body = self.body(post)
                    self.assertEqual(set(body), self.REASONING_KEYS)
                    self.assertEqual((body["model"], body["reasoning_effort"], body["max_completion_tokens"]),
                                     ("fixture-default", effort, limit + headroom))
                    self.assertEqual(body["response_format"], {"type": "json_object"})
                    self.assertTrue(standard)  # no cached tokens: the plain calculation can describe the response
                    self.assertEqual(set(overviews.llm_usage), {"fixture-default"})  # usage by deployment, for pricing
        _, legacy = self.request()
        _, reasoning = self.request("none")
        self.assertEqual(self.body(legacy)["messages"], self.body(reasoning)["messages"])

    def test_an_invalid_effort_sends_nothing_and_is_reported(self):
        for effort in ("minimal", "max", "banana", "none please"):
            with self.subTest(effort=effort):
                (overviews, metrics, standard), post = self.request(effort)
                post.assert_not_called()
                self.assertEqual((overviews.diagnostics["state"], dict(overviews), metrics, standard),
                                 ("invalid_setting", {}, None, False))
                self.assertEqual(entra_api.overview_status(overviews, self.LABELS), "unavailable")

    def test_usage_is_kept_and_a_truncated_response_is_not_used(self):
        (overviews, metrics, standard), _ = self.request("low", usage=self.USAGE)
        # Reasoning tokens are inside the completion count the existing cost calculation bills as output.
        self.assertEqual(metrics, {"llm_tokens_prompt": 600, "llm_tokens_completion": 450})
        self.assertEqual(overviews.diagnostics["state"], "ok")
        self.assertEqual(overviews.llm_usage, {"fixture-default": {
            "requests": 1, "prompt_tokens": 600, "cached_tokens": 0, "cache_write_tokens": 0, "completion_tokens": 450,
            "reasoning_tokens": 300}})
        cached = {**self.USAGE, "prompt_tokens_details": {"cached_tokens": 128, "cache_write_tokens": 64}}
        (overviews, _, standard), _ = self.request(usage=cached)
        self.assertFalse(standard)
        self.assertEqual((overviews.llm_usage["fixture-default"]["cached_tokens"],
                          overviews.llm_usage["fixture-default"]["cache_write_tokens"]), (128, 64))
        for effort in (None, "none"):
            (overviews, metrics, _), _ = self.request(effort, finish="length")
            self.assertEqual((overviews.diagnostics["state"], dict(overviews)), ("truncated", {}))
            self.assertEqual(metrics, {"llm_tokens_prompt": 30, "llm_tokens_completion": 12})

    def test_a_failed_request_is_reported_and_never_substituted(self):
        for outcome, state in ((Mock(status_code=400), "http_error"),
                               (agents.requests.ConnectionError("private host detail"), "request_failed")):
            with self.subTest(state=state):
                (overviews, metrics, standard), post = self.request("none", outcome=outcome)
                self.assertEqual(post.call_count, 1)  # never retried, never sent to another deployment
                self.assertEqual((overviews.diagnostics["state"], dict(overviews), metrics, standard),
                                 (state, {}, None, False))
                self.assertNotIn("private host detail", json.dumps(overviews.diagnostics))

    def test_the_combined_result_sums_the_usage_of_every_request_by_deployment(self):
        with patch.dict("os.environ", {self.EFF: "none"}), \
                patch.multiple(agents, AGENT_OPENAI_ENDPOINT="https://fixture.invalid", AGENT_OPENAI_KEY="key",
                               WRITER_DEPLOYMENT="gpt-5.6-luna"), \
                patch("m365_final_config_agents.requests.post") as post:
            post.return_value = Mock(status_code=200, json=Mock(return_value={
                "choices": [{"finish_reason": "stop", "message": {"content": "{}"}}], "usage": self.USAGE}))
            overviews, metrics, standard = entra_api.generate_entra_overviews(("Security Defaults", "Mail Flow Settings"))
        # The token totals keep their existing two-key shape; the detail is carried beside them.
        self.assertEqual((metrics, standard), ({"llm_tokens_prompt": 1200, "llm_tokens_completion": 900}, True))
        self.assertEqual(overviews.llm_usage, {"gpt-5.6-luna": {
            "requests": 2, "prompt_tokens": 1200, "cached_tokens": 0, "cache_write_tokens": 0, "completion_tokens": 900,
            "reasoning_tokens": 600}})


class WorkbookIcon(UploadRoot):
    """The embedded Excel icon is cropped to its visible area; the workbook package is unchanged."""

    @staticmethod
    def workbook():
        from group_excel_embed import build_tabular_workbook
        return build_tabular_workbook(("Name", "Value"), [("=1+1", "@cmd"), ("Row", "Two")], worksheet_name="Data")

    def test_crop_removes_blank_space_without_cutting_or_distorting_the_icon(self):
        import group_excel_embed as embed
        self.assertEqual((embed.ICON_WIDTH_PT, embed.ICON_HEIGHT_PT), (76.15, 24.08))
        self.assertAlmostEqual(embed.ICON_HEIGHT_PT / embed.ICON_PREVIEW_HEIGHT_PT,
                               1 - embed.ICON_CROP_TOP - embed.ICON_CROP_BOTTOM, places=3)
        try:
            from PIL import Image, ImageChops
            image = Image.open(embed.EXCEL_ICON)
            image.load(dpi=576)
        except (OSError, ValueError):
            self.skipTest("EMF rendering is only available on Windows.")
        image = image.convert("RGB")
        box = ImageChops.difference(image, Image.new("RGB", image.size, "white")).getbbox()
        top, bottom = box[1] / image.height, box[3] / image.height
        # The visible icon stays inside the crop window; at most a small margin of blank space remains below it.
        self.assertLess(embed.ICON_CROP_TOP, top)
        self.assertGreater(1 - embed.ICON_CROP_BOTTOM, bottom)
        self.assertLess((1 - embed.ICON_CROP_BOTTOM) - bottom, 0.05)
        self.assertLess(top - embed.ICON_CROP_TOP, 0.05)

    def test_embedded_object_geometry_spacing_and_package_integrity(self):
        import re
        import zipfile
        from docx import Document as NewDocument
        from group_excel_embed import embed_excel_workbook
        doc = NewDocument()
        doc.add_paragraph("Before")
        marker = doc.add_paragraph("M365_EXCEL_OBJECT_1")
        doc.add_paragraph("M365_EXCEL_LABEL_1")
        doc.add_paragraph("After")
        m365_docx.reserve_workbook_icons(doc, [("M365_EXCEL_OBJECT_1", "M365_EXCEL_LABEL_1")])
        self.assertIn('w:lineRule="exact"', marker._p.xml)
        buffer = BytesIO()
        doc.save(buffer)
        workbook = self.workbook()
        output = embed_excel_workbook(buffer.getvalue(), workbook, filename="Fixture_Workbook.xlsx",
                                      marker="M365_EXCEL_OBJECT_1", label_marker="M365_EXCEL_LABEL_1")
        with zipfile.ZipFile(BytesIO(output)) as package:
            self.assertIsNone(package.testzip())
            document = package.read("word/document.xml").decode("utf-8")
            relationships = package.read("word/_rels/document.xml.rels").decode("utf-8")
            types = package.read("[Content_Types].xml").decode("utf-8")
            self.assertEqual(package.read("word/embeddings/Fixture_Workbook.xlsx"), workbook)
            names = package.namelist()
        self.assertIn('style="width:76.15pt;height:24.08pt"', document)
        self.assertIn('croptop="2621f" cropbottom="30802f"', document)
        self.assertIn('DrawAspect="Icon"', document)
        self.assertIn('ProgID="Excel.Sheet.12"', document)
        # The reserved layout height is replaced: single line spacing, no exact (clipping) line rule.
        paragraph = re.search(r"<w:p>(?:(?!</w:p>).)*<w:object", document).group(0)
        self.assertIn('<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>', paragraph)
        self.assertNotIn('lineRule="exact"', document)
        # The filename follows the icon directly, centred under it, with the existing spacing.
        after_object = document[document.index("</w:object>"):]
        label = after_object[after_object.index("<w:p>"):after_object.index("</w:p>", after_object.index("<w:p>"))]
        self.assertIn('<w:tab w:pos="760" w:val="center"/>', label)
        self.assertIn("<w:t>Fixture_Workbook.xlsx</w:t>", label)
        # OLE object and VML image relationships point at the embedded workbook and its icon.
        package_id = re.search(r'<o:OLEObject [^>]*r:id="(rId\d+)"', document).group(1)
        image_id = re.search(r'<v:imagedata r:id="(rId\d+)"', document).group(1)
        self.assertRegex(relationships, rf'Id="{package_id}"[^>]*Target="embeddings/Fixture_Workbook.xlsx"'
                         rf'|Target="embeddings/Fixture_Workbook.xlsx"[^>]*Id="{package_id}"')
        self.assertIn("media/fixture_workbook_excel_icon.emf", relationships)
        self.assertIn(f'Id="{image_id}"', relationships)
        self.assertIn("word/media/fixture_workbook_excel_icon.emf", names)
        self.assertIn("/word/embeddings/Fixture_Workbook.xlsx", types)
        self.assertNotIn("M365_EXCEL", document)
        with zipfile.ZipFile(BytesIO(workbook)) as book:
            strings = book.read("xl/sharedStrings.xml").decode("utf-8")
        self.assertIn("=1+1", strings)  # Stored as text, never as a formula.

    def test_icon_height_is_reserved_for_the_toc_layout_pass_and_workbooks_stay_placed(self):
        def content(blocks, category, depth, table_numbers):
            blocks.append(agents.ReportTable([("Alpha", "1"), ("Beta", "2")], ("Name", "Value"),
                                             workbook=("Fixture_Workbook.xlsx", "Data"), summary="2 records."))
            blocks.append(agents.ReportParagraph(f"Table {next(table_numbers)}. Fixture inventory", style="Caption"))

        category = agents.ReportCategory("future:inventory", "Fixture Inventory",
                                         (("", {"status": "captured", "data": {"rows": 2}}),))
        service = agents.ServiceSection("future", "Example Service", (category,),
                                        agents.CollectionSource("Fixture", "Synthetic configuration."),
                                        add_content=content)
        seen = {}

        def layout(doc, entries):
            for paragraph in doc.paragraphs:
                if paragraph.text.startswith("M365_EXCEL_"):
                    seen[paragraph.text] = (paragraph.paragraph_format.line_spacing,
                                            paragraph.paragraph_format.space_after)
            return m365_docx.document_bytes(doc)

        with patch("m365_final_config_docx.cache_toc_pages", side_effect=layout):
            document = m365_docx.build_m365_report("Configuration baseline", "Contoso", TENANT, [service],
                                                   task_id=TASK)
        from docx.shared import Pt
        # Word stores the exact line height in twentieths of a point.
        self.assertAlmostEqual(seen["M365_EXCEL_OBJECT_1"][0].pt, 24.08, delta=0.05)
        self.assertEqual(seen["M365_EXCEL_OBJECT_1"][1], Pt(0))
        self.assertEqual(seen["M365_EXCEL_LABEL_1"][1], Pt(10))
        rows = paragraphs(document)
        texts = [text for _, text in rows]
        heading = rows.index(("Heading 2", "3.1 Fixture Inventory"))
        self.assertEqual(texts[heading + 1:heading + 3], ["2 records.", ""])
        self.assertEqual(texts[heading + 3], "\tFixture_Workbook.xlsx")  # Centred under the icon by a tab.
        # Existing placement: a named workbook replaces its Word table and caption.
        self.assertNotIn("Table 1. Fixture inventory", texts)
        # Appendix A was removed by the owner on 2026-12-16: the workbook is the last content of the document.
        self.assertEqual(texts[heading + 4:], [])
        self.assertFalse([text for text in texts if "Appendix" in text])
        import zipfile
        with zipfile.ZipFile(BytesIO(document)) as package:
            self.assertIn("word/embeddings/Fixture_Workbook.xlsx", package.namelist())



SHARED_SERVICES = (("entra", "Microsoft Entra ID", "Security Defaults"), ("exchange", "Exchange Online", "All Mailboxes"),
                   ("defender", "Microsoft Defender for Office 365", "Anti-Malware"),
                   ("purview", "Microsoft Purview", "Sensitivity Labels"),
                   ("intune", "Microsoft Intune", "Device Compliance Policy"))
# Generator-authored collection terms that the shared Executive Summary and Document Objective must not use.
SHARED_BANNED = (r"\bcaptured\b|\bcoverage\b|\bcollect\w*|\bexport\w*|\bAppendix\b|\bidentifiers?\b|\bAPI\b|"
                 r"\bGraph\b|\bretriev\w*|\blimitations?\b|\bpoint-in-time\b|\bwhere the information was available\b|"
                 r"\bimplemented by\b|\bEnfrasys\b")


class SharedClientFacingWording(unittest.TestCase):
    """Shared Executive Summary and Document Objective wording for every service and combined selections."""

    @staticmethod
    def section(service_id, name, label):
        return agents.ServiceSection(service_id, name, (agents.ReportCategory(
            label, label, (("fixture", {"status": "captured", "count": 1, "data": [{"displayName": "Fixture"}]}),)),),
            agents.CollectionSource("Synthetic fixture source", "Synthetic fixture description."))

    @staticmethod
    def front(blocks):
        """Paragraph text from the Executive Summary heading to the first service heading."""
        values = [block.value for block in blocks if isinstance(block, agents.ReportParagraph)]
        start = values.index("1 Executive Summary")
        end = next(i for i, value in enumerate(values) if i > start and value.startswith("3 "))
        return values[start:end]

    def expected(self, names, client="Contoso", project="Configuration baseline"):
        return ["1 Executive Summary",
                f"This Final Configuration document provides an overview of the Microsoft 365 environment for {client} "
                f"as part of {project}.", agents.EXECUTIVE_SUMMARY_FALLBACK,
                "The following Microsoft 365 services are included in this document:", *names,
                "2 Document Objective",
                f"The objective of this document is to provide a reference for the Microsoft 365 configurations "
                f"implemented within {client}. " + agents.DOCUMENT_OBJECTIVE_FALLBACK]

    def test_each_service_and_combined_selection_without_ai(self):
        import re
        cases = [[service] for service in SHARED_SERVICES] + [list(SHARED_SERVICES), [SHARED_SERVICES[0], SHARED_SERVICES[4]]]
        for selection in cases:
            with self.subTest(services=[name for _, name, _ in selection]):
                blocks = agents.report_blocks("Configuration baseline", "Contoso", TENANT,
                                              [self.section(*service) for service in selection])
                front = self.front(blocks)
                self.assertEqual(front, self.expected([name for _, name, _ in selection]))
                self.assertEqual([value for value in front if re.search(SHARED_BANNED, value, re.I)], [])

    def test_real_intune_section_uses_the_shared_wording(self):
        from intune_config import build_intune_section, collect_mocked_intune
        sources = collect_mocked_intune(("intune:device-compliance",),
                                        {"/deviceManagement/deviceCompliancePolicies": {"value": []}},
                                        captured_at=datetime(2026, 12, 13, tzinfo=timezone.utc))
        blocks = agents.report_blocks("Configuration baseline", "Contoso", TENANT, [build_intune_section(sources)])
        self.assertEqual(self.front(blocks), self.expected(["Microsoft Intune"]))

    def test_ai_prose_replaces_only_the_fallbacks(self):
        prose = {"Executive Summary": "This document describes the Microsoft 365 configurations, policies and settings "
                                      "in use. It serves as a reference for administrators and future reviews.",
                 "Document Objective": "Administrators can use it when planning maintenance and assessing changes."}
        blocks = agents.report_blocks("Configuration baseline", "Contoso", TENANT,
                                      [self.section(*SHARED_SERVICES[0])], overviews=prose)
        front = self.front(blocks)
        self.assertEqual(front[1:3], ["This Final Configuration document provides an overview of the Microsoft 365 "
                                      "environment for Contoso as part of Configuration baseline.",
                                      prose["Executive Summary"]])
        self.assertNotIn(agents.EXECUTIVE_SUMMARY_FALLBACK, front)
        self.assertEqual(front[-1], "The objective of this document is to provide a reference for the Microsoft 365 "
                                    "configurations implemented within Contoso. " + prose["Document Objective"])

    def test_document_overviews_with_collection_terms_are_rejected(self):
        labels = ("Executive Summary", "Document Objective", "Microsoft Entra ID")

        def parse(values):
            return agents.parse_m365_overviews({"choices": [{"finish_reason": "stop", "message": {
                "content": json.dumps(values)}}]}, labels)

        entra = "Microsoft Entra ID provides identity and access management for an organization."
        for sentence in ("Coverage notes identify gaps in the data.", "Some settings were captured for review.",
                         "This export brings the records together.", "It lists known collection limitations.",
                         "The configuration was implemented by the project team."):
            with self.subTest(sentence=sentence):
                result = parse({"Executive Summary": "This document describes Microsoft 365 configurations. " + sentence,
                                "Document Objective": "It supports administration and later reviews. " + sentence,
                                "Microsoft Entra ID": entra})
                self.assertEqual(set(result), {"Microsoft Entra ID"})
                self.assertEqual(result.diagnostics["reasons"].get("implementation_detail", 0)
                                 + result.diagnostics["reasons"].get("tenant_claim", 0), 2)
        clean = parse({"Executive Summary": "This document describes the Microsoft 365 configurations, policies and "
                                            "settings in use. It serves as a reference for administration and future "
                                            "configuration reviews.",
                       "Document Objective": "It supports ongoing administration, troubleshooting and maintenance.",
                       "Microsoft Entra ID": entra})
        self.assertEqual(set(clean), set(labels))

    def test_shared_service_and_category_fallbacks_are_client_facing(self):
        import re
        for key, intro in agents.CATEGORY_INTROS.items():
            self.assertIsNone(re.search(SHARED_BANNED + r"|\breturned\b", intro, re.I), key)
        for service_id, name, label in SHARED_SERVICES:
            with self.subTest(service=name):
                failed = agents.ServiceSection(service_id, name, (agents.ReportCategory(
                    label, label, (("fixture", {"status": "permission_denied"}),)),),
                    agents.CollectionSource("Synthetic fixture source", "Synthetic fixture description."))
                # The shared renderer names Exchange Online "Microsoft Exchange Online" in service introductions.
                shown = "Microsoft Exchange Online" if service_id == "exchange" else name
                for section, sentence, status in (
                        (self.section(service_id, name, label), f"Below are the {shown} configurations for Contoso.", None),
                        (failed, f"Below is a summary of the {shown} configuration information for Contoso.",
                         "Not available")):
                    blocks = agents.report_blocks("Configuration baseline", "Contoso", TENANT, [section])
                    values = [block.value for block in blocks if isinstance(block, agents.ReportParagraph)]
                    start = values.index("1 Executive Summary")
                    # Appendix A was removed by the owner on 2026-12-16: the whole body is client-facing.
                    self.assertFalse([value for value in values if "Appendix" in value])
                    main = values[start:]
                    self.assertIn(sentence, main)
                    self.assertEqual([value for value in main if re.search(SHARED_BANNED + r"|\breturned\b", value, re.I)], [])
                    statuses = [row[1] for block in blocks if isinstance(block, agents.ReportTable) and block.kind == "status"
                                for row in [block.headers, *block.rows]]
                    self.assertEqual(statuses, [status] if status else [])
                    # The internal collection status is no longer printed anywhere in the document.
                    self.assertFalse([value for value in values if "Collection status" in value])

    def test_collection_terms_are_rejected_for_every_overview_label(self):
        labels = ("Microsoft Entra ID", "Security Defaults", "Exchange Online", "Anti-Malware", "Sensitivity Labels")

        def parse(values):
            return agents.parse_m365_overviews({"choices": [{"finish_reason": "stop", "message": {
                "content": json.dumps(values)}}]}, labels)

        base = "This area provides organizational protection settings. "
        for sentence in ("They are returned by the source for the selected operator.",
                         "The collection coverage is shown below.", "Some settings come from the beta endpoint."):
            with self.subTest(sentence=sentence):
                result = parse({label: base + sentence for label in labels})
                self.assertEqual(dict(result), {})
        clean = parse({label: base + "It helps administrators manage the service consistently." for label in labels})
        self.assertEqual(set(clean), set(labels))

    def test_prompt_describes_client_purpose(self):
        prompt = agents.OVERVIEW_SYSTEM_PROMPT
        self.assertIn("from the client's perspective", prompt)
        self.assertIn("Do not say who implemented or deployed the configurations", prompt)
        self.assertNotIn("dated configuration record", prompt)


if __name__ == "__main__":
    unittest.main()
