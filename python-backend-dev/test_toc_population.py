"""Table of contents population (doc_styles.populate_toc, called by design_doc_agents.convert_md_to_docx).

Synthetic documents only. Most tests replace LibreOffice's layout with a fake one; the tests marked as integration run the real
LibreOffice layout and are skipped when Pandoc, the Word template or a Python with LibreOffice's uno module is not available.
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import base64
import contextlib
import inspect
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": "", "ENTRA_RENDER_SECRET": ""}
with patch.dict("os.environ", ENV), contextlib.redirect_stdout(io.StringIO()):
    import design_doc_agents
    import doc_styles

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
PNG = base64.b64decode("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==")
MARKDOWN = """Design Document Title

# Introduction

Opening paragraph.

## Scope

Scope text with **bold** text.

### Detail

- item one
- item two

## Assumptions

![Figure 1: Diagram](diagram.png)

# Design

## Network

### Rules

| Name | Port | Protocol |
|---|---|---|
| web | 443 | TCP |
| dns | 53 | UDP |

```
code block
```

# Appendix

Closing paragraph.
"""
# convert_md_to_docx turns the first paragraph into the title page and adds the Sign Off heading after the contents.
LABELS = ["1.0", "2.0", "2.1", "2.1.1", "2.2", "3.0", "3.1", "3.1.1", "4.0"]
HEADINGS = ["Design Document Sign Off", "Introduction", "Scope", "Detail", "Assumptions", "Design", "Network", "Rules", "Appendix"]


def pandoc_available():
    try:
        import pypandoc
        pypandoc.get_pandoc_version()
    except Exception:
        return False
    return (doc_styles.SCRIPT_DIR / "enfrasys_template.docx").exists()


def build_design_document(folder, markdown=MARKDOWN):
    """A Design Document exactly as convert_md_to_docx saves it before the contents are populated."""
    folder = Path(folder)
    (folder / "diagram.png").write_bytes(PNG)
    source = folder / "FINAL_DESIGN_DOCUMENT.md"
    source.write_text(markdown, encoding="utf-8")
    docx = folder / "design.docx"
    with patch.object(design_doc_agents, "populate_toc", return_value=False), contextlib.redirect_stdout(io.StringIO()):
        design_doc_agents.convert_md_to_docx(source, docx, "Doc", "Project", "Client", None)
    return docx


def parts(docx):
    with zipfile.ZipFile(docx) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def body_of(docx):
    return ElementTree.fromstring(parts(docx)["word/document.xml"]).find(W + "body")


def text_of(element):
    return "".join(node.text or "" for node in element.iter(W + "t"))


def entries_of(body):
    return [p for p in body.iter(W + "p") if p.find(W + "hyperlink") is not None
            and (p.find(W + "hyperlink").get(W + "anchor") or "").startswith("_Toc")]


def toc_instructions(body):
    return [node.text for node in body.iter(W + "instrText") if (node.text or "").strip().startswith("TOC")]


def page_numbers(entries):
    return [int(re.search(r"(\d+)$", text_of(e)).group(1)) for e in entries]


def fake_layout(*page_lists, calls=None):
    """A stand-in for _toc_layout_session: each layout pass returns the next page list, sized to the bookmarks."""
    @contextlib.contextmanager
    def session(tools, work, bookmarks):
        bookmarks = list(bookmarks)
        passes = iter(page_lists)

        def measure(data):
            if calls is not None:
                calls.append(data)
            pages = next(passes)
            return pages(len(bookmarks)) if callable(pages) else pages
        yield measure
    return session


def spread(n):
    return [3 + index // 2 for index in range(n)]


def run_quietly(path, session, tools=("soffice", "python")):
    with patch.object(doc_styles, "_toc_layout_tools", return_value=tools), \
            patch.object(doc_styles, "_toc_layout_session", session), \
            contextlib.redirect_stdout(io.StringIO()) as printed:
        result = doc_styles.populate_toc(str(path))
    return result, printed.getvalue()


@unittest.skipUnless(pandoc_available(), "Pandoc or the Word template is not available")
class TocEntries(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.folder = tempfile.TemporaryDirectory()
        cls.original = build_design_document(cls.folder.name)

    @classmethod
    def tearDownClass(cls):
        cls.folder.cleanup()

    def setUp(self):
        self.work = tempfile.TemporaryDirectory()
        self.addCleanup(self.work.cleanup)
        self.path = Path(self.work.name) / "design.docx"
        shutil.copy(self.original, self.path)

    def populate(self, *page_lists, calls=None):
        return run_quietly(self.path, fake_layout(*(page_lists or (spread, spread)), calls=calls))

    def test_the_fixture_has_an_empty_word_toc_field(self):
        body = body_of(self.path)
        self.assertEqual(len(toc_instructions(body)), 1)
        self.assertEqual(entries_of(body), [])
        self.assertGreaterEqual(len(list(body.iter(W + "drawing"))), 1)
        self.assertGreaterEqual(len(list(body.iter(W + "tbl"))), 2)

    def test_every_heading_gets_a_numbered_entry_a_link_and_a_page(self):
        result, log = self.populate()
        self.assertTrue(result, log)
        body = body_of(self.path)
        entries = entries_of(body)
        self.assertEqual([e.find(W + "hyperlink").find(W + "r").find(W + "t").text for e in entries],
                         [f"{label} {heading}" for label, heading in zip(LABELS, HEADINGS)])
        self.assertEqual(page_numbers(entries), spread(len(HEADINGS)))
        marks = {m.get(W + "name"): m for m in body.iter(W + "bookmarkStart")}
        headings = [p for p in body.iter(W + "p") if text_of(p) in HEADINGS and p not in entries]
        for entry, heading in zip(entries, headings):
            anchor = entry.find(W + "hyperlink").get(W + "anchor")
            self.assertIn(marks[anchor], list(heading.iter(W + "bookmarkStart")))
            self.assertEqual(entry.find(W + "hyperlink").get(W + "history"), "1")
            self.assertEqual("".join(n.text for n in entry.iter(W + "instrText") if "PAGEREF" in n.text),
                             f" PAGEREF {anchor} \\h ")
        styles = [e.find(W + "pPr/" + W + "pStyle").get(W + "val") for e in entries]
        self.assertEqual(styles, ["TOC1", "TOC1", "TOC2", "TOC3", "TOC2", "TOC1", "TOC2", "TOC3", "TOC1"])
        self.assertIn("populated 9 entries from 2 layout passes", log)

    def test_the_word_toc_field_is_kept_so_word_can_update_it(self):
        before = toc_instructions(body_of(self.path))
        self.assertTrue(self.populate()[0])
        body = body_of(self.path)
        self.assertEqual(toc_instructions(body), before)
        entries = entries_of(body)
        first = [r[0].tag.split("}")[1] + (r[0].get(W + "fldCharType") or "") for r in entries[0].findall(W + "r")]
        self.assertEqual(first, ["fldCharbegin", "instrText", "fldCharseparate"])
        self.assertEqual(entries[-1].findall(W + "r")[-1][0].get(W + "fldCharType"), "end")
        kinds = [f.get(W + "fldCharType") for f in body.iter(W + "fldChar")]
        self.assertEqual(kinds.count("begin"), kinds.count("end"))
        self.assertEqual(kinds.count("begin"), kinds.count("separate"))
        self.assertEqual([f for f in body.iter(W + "fldChar") if f.get(W + "dirty")], [])

    def test_everything_outside_the_contents_is_unchanged(self):
        before = parts(self.path)
        self.assertTrue(self.populate()[0])
        after = parts(self.path)
        self.assertEqual(sorted(after), sorted(before))
        self.assertEqual([n for n in before if n != "word/document.xml" and before[n] != after[n]], [])

        def outside(xml):
            body = ElementTree.fromstring(xml).find(W + "body")
            ids = {m.get(W + "id") for m in body.iter(W + "bookmarkStart") if (m.get(W + "name") or "").startswith("_Toc")}
            added = [(parent, child) for parent in body.iter() for child in parent
                     if child.tag in (W + "bookmarkStart", W + "bookmarkEnd") and child.get(W + "id") in ids]
            for parent, child in added:
                parent.remove(child)
            return [ElementTree.tostring(child) for child in body if not toc_instructions(child) and not entries_of(child)]
        self.assertEqual(outside(after["word/document.xml"]), outside(before["word/document.xml"]))

    def test_bookmarks_are_unique_and_existing_names_and_ids_are_not_reused(self):
        data = parts(self.path)
        xml = data["word/document.xml"].decode("utf-8")
        # An unrelated bookmark that already uses the first generated name and a high id, and a heading that already has a _Toc.
        xml, found = re.subn(r"(<w:t[^>]*>Opening paragraph\.</w:t></w:r>)",
                             r'\1<w:bookmarkStart w:id="5000" w:name="_Toc100000001"/><w:bookmarkEnd w:id="5000"/>', xml, count=1)
        self.assertEqual(found, 1)
        xml, found = re.subn(r"(<w:t[^>]*>Scope</w:t></w:r>)",
                             r'\1<w:bookmarkStart w:id="4999" w:name="_TocOwn"/><w:bookmarkEnd w:id="4999"/>', xml, count=1)
        self.assertEqual(found, 1)
        data["word/document.xml"] = xml.encode("utf-8")
        with zipfile.ZipFile(self.path, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, content in data.items():
                archive.writestr(name, content)
        self.assertTrue(self.populate()[0])
        body = body_of(self.path)
        starts = list(body.iter(W + "bookmarkStart"))
        names, ids = [m.get(W + "name") for m in starts], [m.get(W + "id") for m in starts]
        self.assertEqual(len(names), len(set(names)))
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(sorted(ids), sorted(m.get(W + "id") for m in body.iter(W + "bookmarkEnd")))
        anchors = [e.find(W + "hyperlink").get(W + "anchor") for e in entries_of(body)]
        self.assertEqual(anchors[2], "_TocOwn")
        self.assertNotIn("_Toc100000001", anchors)
        new = [int(m.get(W + "id")) for m in starts if m.get(W + "name") in anchors and m.get(W + "name") != "_TocOwn"]
        self.assertTrue(all(i > 5000 for i in new))

    def test_page_numbers_are_written_once_two_layout_passes_agree(self):
        calls = []
        moved = lambda n: [page + 1 for page in spread(n)]
        self.assertTrue(self.populate(spread, moved, moved, calls=calls)[0])
        self.assertEqual(len(calls), 3)
        self.assertEqual(page_numbers(entries_of(body_of(self.path))), moved(len(HEADINGS)))
        # Each pass lays out the copy with the previous pass's page numbers in it.
        laid_out = lambda data: page_numbers(entries_of(ElementTree.fromstring(
            zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml")).find(W + "body")))
        self.assertEqual([laid_out(data) for data in calls], [[0] * len(HEADINGS), spread(len(HEADINGS)), moved(len(HEADINGS))])

    def test_pages_that_never_settle_leave_the_file_unchanged(self):
        before = self.path.read_bytes()
        shift = lambda k: (lambda n: [page + k for page in spread(n)])
        result, log = self.populate(shift(0), shift(1), shift(2))
        self.assertFalse(result)
        self.assertEqual(self.path.read_bytes(), before)
        self.assertIn("still changed after 3 layout passes", log)

    def test_any_failure_leaves_the_file_unchanged_and_logs_no_path(self):
        folder = str(self.path.parent)
        failures = {
            "RuntimeError": lambda n: (_ for _ in ()).throw(RuntimeError(f"failed on {self.path}")),
            "exceeded 75s": lambda n: (_ for _ in ()).throw(subprocess.TimeoutExpired("python", 75)),
            "placed none": lambda n: [None] * n,
            "could not place": lambda n: [None] * (n - 1) + [4],
            "JSONDecodeError": lambda n: (_ for _ in ()).throw(json.JSONDecodeError("x", "", 0)),
        }
        before = self.path.read_bytes()
        for expected, pages in failures.items():
            with self.subTest(expected):
                result, log = self.populate(pages)
                self.assertFalse(result)
                self.assertEqual(self.path.read_bytes(), before)
                self.assertIn("[toc] skipped", log)
                self.assertIn(expected, log)
                self.assertNotIn(folder, log)
                self.assertNotIn(folder.replace("\\", "/"), log)
                self.assertEqual(sorted(p.name for p in self.path.parent.iterdir()), ["design.docx"])

    def test_without_libreoffice_python_the_file_is_unchanged(self):
        before = self.path.read_bytes()
        result, log = run_quietly(self.path, fake_layout(spread), tools=None)
        self.assertFalse(result)
        self.assertEqual(self.path.read_bytes(), before)
        self.assertIn("no Python with LibreOffice's uno module", log)

    def test_a_failed_save_keeps_the_original(self):
        before = self.path.read_bytes()
        with patch.object(doc_styles.os, "replace", side_effect=OSError("disk full")):
            result, log = self.populate()
        self.assertFalse(result)
        self.assertEqual(self.path.read_bytes(), before)
        self.assertEqual(sorted(p.name for p in self.path.parent.iterdir()), ["design.docx"])

    def test_a_second_run_changes_nothing(self):
        self.assertTrue(self.populate()[0])
        once = self.path.read_bytes()
        result, log = self.populate()
        self.assertFalse(result)
        self.assertIn("no empty TOC field", log)
        self.assertEqual(self.path.read_bytes(), once)

    def test_unsupported_heading_numbering_gives_entries_without_numbers(self):
        data = parts(self.path)
        data["word/numbering.xml"] = data["word/numbering.xml"].replace(b'w:numFmt w:val="decimal"', b'w:numFmt w:val="upperRoman"')
        with zipfile.ZipFile(self.path, "w", zipfile.ZIP_DEFLATED) as archive:
            for name, content in data.items():
                archive.writestr(name, content)
        self.assertTrue(self.populate()[0])
        self.assertEqual([e.find(W + "hyperlink").find(W + "r").find(W + "t").text for e in entries_of(body_of(self.path))], HEADINGS)


class PageFallback(unittest.TestCase):
    def test_a_heading_libreoffice_cannot_place_takes_the_page_before_it(self):
        self.assertEqual(doc_styles._toc_pages([None, 5, None, 7]), ([5, 5, 5, 7], 2))
        self.assertEqual(doc_styles._toc_pages([4, 5, 6]), ([4, 5, 6], 0))
        self.assertEqual(doc_styles._toc_pages([4, 0, "6"]), ([4, 4, 4], 2))

    def test_too_many_unplaced_headings_fail(self):
        with self.assertRaises(ValueError):
            doc_styles._toc_pages([None, None, None])
        with self.assertRaises(ValueError):
            doc_styles._toc_pages([None] * 4 + [1] * 6)
        self.assertEqual(doc_styles._toc_pages([None] * 3 + [2] * 7)[1], 3)


class LayoutTools(unittest.TestCase):
    def test_windows_uses_libreoffice_python_and_the_console_launcher(self):
        with tempfile.TemporaryDirectory() as folder:
            soffice = Path(folder) / "soffice.exe"
            soffice.write_bytes(b"")
            with patch.object(doc_styles, "_get_soffice", return_value=str(soffice)):
                self.assertIsNone(doc_styles._toc_layout_tools(windows=True))
                (Path(folder) / "python.exe").write_bytes(b"")
                self.assertEqual(doc_styles._toc_layout_tools(windows=True), (soffice.resolve(), soffice.resolve().with_name("python.exe")))
                (Path(folder) / "soffice.com").write_bytes(b"")
                self.assertEqual(doc_styles._toc_layout_tools(windows=True)[0], soffice.resolve().with_suffix(".com"))

    def test_linux_uses_the_system_python_with_uno(self):
        with patch.object(doc_styles, "_get_soffice", return_value=sys.executable):
            python = doc_styles._toc_layout_tools(windows=False)[1]
        expected = Path("/usr/bin/python3") if Path("/usr/bin/python3").is_file() else Path(sys.executable)
        self.assertEqual(python, expected)


class FakeProcess:
    def __init__(self, args, output=b"[]", returncode=0, timeout=False, alive=False):
        self.args, self.pid, self.returncode = args, 4242, returncode
        self.output, self.timeout, self.alive = output, timeout, alive

    def communicate(self, timeout=None):
        if self.timeout:
            raise subprocess.TimeoutExpired(self.args, timeout)
        return self.output, None

    def wait(self, timeout=None):
        if self.alive:
            raise subprocess.TimeoutExpired(self.args, timeout)
        return 0

    def poll(self):
        return None if self.alive else 0


class LayoutSession(unittest.TestCase):
    def run_session(self, helper_timeout=False, office_alive=False, stop_timeout=False):
        started, killed = [], []

        def popen(args, **options):
            started.append((args, options))
            if len(started) == 1:
                return FakeProcess(args, alive=office_alive)
            stopping = args[-1] == "yes"
            return FakeProcess(args, output=b"[2, 3]", timeout=stop_timeout if stopping else helper_timeout)

        with tempfile.TemporaryDirectory() as work, \
                patch.object(doc_styles.subprocess, "Popen", side_effect=popen), \
                patch.object(doc_styles, "_terminate_process_tree", side_effect=lambda proc: killed.append(proc.args)):
            outcome = None
            try:
                with doc_styles._toc_layout_session(("soffice", "python"), Path(work), ["_Toc1", "_Toc2"]) as measure:
                    outcome = measure(b"docx")
            except subprocess.TimeoutExpired as e:
                outcome = e
            return outcome, started, killed, Path(work)

    def test_office_gets_a_private_profile_and_pipe_and_is_asked_to_close(self):
        pages, started, killed, work = self.run_session()
        self.assertEqual(pages, [2, 3])
        office, layout, stop = (args for args, _ in started)
        self.assertIn(f"-env:UserInstallation={(work / 'profile').as_uri()}", office)
        pipe = re.search(r"--accept=pipe,name=(\w+);", " ".join(office)).group(1)
        self.assertTrue(pipe.startswith("DesignDocToc") and len(pipe) > 20)
        self.assertEqual((layout[3], layout[4], layout[6]), (pipe, (work / "layout.docx").as_uri(), "no"))
        self.assertEqual((stop[3], stop[4], stop[6]), (pipe, "", "yes"))
        for _, options in started:
            self.assertTrue(options.get("start_new_session") or options.get("creationflags"))
            self.assertIs(options["stdin"], subprocess.DEVNULL)
        self.assertEqual(killed, [])

    def test_a_layout_timeout_stops_the_helper_and_the_office(self):
        outcome, started, killed, _ = self.run_session(helper_timeout=True, office_alive=True, stop_timeout=True)
        self.assertIsInstance(outcome, subprocess.TimeoutExpired)
        self.assertEqual(len(killed), 3)  # the layout helper, the stop helper, then the office's process tree
        self.assertEqual(killed[-1], started[0][0])

    def test_an_office_that_does_not_close_is_killed(self):
        _, started, killed, _ = self.run_session(office_alive=True)
        self.assertEqual(killed, [started[0][0]])


@unittest.skipUnless(pandoc_available(), "Pandoc or the Word template is not available")
class DesignDocumentPipeline(unittest.TestCase):
    def test_the_contents_are_populated_after_the_document_is_saved(self):
        seen = []
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "doc.md"
            source.write_text(MARKDOWN.replace("![Figure 1: Diagram](diagram.png)", ""), encoding="utf-8")
            docx = Path(folder) / "doc.docx"
            with patch.object(design_doc_agents, "populate_toc", side_effect=lambda p: seen.append((p, Path(p).is_file()))), \
                    contextlib.redirect_stdout(io.StringIO()):
                design_doc_agents.convert_md_to_docx(source, docx, "Doc", "Project", "Client", None)
        self.assertEqual(seen, [(str(docx), True)])

    def test_a_contents_failure_never_stops_the_document(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "doc.md"
            source.write_text("# Title\n\nText.\n", encoding="utf-8")
            docx = Path(folder) / "doc.docx"
            with patch.object(design_doc_agents, "populate_toc", side_effect=RuntimeError(f"bad {folder}")), \
                    contextlib.redirect_stdout(io.StringIO()) as printed:
                design_doc_agents.convert_md_to_docx(source, docx, "Doc", "Project", "Client", None)
            self.assertTrue(docx.is_file())
            self.assertEqual(len(toc_instructions(body_of(docx))), 1)
        self.assertIn("TOC population skipped: RuntimeError", printed.getvalue())
        self.assertNotIn(folder, printed.getvalue())


FINAL_CONFIG_MARKDOWN = """# Overview

Resources deployed for the project.

## Resource Group

### Settings

| Setting | Value |
|---|---|
| Location | Southeast Asia |

# Networking

## Virtual Network

Address space text.
"""
FINAL_CONFIG_ENTRIES = ["1.0 Overview", "1.1 Resource Group", "1.1.1 Settings", "2.0 Networking", "2.1 Virtual Network"]


@unittest.skipUnless(pandoc_available(), "Pandoc or the Word template is not available")
class FinalConfigurationPipeline(unittest.TestCase):
    """The Azure Resources Final Configuration document fills its TOC with the same populate_toc step."""

    def build(self, folder, **replacements):
        import final_config_docx
        source = Path(folder) / "final.md"
        source.write_text(FINAL_CONFIG_MARKDOWN, encoding="utf-8")
        docx = Path(folder) / "final.docx"
        with contextlib.ExitStack() as stack:
            for name, value in replacements.items():
                stack.enter_context(patch.object(final_config_docx, name, value))
            printed = stack.enter_context(contextlib.redirect_stdout(io.StringIO()))
            final_config_docx.build_final_config_docx(source, docx, "Project", "Client", None)
        return docx, printed.getvalue()

    def test_it_uses_the_design_document_toc_step(self):
        import final_config_docx
        self.assertIs(final_config_docx.populate_toc, doc_styles.populate_toc)
        self.assertNotIn("_update_toc_with_libreoffice", inspect.getsource(final_config_docx))

    def test_the_contents_are_populated_after_the_document_is_saved(self):
        seen = []
        with tempfile.TemporaryDirectory() as folder:
            docx, _ = self.build(folder, populate_toc=lambda p: seen.append((p, Path(p).is_file())))
        self.assertEqual(seen, [(str(docx), True)])

    def test_every_heading_gets_a_numbered_linked_entry(self):
        with tempfile.TemporaryDirectory() as folder, \
                patch.object(doc_styles, "_toc_layout_tools", return_value=("soffice", "python")), \
                patch.object(doc_styles, "_toc_layout_session", fake_layout(spread, spread)):
            docx, printed = self.build(folder)
            body = body_of(docx)
        entries = entries_of(body)
        self.assertEqual([e.find(W + "hyperlink").find(W + "r").find(W + "t").text for e in entries], FINAL_CONFIG_ENTRIES)
        self.assertEqual(page_numbers(entries), spread(len(FINAL_CONFIG_ENTRIES)))
        marks = {m.get(W + "name") for m in body.iter(W + "bookmarkStart")}
        self.assertTrue(all(e.find(W + "hyperlink").get(W + "anchor") in marks for e in entries))
        self.assertEqual(len(toc_instructions(body)), 1)
        self.assertIn("[toc] populated 5 entries", printed)

    def test_a_contents_failure_never_fails_the_document(self):
        def fail(path):
            raise RuntimeError(f"bad {path}")
        with tempfile.TemporaryDirectory() as folder:
            docx, printed = self.build(folder, populate_toc=fail)
            self.assertTrue(docx.is_file())
            self.assertEqual(len(toc_instructions(body_of(docx))), 1)
        self.assertIn("TOC population skipped (non-critical): RuntimeError", printed)
        self.assertNotIn(folder, printed)


def libreoffice_layout_available():
    try:
        tools = doc_styles._toc_layout_tools()
        return pandoc_available() and tools is not None and Path(tools[0]).is_file()
    except Exception:
        return False


def office_processes():
    if os.name == "nt":
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq soffice.bin", "/NH"], capture_output=True, text=True).stdout
        return out.count("soffice.bin")
    # Live processes only: a killed soffice.bin can stay a zombie for a moment until PID 1 reaps it.
    out = subprocess.run(["ps", "-eo", "stat=,comm="], capture_output=True, text=True).stdout
    return sum(1 for line in out.splitlines() if "soffice" in line and not line.strip().startswith("Z"))


def office_processes_left(before):
    """The number still running. A stopped process can need a moment to disappear; one that stays is a failure."""
    deadline = time.monotonic() + 10
    while office_processes() > before and time.monotonic() < deadline:
        time.sleep(0.2)
    return office_processes()


@unittest.skipUnless(libreoffice_layout_available(), "LibreOffice with a uno Python is not available")
class LibreOfficeLayoutIntegration(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)
        filler = "\n\n".join(f"Paragraph {i} of body text that fills the page so later headings move to later pages." for i in range(45))
        markdown = MARKDOWN.replace("Opening paragraph.", filler).replace("Closing paragraph.", filler).replace("code block", "\n".join(["code"] * 60))
        self.path = build_design_document(self.folder.name, markdown)

    def test_real_layout_gives_increasing_pages_for_every_heading(self):
        before = office_processes()
        with contextlib.redirect_stdout(io.StringIO()) as printed:
            result = doc_styles.populate_toc(str(self.path))
        self.assertTrue(result, printed.getvalue())
        entries = entries_of(body_of(self.path))
        pages = page_numbers(entries)
        self.assertEqual(len(pages), len(HEADINGS))
        self.assertEqual(pages, sorted(pages))
        self.assertGreater(pages[0], 1)
        self.assertGreater(pages[-1], pages[0])
        self.assertLessEqual(office_processes_left(before), before)

    def test_a_layout_timeout_leaves_the_file_unchanged_and_no_office_running(self):
        before_bytes, before = self.path.read_bytes(), office_processes()
        with patch.object(doc_styles, "TOC_LAYOUT_TIMEOUT", 1), contextlib.redirect_stdout(io.StringIO()) as printed:
            self.assertFalse(doc_styles.populate_toc(str(self.path)))
        self.assertIn("exceeded 1s", printed.getvalue())
        self.assertEqual(self.path.read_bytes(), before_bytes)
        self.assertLessEqual(office_processes_left(before), before)


if __name__ == "__main__":
    unittest.main()
