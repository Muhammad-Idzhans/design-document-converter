"""Document text and uploads must not make Pandoc or LibreOffice read anything else (doc_styles.py, doc_allow.lua).

Invented canary files in temporary folders only: no network, no real settings, no customer content. The Pandoc tests are
skipped when Pandoc or the Word template is not available; the Docker image has both.
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import contextlib
import http.server
import io
import os
import re
import tempfile
import threading
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": "", "ENTRA_RENDER_SECRET": ""}
with patch.dict("os.environ", ENV):
    import design_doc_agents
    import doc_styles
    import final_config_agents
    import final_config_docx

CANARY = "CANARY-7f3a-not-a-real-secret"


def pandoc_available():
    try:
        import pypandoc
        pypandoc.get_pandoc_version()
        return (doc_styles.SCRIPT_DIR / "enfrasys_template.docx").is_file()
    except Exception:
        return False


def picture(kind="PNG", color=(0, 120, 200)):
    from PIL import Image
    out = io.BytesIO()
    Image.new("RGB", (60, 40), color).save(out, kind)
    return out.getvalue()


def attacks(files, address):
    """Every way found to point the converter at something else, as {name: Markdown}."""
    secret, picture_file = files["secret"], files["foreign"]
    return {
        "plain": f"![x]({secret})", "relative": "![x](../secret.txt)", "beside the images": "![x](images/../../secret.txt)",
        "task file": "![x](extraction_payload.json)", "unlisted picture": "![x](images/slide_009_img_009.png)",
        "table": f"| a | b |\n|---|---|\n| ![x]({secret}) | 2 |", "reference": f"![x][r]\n\n[r]: {secret}",
        "file address": f"![x]({Path(secret).as_uri()})", "inside a link": f"[![x]({secret})](https://example.invalid)",
        "note": f"Text[^1]\n\n[^1]: ![x]({secret})", "heading": f"# A ![x]({secret})", "emphasis": f"**![x]({secret})**",
        "caption": f"![a ![x]({secret}) b]({secret})", "list": f"- ![x]({secret})\n- b", "quote": f"> ![x]({secret})",
        "table caption": f"| a |\n|---|\n| 1 |\n\n: Cap ![x]({secret})", "div": f"::: d\n![x]({secret})\n:::",
        "html": f'<img src="{secret}">', "html figure": f'<figure><img src="{secret}"></figure>', "attributes": f"![x]({secret}){{width=5cm}}",
        "foreign picture": f"![x]({picture_file})", "web": f"![x]({address}/image)", "web picture": f"![x]({address}/image.png)",
        "raw block": f"```{{=openxml}}\n<w:p><w:r><w:t>{CANARY}</w:t></w:r></w:p>\n```",
        "raw text": f"a `<w:r><w:t>{CANARY}</w:t></w:r>`{{=openxml}} b",
        "settings block": f"---\ntitle: ![x]({secret})\nheader-includes: ![x]({secret})\n---\n\nBody",
        "title block": f"% ![x]({secret})\n% ![x]({secret})\n\nBody",
        "script link": f"[x](javascript:{CANARY})", "file link": f"[x](file:///{CANARY})", "relative link": f"[x](../{CANARY})",
    }


class Folder(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(folder.cleanup)
        self.root = Path(folder.name).resolve()
        self.task = self.root / "task"
        (self.task / "images").mkdir(parents=True)
        self.files = {"secret": (self.root / "secret.txt").as_posix(), "foreign": (self.root / "foreign.png").as_posix()}
        (self.root / "secret.txt").write_text(CANARY, encoding="utf-8")
        (self.task / "extraction_payload.json").write_text(CANARY, encoding="utf-8")
        self.foreign = picture(color=(255, 0, 255))
        (self.root / "foreign.png").write_bytes(self.foreign)
        (self.task / "images" / "slide_009_img_009.png").write_bytes(self.foreign)


@unittest.skipUnless(pandoc_available(), "Pandoc or the Word template is not available")
class DocumentText(Folder):
    @classmethod
    def setUpClass(cls):
        cls.requests = requests = []

        class Web(http.server.BaseHTTPRequestHandler):
            def do_GET(self):
                requests.append(self.path)
                self.send_response(200)
                self.end_headers()
                self.wfile.write(CANARY.encode())

            def log_message(self, *args):
                pass
        cls.server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Web)
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()
        cls.addClassCleanup(cls.server.server_close)
        cls.addClassCleanup(cls.server.shutdown)
        cls.address = f"http://127.0.0.1:{cls.server.server_port}"

    def raw(self, markdown, images=()):
        source, target = self.task / "in.md", self.task / "out.docx"
        source.write_text(markdown, encoding="utf-8")
        doc_styles._pandoc_md_to_raw_docx(str(source), str(target), images)
        return self.parts(target)

    @staticmethod
    def parts(path):
        with zipfile.ZipFile(path) as package:
            return {name: package.read(name) for name in package.namelist()}

    def assert_clean(self, parts, own=()):
        self.assertFalse([name for name, data in parts.items() if CANARY.encode() in data])
        media = [data for name, data in parts.items() if name.startswith("word/media/")]
        self.assertNotIn(self.foreign, media)
        self.assertEqual(sorted(data for data in media if data not in self.template_media()), sorted(own))

    def template_media(self):
        return [data for name, data in self.parts(doc_styles.SCRIPT_DIR / "enfrasys_template.docx").items() if name.startswith("word/media/")]

    def test_no_text_can_embed_a_file_a_web_address_or_raw_word_content(self):
        name, own = "slide_001_img_001.png", picture()
        (self.task / "images" / name).write_bytes(own)
        for images in ((), (name,)):  # also in a document that has pictures of its own
            for label, markdown in attacks(self.files, self.address).items():
                with self.subTest(label, images=len(images)):
                    ending = f"\n\nLast words\n\n![](images/{name})\n"
                    parts = self.raw(markdown + ending, images)
                    self.assert_clean(parts, [own] * len(images))
                    self.assertIn(b"Last words", parts["word/document.xml"])
        self.assertEqual(self.requests, [])

    def test_the_test_would_notice_a_leak(self):
        """The same text without the filter does reach the file and the web address."""
        import pypandoc
        source = self.task / "in.md"
        for label in ("plain", "relative", "table", "note", "web", "raw block"):
            source.write_text(attacks(self.files, self.address)[label], encoding="utf-8")
            pypandoc.convert_file(str(source), "docx", format="markdown", outputfile=str(self.task / "x.docx"),
                                  extra_args=[f"--resource-path={self.task}"])
            self.assertTrue(any(CANARY.encode() in data for data in self.parts(self.task / "x.docx").values()), label)
        self.assertTrue(self.requests)
        self.requests.clear()

    def test_every_input_of_an_azure_document_is_harmless(self):
        text = f"![x]({self.files['secret']})"
        resource = {"id": f"/subscriptions/s/resourceGroups/{text}/providers/Microsoft.Storage/storageAccounts/a", "name": text,
                    "type": "Microsoft.Storage/storageAccounts", "location": text, "tags": {text: text}, "kind": text,
                    "sku": {"name": text}, "properties": {"setting": text, "accessTier": text, "nested": {"value": text}}}
        other = {**resource, "type": "Microsoft.Unknown/" + text}
        source, target = self.task / "FINAL_CONFIG_DOCUMENT.md", self.task / "Final_Configuration_Document.docx"
        with patch.object(final_config_agents, "get_task", return_value={"clientName": text}), \
                patch.object(final_config_agents, "_generate_service_overview", return_value=text), \
                patch.object(final_config_docx, "populate_toc"), contextlib.redirect_stdout(io.StringIO()):
            source.write_text(final_config_agents.build_final_config_markdown("t", [resource, other]), encoding="utf-8")
            final_config_docx.build_final_config_docx(source, target, text, text)
        self.assertGreater(source.read_text(encoding="utf-8").count("![x]("), 10)
        parts = self.parts(target)
        self.assertFalse([name for name, data in parts.items() if CANARY.encode() in data])
        self.assertNotIn(self.foreign, parts.values())

    def test_a_design_document_keeps_its_own_pictures_and_nothing_else(self):
        kinds = {"slide_001_img_001.png": picture(), "slide_001_img_002.jpg": picture("JPEG"), "slide_002_img_003.gif": picture("GIF"),
                 "slide_002_img_004.bmp": picture("BMP")}
        for name, data in kinds.items():
            (self.task / "images" / name).write_bytes(data)
        payload = {"slides": [{"images": [{"filename": name} for name in kinds]}]}
        text = "# 1.0 One\n\n" + "\n\n".join(f"Text {i}\n\n<<IMAGE:{name}>>" for i, name in enumerate(kinds)) \
            + f"\n\n- item\n\n  <<IMAGE:../../secret.txt>>\n\n![x]({self.files['secret']})\n"
        source, target = self.task / "FINAL_DESIGN_DOCUMENT.md", self.task / "Solution_Design_Document.docx"
        with patch.object(design_doc_agents, "populate_toc"), contextlib.redirect_stdout(io.StringIO()):
            source.write_text(design_doc_agents.replace_image_placeholders(text, payload), encoding="utf-8")
            design_doc_agents.convert_md_to_docx(source, target, f"![x]({self.files['secret']})", "Project", "Client", None, list(kinds))
        parts = self.parts(target)
        self.assertFalse([name for name, data in parts.items() if CANARY.encode() in data])
        media = [data for name, data in parts.items() if name.startswith("word/media/")]
        for name, data in kinds.items():
            self.assertEqual(media.count(data), 1, name)
        self.assertNotIn(self.foreign, media)

    def test_only_real_pictures_from_the_images_folder_are_allowed(self):
        svg = b'<svg xmlns="http://www.w3.org/2000/svg"><image href="file:///etc/passwd"/></svg>'
        for name, data in {"a.png": b"text", "b.svg+xml": svg, "c.gif": b"\xef\xbb\xbf" + svg, "d.png": b""}.items():
            (self.task / "images" / name).write_bytes(data)
            self.assert_clean(self.raw(f"![x](images/{name})\n\nLast", [name]))
        for name in ("../../foreign.png", "../../secret.txt", "missing.png", ".", ".."):
            self.assert_clean(self.raw(f"![x](images/{name})\n\nLast", [name]))

    def test_a_missing_or_changed_filter_gives_no_document(self):
        for content in (None, b"", doc_styles.MARKDOWN_FILTER.read_bytes() + b"\n-- x"):
            file = self.root / "filter.lua"
            file.unlink(missing_ok=True)
            if content is not None:
                file.write_bytes(content)
            with patch.object(doc_styles, "MARKDOWN_FILTER", file), self.assertRaises((ValueError, OSError)):
                self.raw("Text")
            self.assertFalse((self.task / "out.docx").exists())

    def test_the_second_check_stops_a_document_the_filter_let_through(self):
        with patch.object(doc_styles, "trusted_markdown_filter", return_value=str(self.empty_filter())), self.assertRaises(ValueError):
            self.raw(f"![x]({self.files['secret']})")
        self.assertFalse((self.task / "out.docx").exists())

    def empty_filter(self):
        file = self.root / "empty.lua"
        file.write_text("", encoding="utf-8")
        return file

    def test_text_that_looks_like_settings_stays_visible(self):
        self.assertIn(b"Remember this", self.raw("---\n\nRemember this\n\n---\n\nBody")["word/document.xml"])
        self.assertIn(b"Remember this", self.raw("% Remember this\n\nBody")["word/document.xml"])

    def test_ordinary_links_stay(self):
        parts = self.raw("[a](https://example.invalid/a) [b](mailto:a@example.invalid) [c](#one) [d](javascript:x)\n\n# One")
        links = parts["word/_rels/document.xml.rels"] + parts["word/document.xml"]
        for text in (b"https://example.invalid/a", b"mailto:a@example.invalid"):
            self.assertIn(text, links)
        self.assertRegex(links, rb'w:anchor="_?one"')  # newer versions of Pandoc put a _ in front
        self.assertNotIn(b"javascript", links)

    def test_a_document_that_could_not_be_built_is_not_reported_as_completed(self):
        source = Path(design_doc_agents.__file__).read_text(encoding="utf-8")
        built, checked, done = (source.index(text) for text in ("doc_title, project_title, client_name, logo_path, images)",
                                                                "if not docx_path.is_file():", '"status": "completed"'))
        self.assertTrue(built < checked < done)


class Converters(Folder):
    def test_converters_do_not_get_the_application_settings(self):
        secrets = {name: CANARY for name in ("COSMOS_DB_KEY", "AZURE_STORAGE_CONNECTION_STRING", "AGENT_OPENAI_KEY", "AZURE_OPENAI_KEY",
                                             "CONTENT_UNDERSTANDING_KEY", "ENTRA_RENDER_SECRET", "COSMOS_DB_URI", "HOME_SECRET", "MY_PATH")}
        with patch.dict("os.environ", secrets):
            environment = doc_styles._child_environment(EXTRA="1")
        self.assertNotIn(CANARY, environment.values())
        self.assertEqual(environment["EXTRA"], "1")
        self.assertIn("PATH", {name.upper() for name in environment})
        source = Path(doc_styles.__file__).read_text(encoding="utf-8")
        calls = [m.start() for m in re.finditer(r"subprocess\.(?:run|Popen)\(", source)]
        without = [source[i:i + 60] for i in calls if "_child_environment" not in source[i:i + 1400] and "taskkill" not in source[i:i + 60]]
        self.assertEqual([text for text in without if "**options" not in text], [])

    def test_only_a_presentation_reaches_libreoffice(self):
        from docx import Document
        from pptx import Presentation
        good = self.root / "good.pptx"
        Presentation().save(str(good))
        doc_styles.require_pptx(str(good))
        word = io.BytesIO()
        Document().save(word)
        ods = io.BytesIO()
        with zipfile.ZipFile(ods, "w") as package:
            package.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
            package.writestr("content.xml", "<a/>")
        for label, data in {"ods": ods.getvalue(), "docx": word.getvalue(), "html": b"<html></html>", "text": b"x", "empty": b"",
                            "cut": good.read_bytes()[:2000]}.items():
            upload = self.root / "source_report.pptx"
            upload.write_bytes(data)
            updates = []
            with self.subTest(label), patch.object(design_doc_agents, "update_task", lambda task, values: updates.append(values)), \
                    patch.object(design_doc_agents, "convert_pptx_to_pdf") as convert, contextlib.redirect_stdout(io.StringIO()):
                design_doc_agents.process_initial_upload("t", str(upload), None, "report.pptx", self.task)
                convert.assert_not_called()
                self.assertEqual((updates[-1]["status"], updates[-1]["error"]),
                                 ("failed", "The uploaded file is not a readable PowerPoint presentation (.pptx)."))

    def test_libreoffice_is_told_the_format(self):
        seen = []
        with patch.object(doc_styles, "_get_soffice", return_value="soffice"), contextlib.redirect_stdout(io.StringIO()), \
                patch.object(doc_styles, "_run_libreoffice", lambda command, timeout: seen.append(command) or (1, b"", False)):
            with self.assertRaises(RuntimeError):
                doc_styles.convert_pptx_to_pdf(str(self.root / "a.pptx"), str(self.root / "a.pdf"))
        self.assertIn("--infilter=Impress MS PowerPoint 2007 XML", seen[0])

    def test_both_backends_have_the_same_filter(self):
        folder = Path(doc_styles.__file__).resolve().parent.parent
        for name in ("python-backend-dev", "python-backend-test"):
            if (folder / name).is_dir():
                with patch.object(doc_styles, "MARKDOWN_FILTER", folder / name / "doc_allow.lua"):
                    doc_styles.trusted_markdown_filter()
        rules = folder / "python-backend-test" / ".dockerignore"
        if rules.is_file():
            self.assertIn("!doc_allow.lua", rules.read_text(encoding="utf-8").splitlines())


if __name__ == "__main__":
    unittest.main()
