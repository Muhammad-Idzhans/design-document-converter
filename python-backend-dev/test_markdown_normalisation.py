"""Markdown normalisation before Pandoc (doc_styles.normalise_markdown_for_pandoc, applied in design_doc_agents.background_processing).

Synthetic fixtures only (public Microsoft endpoint names, no customer content, no network). The Pandoc tests are skipped when Pandoc or
the Word template is not available.
"""
import test_offline  # noqa: F401  (first: keeps tests offline)
import contextlib
import inspect
import io
import re
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree

ENV = {"COSMOS_DB_URI": "", "COSMOS_DB_KEY": "", "AZURE_STORAGE_CONNECTION_STRING": "",
       "AGENT_OPENAI_ENDPOINT": "", "AGENT_OPENAI_KEY": "", "AGENT_ASSISTANT_ID": "", "ENTRA_RENDER_SECRET": ""}
with patch.dict("os.environ", ENV):
    import design_doc_agents
    import doc_styles

normalise = doc_styles.normalise_markdown_for_pandoc
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

NSG_HEADER = "| Name | Priority | Source | Source Ports | Destination | Destination Ports | Protocol | Access |"
NSG_SEPARATOR = "|---|---|---|---|---|---|---|---|"
NSG_ROWS = [
    "| Allow_Gateway_HTTPS | 130 | VM Private IP Addresses | * | *.servicebus.windows.net, *.download.microsoft.com, "
    "*.core.windows.net, *.frontend.clouddatahub.net, *.dfs.fabric.microsoft.com, *.powerbi.com, *.analysis.windows.net | 443 | TCP | Allow |",
    "| Allow_Gateway_Auth | 140 | VM Private IP Addresses | * | *.login.windows.net, login.microsoftonline.com, aadcdn.msauth.net, "
    "*.microsoftonline-p.com, login.live.com | 443 | TCP | Allow |",
    "| Allow_Gateway_Test | 160 | VM Private IP Addresses | * | *.msftncsi.com | 80 | TCP | Allow |",
]
WILDCARDS = ["*.servicebus.windows.net", "*.download.microsoft.com", "*.core.windows.net", "*.frontend.clouddatahub.net",
             "*.dfs.fabric.microsoft.com", "*.powerbi.com", "*.analysis.windows.net", "*.login.windows.net",
             "*.microsoftonline-p.com", "*.msftncsi.com"]

HYPHEN_TABLE = "| Service | Endpoints |\n|---|---|\n| SharePoint | *-my.sharepoint.com, *-admin.sharepoint.com |\n"

# Tables Pandoc already reads: edge pipes are optional, so these must pass through untouched (and keep the same Pandoc structure).
LENIENT_VALID_TABLES = [
    "| A | B |\n|---|---\n| 1 | 2 |\n| 3 | 4 |\n",                    # separator without trailing pipe
    "| A | B |\n|---|---|\n| 1 | 2 |\n| 3 | 4\n",                    # last row without trailing pipe
    "| A | B |\n|---|---|\n| 1 | 2\n| 3 | 4 |\n",                    # middle row without trailing pipe
    "| A | B\n|---|---|\n| 1 | 2 |\n",                                # header without trailing pipe
    "| A | B |\n---|---\n| 1 | 2 |\n",                                # separator without edge pipes
    "A | B\n---|---\n| 1 | 2 |\n| 3 | 4 |\n",                         # header without leading pipe, body with
    "Intro\n\n| A | B |\n|---|---|\n1 | 2\n3 | 4\n\nAfter\n",          # body rows without leading pipe
    "| A | B |\n|---|---|---|\n| 1 | 2 |\n",                            # separator wider than the header (no loss)
    "| A | B |\n| :--- | ---: |\n| 1 | 2 |\n",                         # alignment colons
]


def broken_nsg(before="Intro paragraph.\n\n", after="\nAfter paragraph.\n"):
    """The failing writer output: leading and trailing pipes on every row, but no separator row."""
    return before + "\n".join([NSG_HEADER] + NSG_ROWS) + "\n" + after


def valid_nsg(before="Intro paragraph.\n\n", after="\nAfter paragraph.\n"):
    return before + "\n".join([NSG_HEADER, NSG_SEPARATOR] + NSG_ROWS) + "\n" + after


def quiet(markdown):
    with contextlib.redirect_stdout(io.StringIO()) as out:
        return normalise(markdown), out.getvalue()


class NormaliserBehaviour(unittest.TestCase):
    def test_valid_table_is_returned_unchanged(self):
        for markdown in ("Intro.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n\nAfter **bold** and *italic*.\n",
                         "| A | B |\n| :--- | ---: |\n| 1 | 2 |\n",
                         "Text.\n\n| A | B |\n|---|---|\n",
                         "# Heading\n\n| A | B | C |\n| --- | --- | --- |\n| 1 | 2 | 3 |\n| 4 | 5 | 6 |\n\n## Next\n"):
            with self.subTest(markdown=markdown[:30]):
                result, printed = quiet(markdown)
                self.assertEqual(result, markdown)
                self.assertEqual(printed, "")

    def test_missing_separator_row_is_added_with_the_header_width(self):
        result, printed = quiet(broken_nsg())
        lines = result.split("\n")
        self.assertEqual(lines[2], NSG_HEADER)
        self.assertEqual(lines[3], NSG_SEPARATOR)
        self.assertEqual([line.replace("\\*", "*") for line in lines[4:7]], NSG_ROWS)
        self.assertEqual(len(lines), len(broken_nsg().split("\n")) + 1)
        self.assertIn("1 table separator row(s) added", printed)

    def test_separator_width_ignores_pipes_in_code_and_escaped_pipes(self):
        markdown = "Intro.\n\n| Name | Value `a|b` | Note \\| more |\n| x | y | z |\n"
        lines, _ = quiet(markdown)
        self.assertEqual(lines.split("\n")[3], "|---|---|---|")

    def test_blank_lines_are_added_around_a_table_but_never_duplicated(self):
        for markdown in ("Intro directly above.\n" + "\n".join([NSG_HEADER, NSG_SEPARATOR, NSG_ROWS[2]]) + "\nAfter directly below.\n",
                         "Intro directly above.\n" + "\n".join([NSG_HEADER, NSG_ROWS[2]]) + "\nAfter directly below.\n"):
            with self.subTest(markdown=markdown[-40:]):
                result, _ = quiet(markdown)
                lines = result.split("\n")
                first = next(i for i, line in enumerate(lines) if line == NSG_HEADER)
                self.assertEqual(lines[first - 1], "")
                self.assertEqual(lines[first - 2], "Intro directly above.")
                self.assertEqual(lines[-3:], ["", "After directly below.", ""])
                self.assertNotIn("\n\n\n", result)

    def test_table_at_the_start_and_the_end_of_the_document(self):
        result, _ = quiet("\n".join([NSG_HEADER, NSG_ROWS[2]]))
        self.assertEqual(result.split("\n"), [NSG_HEADER, NSG_SEPARATOR, NSG_ROWS[2].replace("*.msftncsi", "\\*.msftncsi")])

    def test_fenced_code_is_untouched(self):
        for fence in ("```", "~~~", "````"):
            with self.subTest(fence=fence):
                markdown = f"Text.\n\n{fence}text\n| A | B |\n| 1 | 2 |\nAllow *.contoso.com, *.fabric.microsoft.com\n{fence}\n"
                self.assertEqual(quiet(markdown), (markdown, ""))
        unterminated = "Text.\n\n```\n| A | B |\n| 1 | 2 |\n*.a.example.com, *.b.example.com\n"
        self.assertEqual(quiet(unterminated)[0], unterminated)

    def test_a_table_after_a_closed_fence_is_still_repaired(self):
        markdown = "```\ncode\n```\n" + "\n".join([NSG_HEADER, NSG_ROWS[2]]) + "\n"
        lines = quiet(markdown)[0].split("\n")
        self.assertEqual(lines[3], "")
        self.assertEqual(lines[5], NSG_SEPARATOR)

    def test_inline_code_is_untouched(self):
        markdown = "Allow `*.servicebus.windows.net, *.core.windows.net` and ``*.a.b.example.com`` here.\n"
        self.assertEqual(quiet(markdown), (markdown, ""))

    def test_hyphen_wildcards_are_escaped_in_table_cells_only(self):
        result, _ = quiet(HYPHEN_TABLE)
        self.assertIn("| \\*-my.sharepoint.com, \\*-admin.sharepoint.com |", result)
        prose = "Allow *-my.sharepoint.com and *-admin.sharepoint.com here.\n"
        self.assertEqual(quiet(prose), (prose, ""))

    def test_wildcard_asterisks_are_escaped_in_table_cells_only(self):
        result, printed = quiet(valid_nsg())
        for domain in WILDCARDS:
            self.assertIn("\\" + domain, result)
            self.assertNotRegex(result, r"(?<!\\)" + re.escape(domain))
        self.assertIn("| * |", result)  # the lone Source Ports star is not a wildcard domain
        for prose in ("Allow *.a.example.net, *.b.example.com and (*.c.example.org).\n",
                      "- bullet *.a.example.net, *.b.example.com\n",
                      "    *.a.example.net, *.b.example.com  (indented code)\n",
                      "See <https://*.contoso.com/x> and *.env.local* on purpose.\n",
                      "| line block *.a.example.net, *.b.example.com\n| second line\n"):
            with self.subTest(prose=prose[:24]):
                self.assertEqual(quiet(prose), (prose, ""))
        self.assertIn("10 wildcard asterisk(s) escaped", printed)

    def test_other_asterisks_are_untouched(self):
        for markdown in ("This is **bold**, *italic*, ***both*** and a * lone star.\n",
                         "* bullet one\n* bullet two\n\n***\n\n---\n",
                         "Use *.NET Framework* or **.NET** here.\n",
                         "Already escaped: \\*.a.example.com and **bold text**\n",
                         "| Port | Note |\n|---|---|\n| * | any |\n"):
            with self.subTest(markdown=markdown[:30]):
                self.assertEqual(quiet(markdown), (markdown, ""))

    def test_valid_tables_with_missing_edge_pipes_are_left_alone(self):
        for markdown in LENIENT_VALID_TABLES:
            with self.subTest(markdown=markdown[:28]):
                self.assertEqual(quiet(markdown), (markdown, ""))

    def test_a_block_with_ragged_row_ends_but_no_separator_is_repaired(self):
        result, _ = quiet("Intro.\n\n| A | B |\n| 1 | 2\n| 3 | 4\n")
        self.assertEqual(result.split("\n")[2:5], ["| A | B |", "|---|---|", "| 1 | 2"])

    def test_a_fence_is_only_closed_by_a_matching_fence(self):
        for markdown in ("````\n| a | b |\n| c | d |\n```\n| e | f |\n| g | h |\n````\n",   # a shorter fence does not close
                         "```\n| a | b |\n| c | d |\n~~~\n| e | f |\n| g | h |\n```\n",     # a different character does not close
                         "```\n| a | b |\n| c | d |\n``` text\n| e | f |\n| g | h |\n```\n"):  # trailing text does not close
            with self.subTest(markdown=markdown[:12]):
                self.assertEqual(quiet(markdown), (markdown, ""))

    def test_a_line_with_inline_triple_backticks_does_not_open_a_fence(self):
        result, _ = quiet("Use ```x``` here.\n```x``` at the start.\n\n" + "\n".join([NSG_HEADER, NSG_ROWS[2]]) + "\n")
        self.assertIn(NSG_SEPARATOR, result)

    def test_wildcards_with_a_non_ascii_label_are_escaped(self):
        table = "| Host | Note |\n|---|---|\n| *.\u65e5\u672c.example.jp | x |\n"
        self.assertEqual(quiet(table)[0], table.replace("| *.", "| \\*."))

    def test_autolinks_and_inline_code_in_a_cell_keep_their_asterisks(self):
        table = "| Endpoint | Link |\n|---|---|\n| *.a.example.com | <https://*.contoso.com/x> `*.b.example.com` |\n"
        self.assertEqual(quiet(table)[0], table.replace("| *.a", "| \\*.a"))

    def test_a_narrow_separator_row_is_widened_to_the_header(self):
        for markdown, separator in (("| A | B | C |\n|---|---|\n| 1 | 2 | 3 |\n", "|---|---|---|"),
                                    ("| A | B | C | D |\n|:--|--:|\n| 1 | 2 | 3 | 4 |\n", "|:--|--:|---|---|"),
                                    ("| A | B | C |\n|---|---\n| 1 | 2 | 3 |\n", "|---|---|---"),
                                    ("| A | B | C\n| --- | --- |\n| 1 | 2 | 3\n", "| --- | --- |---|")):
            with self.subTest(markdown=markdown[:20]):
                result, printed = quiet(markdown)
                self.assertEqual(result.split("\n")[1], separator)
                self.assertEqual(result.split("\n")[0::2], markdown.split("\n")[0::2])
                self.assertIn("1 narrow separator row(s) widened", printed)
                self.assertEqual(quiet(result), (result, ""))

    def test_things_that_are_not_tables_are_untouched(self):
        for markdown in ("| just one line |\n", "- item | with | pipes\n- another\n\nA | B | C\n", "| only | one row |\n",
                         "| single |\n| column |\n", "    | indented | code |\n    | more | code |\n", "a || b\n",
                         "| Line one\n| Line two | with a pipe\n",  # a genuine Pandoc line block
                         "| Name | Value\n| a | b\n",  # lines with inner pipes but no closing pipe are line-block text, not writer tables
                         "| A | B |\n| 1 | 2 |\n|---|---|\n| 3 | 4 |\n"):  # a separator that is not on the second line: leave it
            with self.subTest(markdown=markdown[:30]):
                self.assertEqual(quiet(markdown), (markdown, ""))

    def test_is_idempotent(self):
        document = ("# Title\n\n" + broken_nsg() + "\n```\n| a | b |\n| c | d |\n```\n\nIntro\n" + "\n".join([NSG_HEADER, NSG_ROWS[2]])
                    + "\nAfter. *.x.example.com and `*.y.example.com` and **bold**.\n\n" + valid_nsg())
        once, _ = quiet(document)
        twice, printed = quiet(once)
        self.assertEqual(twice, once)
        self.assertEqual(printed, "")

    def test_empty_input_and_windows_line_endings(self):
        self.assertEqual(quiet(""), ("", ""))
        self.assertIsNone(normalise(None))
        result, _ = quiet(broken_nsg().replace("\n", "\r\n"))
        self.assertEqual(result.count("---|"), 8)  # one separator row was added even with CRLF input

    def test_no_text_is_lost_or_reordered(self):
        document = "# Title\n\n" + broken_nsg() + "\n- list *.a.example.com\n\n" + valid_nsg()
        result, _ = quiet(document)
        strip = lambda text: re.sub(r"[\s|\\-]+", "", text)
        self.assertEqual(strip(result), strip(document))

    def test_call_site_normalises_before_the_final_markdown_is_written(self):
        self.assertIs(design_doc_agents.normalise_markdown_for_pandoc, normalise)
        source = inspect.getsource(design_doc_agents.background_processing)
        self.assertLess(source.index("normalise_markdown_for_pandoc(final_doc_md)"), source.index('"FINAL_DESIGN_DOCUMENT.md"'))
        self.assertLess(source.index("generate_appendix_from_markdown("), source.index("normalise_markdown_for_pandoc(final_doc_md)"))
        self.assertIn("Markdown normalisation skipped", source)


def pandoc_available():
    try:
        import pypandoc
        pypandoc.get_pandoc_version()
    except Exception:
        return False
    return (doc_styles.SCRIPT_DIR / "enfrasys_template.docx").exists()


def pandoc_docx(markdown, folder):
    path, out = Path(folder) / "in.md", Path(folder) / "out.docx"
    path.write_text(markdown, encoding="utf-8")
    doc_styles._pandoc_md_to_raw_docx(str(path), str(out))
    return out


def body_of(docx):
    with zipfile.ZipFile(docx) as archive:
        return ElementTree.fromstring(archive.read("word/document.xml")).find(W + "body")


def text_of(element):
    return "".join(node.text or "" for node in element.iter(W + "t"))


@unittest.skipUnless(pandoc_available(), "Pandoc or the Word template is not available")
class RepairedMarkdownInWord(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory()
        self.addCleanup(self.folder.cleanup)

    def build(self, markdown):
        return body_of(pandoc_docx(markdown, self.folder.name))

    def test_the_fixture_reproduces_the_bug_without_normalisation(self):
        body = self.build(broken_nsg())
        self.assertEqual(len(body.findall(W + "tbl")), 0)
        pipe_paragraphs = [p for p in body.iter(W + "p") if text_of(p).count("|") >= 8]
        self.assertEqual(len(pipe_paragraphs), 1)
        self.assertEqual(len(list(pipe_paragraphs[0].iter(W + "br"))), 3)

    def test_missing_separator_block_becomes_a_native_table(self):
        body = self.build(quiet(broken_nsg())[0])
        tables = body.findall(W + "tbl")
        self.assertEqual(len(tables), 1)
        rows = tables[0].findall(W + "tr")
        self.assertEqual([len(row.findall(W + "tc")) for row in rows], [8, 8, 8, 8])
        self.assertEqual([text_of(cell) for cell in rows[0].findall(W + "tc")][:3], ["Name", "Priority", "Source"])
        self.assertEqual([p for p in body.iter(W + "p") if text_of(p).count("|") >= 4], [])
        self.assertIn("Allow_Gateway_Test", text_of(rows[3]))

    def test_every_wildcard_domain_keeps_its_asterisk_and_nothing_goes_italic(self):
        for markdown in (broken_nsg(), valid_nsg()):
            body = self.build(quiet(markdown)[0])
            table_text = text_of(body.find(W + "tbl"))
            for domain in WILDCARDS:
                self.assertIn(domain, table_text)
            self.assertEqual([r for r in body.iter(W + "r") if r.find(W + "rPr/" + W + "i") is not None], [])
            self.assertEqual(table_text.count("*"), 10 + 3)  # 10 wildcard domains and the Source Ports stars

    def test_hyphen_wildcards_keep_their_asterisks_in_word(self):
        self.assertNotIn("*-my.sharepoint.com", text_of(self.build(HYPHEN_TABLE)))  # unfixed: read as emphasis
        body = self.build(quiet(HYPHEN_TABLE)[0])
        self.assertIn("*-my.sharepoint.com, *-admin.sharepoint.com", text_of(body.find(W + "tbl")))
        self.assertEqual([r for r in body.iter(W + "r") if r.find(W + "rPr/" + W + "i") is not None], [])

    def test_the_unfixed_valid_table_loses_asterisks_which_is_what_the_fix_prevents(self):
        table_text = text_of(self.build(valid_nsg()).find(W + "tbl"))
        self.assertLess(table_text.count("*"), 13)

    def test_a_valid_document_without_wildcards_produces_byte_identical_word_xml(self):
        markdown = "# Title\n\nText with **bold** and *italic*.\n\n| A | B |\n|---|---|\n| 1 | 2 |\n| 3 | 4 |\n\n- item\n- item\n\nEnd.\n"
        self.assertEqual(quiet(markdown)[0], markdown)
        def document_xml(text):
            with zipfile.ZipFile(pandoc_docx(text, self.folder.name)) as archive:
                return archive.read("word/document.xml")
        self.assertEqual(document_xml(markdown), document_xml(quiet(markdown)[0]))

    def test_a_widened_separator_keeps_every_column_in_word(self):
        markdown = "Intro.\n\n| Name | Port | Protocol |\n|---|---|\n| web | 443 | TCP |\n| dns | 53 | UDP |\n"
        lost = self.build(markdown).find(W + "tbl")
        self.assertEqual(len(lost.find(W + "tr").findall(W + "tc")), 2)  # unrepaired: Pandoc drops the Protocol column
        table = self.build(quiet(markdown)[0]).find(W + "tbl")
        self.assertEqual([len(row.findall(W + "tc")) for row in table.findall(W + "tr")], [3, 3, 3])
        self.assertEqual([text_of(cell) for cell in table.findall(W + "tr")[2].findall(W + "tc")], ["dns", "53", "UDP"])

    def test_lenient_valid_tables_keep_their_pandoc_structure(self):
        import pypandoc
        native = lambda text: pypandoc.convert_text(text, "native", format="markdown")
        for markdown in LENIENT_VALID_TABLES:
            with self.subTest(markdown=markdown[:28]):
                self.assertIn("Table", native(markdown))
                self.assertEqual(native(quiet(markdown)[0]), native(markdown))

    def test_text_content_is_the_same_apart_from_pipes_and_asterisks(self):
        document = "# Title\n\nParagraph text.\n\n" + valid_nsg() + "\n" + broken_nsg() + "\n- item one\n- item two\n\nEnd.\n"
        before = text_of(self.build(document))
        after = text_of(self.build(quiet(document)[0]))
        strip = lambda text: re.sub(r"[\s|*]+", "", text)
        # The unfixed broken block keeps its pipes as text, the repaired one stores them as cells: compare without pipes.
        self.assertEqual(strip(after), strip(before))
        self.assertGreater(len(after), 0)

    def test_the_repaired_table_gets_the_same_enterprise_formatting_as_a_valid_one(self):
        markdown = quiet("# Title\n\n" + broken_nsg("Intro.\n\n", "\nMiddle.\n\n") + valid_nsg("", "\nEnd.\n"))[0]
        path = Path(self.folder.name) / "full.md"
        path.write_text(markdown, encoding="utf-8")
        docx = Path(self.folder.name) / "full.docx"
        with patch.object(design_doc_agents, "populate_toc", return_value=False), \
                contextlib.redirect_stdout(io.StringIO()) as printed:
            design_doc_agents.convert_md_to_docx(path, docx, "Doc", "Project", "Client", None)
        tables = [t for t in body_of(docx).findall(W + "tbl") if "Allow_Gateway_Test" in text_of(t)]
        self.assertEqual(len(tables), 2, printed.getvalue()[-800:])
        repaired, valid = tables
        def signature(table):
            first = table.find(W + "tr")
            return (len(table.findall(W + "tr")), first.find(W + "trPr/" + W + "tblHeader") is not None,
                    sorted(el.tag for el in table.find(W + "tblPr")), len(table.find(W + "tblGrid")),
                    {c.find(W + "tcPr/" + W + "shd").get(W + "fill") for c in first.findall(W + "tc") if c.find(W + "tcPr/" + W + "shd") is not None})
        self.assertEqual(signature(repaired), signature(valid))
        self.assertTrue(signature(repaired)[1])


if __name__ == "__main__":
    unittest.main()
