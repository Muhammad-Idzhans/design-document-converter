"""Microsoft 365 Final Configuration formatting: Pandoc conversion with the Enfrasys reference template,
literal-text restoration, typography, heading and caption styles, table widths, headers, footers and page
numbering. Microsoft 365 counterpart of doc_styles.py; the shared Enfrasys header/footer and table formatters
in doc_styles.py are reused unchanged.
"""
import hashlib
import re
import subprocess
from copy import deepcopy
from io import BytesIO
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.table import _Cell
from docx.text.paragraph import Paragraph

from doc_styles import _apply_header_footer, _fix_tables
from m365_final_config_agents import ReportParagraph, ReportTable, text


PANDOC_TIMEOUT_SECONDS = 60
REFERENCE_DOC = Path(__file__).with_name("enfrasys_template.docx")
MARKDOWN_FILTER = Path(__file__).resolve().with_name("m365_allow.lua")
MARKDOWN_FILTER_SHA256 = "caf1d84fa39b884f62d14e3ca6c478302309805ee47d48e41fb3b05e2028d016"
LITERAL_ESCAPES = {"\\": "\\", "n": "\n", "r": "\r", "t": "\t"}
LITERAL_ESCAPE = re.compile(r"\\([nrt\\]|u[0-9a-f]{6})")


def trusted_markdown_filter():
    """The application's own allow-list filter. Pandoc accepts an empty filter and then checks nothing, so the digest
    also stops a truncated or edited file."""
    content = MARKDOWN_FILTER.read_bytes().replace(b"\r\n", b"\n")
    if hashlib.sha256(content).hexdigest() != MARKDOWN_FILTER_SHA256:
        raise ValueError("The Microsoft 365 Markdown filter is not the approved one.")
    return str(MARKDOWN_FILTER)


def convert_markdown_file(markdown_path):
    """Convert the generated Markdown file with Pandoc, the allow-list filter and the Enfrasys reference template."""
    try:
        import pypandoc

        # The filter stops anything but the report's own elements before the DOCX writer can read or fetch a resource.
        result = subprocess.run(
            [pypandoc.get_pandoc_path(), f"--lua-filter={trusted_markdown_filter()}", "--wrap=none",
             "--from=markdown-smart-raw_tex-raw_html-auto_identifiers", "--to=docx",
             "--reference-doc", str(REFERENCE_DOC), "--output=-", str(Path(markdown_path).resolve())],
            stdin=subprocess.DEVNULL, capture_output=True, check=True, timeout=PANDOC_TIMEOUT_SECONDS,
        )
        return Document(BytesIO(result.stdout))
    except subprocess.TimeoutExpired:
        raise RuntimeError("Microsoft 365 Pandoc conversion timed out.") from None
    except Exception:
        # Pandoc diagnostics can contain parts of the submitted tenant configuration.
        raise RuntimeError("Microsoft 365 Pandoc conversion failed.") from None


def restore_literal(paragraph, expected, strong=()):
    def unescape(match):
        code = match[1]
        return chr(int(code[1:], 16)) if len(code) > 1 else LITERAL_ESCAPES[code]

    literal = LITERAL_ESCAPE.sub(unescape, paragraph.text)
    if literal != expected:
        raise ValueError("Pandoc changed a Microsoft 365 report value.")
    # Recreate ordinary Word text runs so tabs and line breaks use native Word elements. Named entities (`strong`
    # ranges) become separate bold runs; the paragraph text is unchanged.
    paragraph.clear()
    position = 0
    for start, end in strong:
        if not 0 <= position <= start < end <= len(literal):
            raise ValueError("Invalid emphasis in a Microsoft 365 report paragraph.")
        if start > position:
            paragraph.add_run(literal[position:start])
        paragraph.add_run(literal[start:end]).bold = True
        position = end
    if position < len(literal) or not strong:
        paragraph.add_run(literal[position:])


def format_converted_body(doc, blocks, toc_depth=3):
    contents = []
    converted = list(doc.iter_inner_content())
    if len(converted) != len(blocks):
        raise ValueError("Pandoc changed the Microsoft 365 report structure.")
    for element, block in zip(converted, blocks):
        if isinstance(block, ReportParagraph):
            if not isinstance(element, Paragraph) or (
                block.level and element.style.name != f"Heading {block.level}"
            ):
                raise ValueError("Pandoc changed a Microsoft 365 report heading or paragraph.")
            restore_literal(element, block.value, block.strong)
            element.style = (f"Heading {block.level}" if block.toc else body_heading_style(doc, block.level)) \
                if block.level else block.style
            element.paragraph_format.keep_with_next = block.keep_with_next
            if block.level == 1:
                element.paragraph_format.page_break_before = True
            if 1 <= block.level <= toc_depth and block.toc:
                contents.append((block.level, element))
            continue
        if isinstance(element, Paragraph) or len(element.rows) != len(block.rows) + 1:
            raise ValueError("Pandoc changed a Microsoft 365 configuration table.")
        element.style = "Table Grid"
        for index, (row, values) in enumerate(zip(element.rows, [block.headers, *block.rows])):
            cells = row._tr.tc_lst
            if block.keep_rows_whole and not row._tr.xpath("./w:trPr/w:cantSplit"):
                row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            if len(cells) != len(values):
                raise ValueError("Pandoc changed a Microsoft 365 configuration table.")
            # The shared Enfrasys table formatter sets the repeating header itself.
            for header in row._tr.xpath("./w:trPr/w:tblHeader"):
                header.getparent().remove(header)
            for cell_xml, expected in zip(cells, values):
                cell = _Cell(cell_xml, element)
                if len(cell.paragraphs) != 1:
                    raise ValueError("Pandoc changed a Microsoft 365 configuration cell.")
                paragraph = cell.paragraphs[0]
                restore_literal(paragraph, expected)
                paragraph.style = "Normal"
                # Keep the first row with its table and the final row with the caption. A status table has no
                # caption: its rows stay together and its heading keeps with it, but it is not chained onwards.
                paragraph.paragraph_format.keep_with_next = (
                    index < len(block.rows) if block.kind == "status" else
                    index in (0, len(block.rows))
                    or block.keep_last_rows > 0 and index >= len(block.rows) - block.keep_last_rows + 1
                )
    return contents


BODY_HEADING_STYLE = "Body Heading {}"


def body_heading_style(doc, level):
    """Heading N look with body-text outline level (w:outlineLvl 9): Word's TOC \\o and \\u switches skip it,
    so it stays out of the contents after a full field update, whatever the TOC depth."""
    name = BODY_HEADING_STYLE.format(level)
    if name not in doc.styles:
        style = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style.base_style = doc.styles[f"Heading {level}"]
        style.next_paragraph_style = doc.styles["Normal"]
        outline = OxmlElement("w:outlineLvl")
        outline.set(qn("w:val"), "9")
        style.element.get_or_add_pPr().append(outline)
    return name


def apply_typography(doc):
    for name, size in (("Normal", 11), ("Body Text", 11), ("List Paragraph", 11), ("Title", 28),
                       ("Heading 1", 16), ("Heading 2", 14),
                       ("Heading 3", 13), ("Heading 4", 12), ("Heading 5", 11), ("Heading 6", 11),
                       ("Caption", 10)):
        if name not in doc.styles:
            doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH, builtin=True).base_style = doc.styles["Normal"]
        style = doc.styles[name]
        style.font.name = "Segoe UI"
        style.font.size = Pt(size)
        complex_size = style.element.rPr.find(qn("w:szCs"))
        if complex_size is not None:
            complex_size.set(qn("w:val"), str(size * 2))
        fonts = style.element.rPr.rFonts
        for attribute in tuple(fonts.attrib):
            if attribute.lower().endswith("theme"):
                del fonts.attrib[attribute]
        for attribute in ("eastAsia", "cs"):
            fonts.set(qn("w:" + attribute), "Segoe UI")
        if name in ("Body Text", "List Paragraph"):
            style.paragraph_format.line_spacing = 1.15
            style.paragraph_format.space_before = Pt(0)
            style.paragraph_format.space_after = Pt(6)
            style.paragraph_format.alignment = (
                WD_ALIGN_PARAGRAPH.JUSTIFY if name == "Body Text" else WD_ALIGN_PARAGRAPH.LEFT
            )
        if name == "Heading 1":
            style.paragraph_format.space_before = Pt(12)
        if name.startswith("Heading"):
            style.font.bold = False
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
            style.element.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
            style.paragraph_format.keep_with_next = True
            style.paragraph_format.keep_together = True
            style.paragraph_format.page_break_before = False
        elif name == "Caption":
            style.font.bold = False
            style.font.italic = True
            style.font.color.rgb = RGBColor(128, 128, 128)
            style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            style.paragraph_format.space_before = Pt(4)
            style.paragraph_format.space_after = Pt(10)
            style.paragraph_format.keep_together = True
            style.paragraph_format.keep_with_next = False


def apply_table_widths(table, percentages):
    width = sum(column.width for column in table.columns)
    widths = [round(width * percent / 100) for percent in percentages]
    for column, value in zip(table.columns, widths):
        column.width = value
    for row in table.rows:
        for cell, value in zip(row._tr.tc_lst, widths):
            _Cell(cell, table).width = value


def apply_inventory_widths(tables, blocks):
    for table, block in zip(tables, (block for block in blocks if isinstance(block, ReportTable))):
        if block.widths:
            apply_table_widths(table, block.widths)


# The light-blue band of the shared Enfrasys table formatter (doc_styles._fix_tables, ENFRASYS_BLUE_LIGHT).
STATUS_LABEL_FILL = "D6E4F0"
# The Setting | Value split of the shared formatter, so status tables line up with configuration tables.
STATUS_TABLE_WIDTHS = (35, 65)


def apply_status_tables(tables, blocks):
    """Restyle compact status tables after the shared table formatter: no blue header row and no repeating header;
    a light-blue bold label cell and a body-text value cell."""
    for table, block in zip(tables, (block for block in blocks if isinstance(block, ReportTable))):
        if block.kind != "status":
            continue
        for header in table._tbl.xpath("./w:tr/w:trPr/w:tblHeader"):
            header.getparent().remove(header)
        apply_table_widths(table, STATUS_TABLE_WIDTHS)
        for row in table.rows:
            if not row._tr.xpath("./w:trPr/w:cantSplit"):
                row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
            for position, cell_xml in enumerate(row._tr.tc_lst):
                properties = cell_xml.get_or_add_tcPr()
                for shading in properties.findall(qn("w:shd")):
                    properties.remove(shading)
                if position == 0:
                    shading = OxmlElement("w:shd")
                    shading.set(qn("w:val"), "clear")
                    shading.set(qn("w:color"), "auto")
                    shading.set(qn("w:fill"), STATUS_LABEL_FILL)
                    properties.append(shading)
                for paragraph in _Cell(cell_xml, table).paragraphs:
                    for run in paragraph.runs:
                        run.bold = position == 0
                        run.font.color.rgb = None


def place_logo(paragraph, image, *, width=None, height=None, max_width=None, before=None):
    paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    if before is not None:
        paragraph.paragraph_format.space_before = Pt(before)
    picture = paragraph.add_run().add_picture(image, width=width, height=height)
    if max_width is not None and picture.width > max_width:
        picture.height = round(picture.height * max_width / picture.width)
        picture.width = max_width


def reset_template_headers(doc):
    """Clear the reference template's own header and footer content before the Enfrasys running header is set."""
    for section in doc.sections:
        for part in (section.header, section.first_page_header, section.even_page_header,
                     section.footer, section.first_page_footer, section.even_page_footer):
            if not part.is_linked_to_previous:
                paragraph = part.paragraphs[0]
                paragraph.clear()
                for element in list(paragraph._p.getparent()):
                    if element is not paragraph._p:
                        element.getparent().remove(element)


def apply_header_footer(doc, client, project, document_type, logo):
    """Shared Enfrasys running header and footer, with the client logo in the header's client cell."""
    _apply_header_footer(doc, f"{text(client)} | {text(project)}", None, document_type, " | ")
    if logo:
        # The shared formatter creates a two-cell running header and accepts file paths for logos.
        client_cell = doc.sections[0].header.tables[-1].cell(0, 0)
        place_logo(client_cell.paragraphs[0], logo, height=Inches(0.6), max_width=Inches(2.8))


def fix_tables(doc):
    """Shared Enfrasys table formatting (doc_styles._fix_tables), reused unchanged."""
    _fix_tables(doc)


def apply_page_numbering(doc, control_title, summary):
    properties = doc.sections[0]._sectPr
    for anchor, kind, start in ((control_title, "decimal", None), (summary, "lowerRoman", "1")):
        section_break = anchor.insert_paragraph_before()
        section_break.paragraph_format.space_before = Pt(0)
        section_break.paragraph_format.space_after = Pt(0)
        section_break.paragraph_format.line_spacing = Pt(1)
        section_break.paragraph_format.keep_with_next = False
        section_break.add_run().font.size = Pt(1)
        section_break._p.get_or_add_pPr().append(deepcopy(properties))
        anchor.paragraph_format.page_break_before = False
        set_section_number_format(doc.sections[-2], kind, start, cover=anchor is control_title)
    # Continue the front-matter count in Arabic, as in the human reference.
    set_section_number_format(doc.sections[-1], "decimal")


def set_section_number_format(section, kind, start=None, *, cover=False):
    section.different_first_page_header_footer = cover
    properties = section._sectPr
    existing = properties.find(qn("w:pgNumType"))
    if existing is not None:
        properties.remove(existing)
    number = OxmlElement("w:pgNumType")
    number.set(qn("w:fmt"), kind)
    if start is not None:
        number.set(qn("w:start"), start)
    properties.insert_element_before(number, "w:cols", "w:formProt", "w:vAlign", "w:noEndnote",
                                     "w:titlePg", "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid")
