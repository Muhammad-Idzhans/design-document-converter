"""Microsoft 365 Final Configuration document assembly: generation workspace, cover page, document control,
the native Word TOC with cached page numbers, embedded Excel workbooks and final DOCX output.

Processing order (unchanged): report blocks -> embedded-table markers -> M365_FINAL_CONFIG_DOCUMENT.md ->
Pandoc -> header/footer and typography -> converted-body validation -> cover, document control and TOC ->
page numbering and table formatting -> TOC page cache -> workbook embedding. The final document is never
re-saved through LibreOffice; only a temporary copy is laid out to read TOC page numbers.
"""
import json
import logging
import os
import re
import shutil
import subprocess
import sys
from collections.abc import Mapping, Sequence
from contextlib import contextmanager
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor

import config
from config import _get_soffice
from m365_doc_styles import (apply_header_footer, apply_inventory_widths, apply_page_numbering, apply_status_tables,
                             apply_table_widths, apply_typography, convert_markdown_file, fix_tables,
                             format_converted_body, place_logo, reset_template_headers)
from m365_final_config_agents import (ReportParagraph, ReportTable, ServiceSection, emphasized, entra_service_section,
                                      report_blocks, report_client_name, text, write_markdown_file)


# Verbatim from the human M365 reference for internal draft use only.
DOCUMENT_CONTROL_LEGAL_DRAFT = (
    (
        "Terms of Use",
        "This work may be used “as-is” by any interested party. You may copy, adapt, and redistribute this document "
        "for non-commercial use or for your own internal use in a commercial setting. ",
        "However, you may not republish this document, nor may you publish or distribute any adaptation of this "
        "document for other than non-commercial use or your own internal use, without first obtaining express "
        "written approval from Enfrasys Solutions Sdn Bhd",
    ),
    (
        "Disclaimer",
        "The Author and Enfrasys Solutions Sdn Bhd. shall have neither liability nor responsibility to any person "
        "or entity with respect to the loss or damages arising from the information contained in this work. This work "
        "may include inaccuracies or typographical errors and solely represent the opinions of the Author. Changes "
        "are periodically made to this document without notice. ",
        "Due to the rapid growth of various technologies, the Author and Enfrasys Solution Sdn Bhd. cannot guarantee "
        "the accuracy of the information presented after the date of publication.",
    ),
    (
        "Trademarks",
        "The names of actual companies, service marks, trademarks or products mentioned herein may be the trademarks "
        "of their respective owners. Use of terms within this work should not be regarded as affecting the validity of "
        "any trademark or service mark. ",
        "Enfrasys Solutions Sdn Bhd. may have patents, patent applications, trademarks, copyrights, or other "
        "intellectual property rights covering subject matter in this document. Except as expressly provided in any "
        "written license agreement from Enfrasys Solutions Sdn Bhd.; the furnishing of this document does not give "
        "you any license to those items",
    ),
)
logger = logging.getLogger(__name__)
# The first pass includes cold LibreOffice profile startup and the full document layout.
TOC_LAYOUT_TIMEOUT_SECONDS = 75
# Run with an interpreter that already provides LibreOffice's UNO bindings.
TOC_LAYOUT_SCRIPT = """
import json
import sys
import time
import uno
from com.sun.star.beans import PropertyValue

pipe, url, stop = sys.argv[1:]
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for attempt in range(160 if url else 1):
    try:
        context = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(0.25)
else:
    sys.exit(1)
desktop = context.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", context)

def setting(name, value):
    prop = PropertyValue()
    prop.Name, prop.Value = name, value
    return prop

try:
    if url:
        doc = desktop.loadComponentFromURL(url, "_blank", 0, (
            setting("Hidden", True), setting("ReadOnly", True),
            setting("MacroExecutionMode", uno.getConstantByName("com.sun.star.document.MacroExecMode.NEVER_EXECUTE")),
            setting("UpdateDocMode", uno.getConstantByName("com.sun.star.document.UpdateDocMode.NO_UPDATE")),
        ))
        if doc is None:
            sys.exit(1)
        try:
            indexes = doc.getDocumentIndexes()
            if indexes.getCount() != 1:
                sys.exit(1)
            index = indexes.getByIndex(0)
            index.update()
            print(json.dumps(index.Anchor.String.splitlines()))
        finally:
            doc.close(True)
finally:
    if stop == "yes":
        desktop.terminate()
"""


def table_presentation(table: ReportTable, *, row_limit=80, wide_columns=9,
                       page_limit=8) -> str:
    """Keep summaries in Word; embed only oversized validated inventories/details."""
    if table.kind not in {"inventory", "detail", "configuration"} or not table.rows:
        return "word"
    if table.prefer_workbook:
        return "excel"
    columns = len(table.headers)
    width = sum(table.widths) if table.widths else columns * 16
    estimated_pages = len(table.rows) * max(1, (width + 99) // 100) / 35
    if table.kind == "configuration":
        return "excel" if (len(table.rows) >= 250 or columns >= 12 and len(table.rows) >= 5
                           or estimated_pages > 16) else "word"
    return "excel" if (len(table.rows) >= row_limit or
                       columns >= wide_columns and len(table.rows) >= 5 or
                       estimated_pages > page_limit) else "word"


# Owner decision D4 (2026-12-16): 16 embedded workbooks per document (8 before combined generation), with the
# unchanged 14 MiB workbook payload limit below. A report over either limit is refused, never truncated.
MAX_EMBEDDED_WORKBOOKS = 16
MAX_WORKBOOK_SHEETS = 8


def workbook_tables(blocks, budget):
    """Filenames of named-workbook tables that fit the budget, in document order; each table keeps its caption."""
    sheets = {}
    for index, block in enumerate(blocks):
        if isinstance(block, ReportTable) and block.workbook and block.rows:
            if (index + 1 >= len(blocks) or not isinstance(blocks[index + 1], ReportParagraph)
                    or blocks[index + 1].style != "Caption"):
                raise ValueError("A workbook table is missing its caption.")
            sheets.setdefault(block.workbook[0], []).append(block)
    accepted = {}
    for filename, tables in sheets.items():
        names = [table.workbook[1] for table in tables]
        if len(accepted) < budget and len(tables) <= MAX_WORKBOOK_SHEETS and len(set(names)) == len(names):
            accepted[filename] = tables
    return accepted


def prepare_embedded_tables(blocks, reserved=0):
    """Replace oversized report tables with descriptive OLE markers before Pandoc.

    `reserved` workbooks (service workbooks such as Users.xlsx) count towards the report limit. Oversized tables
    are always embedded; named-workbook tables are embedded in document order while the limit allows, and
    otherwise stay complete Word tables."""
    from group_excel_embed import build_multi_sheet_workbook, build_tabular_workbook

    oversized = sum(1 for block in blocks if isinstance(block, ReportTable) and not block.workbook
                    and table_presentation(block) == "excel")
    named = workbook_tables(blocks, MAX_EMBEDDED_WORKBOOKS - reserved - oversized)
    prepared, workbooks = [], []
    placed = {}
    index = 0
    while index < len(blocks):
        block = blocks[index]
        if isinstance(block, ReportTable) and block.workbook and block.workbook[0] in named:
            filename, sheet = block.workbook
            tables = named[filename]
            if block.summary:
                prepared.append(ReportParagraph(text(block.summary) + (
                    "" if len(tables) == 1 else f" See the {sheet} worksheet." if filename not in placed
                    else f" See the {sheet} worksheet in {filename} above.")))
            if filename not in placed:
                number = len(workbooks) + 1
                marker, label_marker = f"M365_EXCEL_OBJECT_{number}", f"M365_EXCEL_LABEL_{number}"
                workbook = build_multi_sheet_workbook(tuple(
                    (table.workbook[1], table.headers, table.rows,
                     *((table.workbook_widths,) if table.workbook_widths else ())) for table in tables))
                if sum(len(item[3]) for item in workbooks) + len(workbook) > 14 * 1024 * 1024:
                    raise ValueError("The report exceeds the embedded workbook payload limit.")
                prepared.extend((ReportParagraph(marker), ReportParagraph(label_marker)))
                workbooks.append((filename, marker, label_marker, workbook))
                placed[filename] = True
            index += 2
            continue
        if isinstance(block, ReportTable) and not block.workbook and table_presentation(block) == "excel":
            if (index + 1 >= len(blocks) or not isinstance(blocks[index + 1], ReportParagraph)
                    or blocks[index + 1].style != "Caption"):
                raise ValueError("An oversized table is missing its caption.")
            caption = blocks[index + 1].value
            title = re.sub(r"^Table [0-9]+\. ", "", caption)
            number = len(workbooks) + 1
            if number + reserved > MAX_EMBEDDED_WORKBOOKS:
                raise ValueError("The report exceeds the embedded workbook limit.")
            slug = re.sub(r"[^A-Za-z0-9]+", "_", title).strip("_")[:35]
            filename = f"Report_{(slug or 'Inventory')[:30]}_{number}.xlsx"
            marker = f"M365_EXCEL_OBJECT_{number}"
            label_marker = f"M365_EXCEL_LABEL_{number}"
            sheet_name = (title[:31] or "Inventory").replace("/", "-").replace("\\", "-")
            sheet_name = re.sub(r"[\[\]:*?]", "-", sheet_name)
            workbook = build_tabular_workbook(
                block.headers, block.rows if block.excel_rows is None else block.excel_rows, worksheet_name=sheet_name,
                widths=block.workbook_widths or None, formats=block.excel_formats or None,
                max_rows=16000)  # a record can take several rows, for example a DLP rule
            if sum(len(item[3]) for item in workbooks) + len(workbook) > 14 * 1024 * 1024:
                raise ValueError("The report exceeds the embedded workbook payload limit.")
            # The workbook title is a heading in the body only: never a Table of Contents entry, at any TOC depth.
            prepared.extend((
                *((ReportParagraph(f"{len(block.rows)} records are available in the embedded workbook."),)
                  if block.count_note else ()),
                ReportParagraph("Detailed " + title.replace(" inventory", " Inventory")
                                .replace(" details", " Details"), level=4, toc=False),
                ReportParagraph(marker), ReportParagraph(label_marker),
            ))
            workbooks.append((filename, marker, label_marker, workbook))
            index += 2
            continue
        prepared.append(block)
        index += 1
    captions = (block for block in prepared if isinstance(block, ReportParagraph) and block.style == "Caption")
    for number, caption in enumerate(captions, 1):
        caption.value = re.sub(r"^Table [0-9]+\. ", f"Table {number}. ", caption.value)
    return prepared, workbooks


def add_contents(doc, before, contents, toc_depth=3):
    """Cache linked headings so the contents work before a Word field update."""
    section = doc.sections[0]
    right_edge = section.page_width - section.left_margin - section.right_margin
    for level in range(1, toc_depth + 1):
        name = f"TOC {level}"
        style = doc.styles[name] if name in doc.styles else doc.styles.add_style(
            name, WD_STYLE_TYPE.PARAGRAPH, builtin=True
        )
        style.base_style = doc.styles["Normal"]
        style.font.name = "Segoe UI"
        style.font.size = Pt(11)
        style.paragraph_format.left_indent = Pt((level - 1) * 22)
        style.paragraph_format.space_before = Pt(0)
        style.paragraph_format.space_after = Pt(4)
        style.paragraph_format.keep_together = True
        style.paragraph_format.keep_with_next = False
        style.paragraph_format.tab_stops.clear_all()
        style.paragraph_format.tab_stops.add_tab_stop(right_edge, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)

    def field_marker(paragraph, kind):
        marker = OxmlElement("w:fldChar")
        marker.set(qn("w:fldCharType"), kind)
        if kind == "begin":
            marker.set(qn("w:dirty"), "true")  # Word should refresh the TOC after its own pagination.
        paragraph.add_run()._r.append(marker)

    entries = []
    for index, (level, heading) in enumerate(contents, 1):
        bookmark_name = f"EntraContents{index}"
        start = OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"), str(index))
        start.set(qn("w:name"), bookmark_name)
        end = OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"), str(index))
        heading.runs[0]._r.addprevious(start)
        heading._p.append(end)

        entry = before.insert_paragraph_before(style=f"TOC {level}")
        if index == 1:
            field_marker(entry, "begin")
            instruction = OxmlElement("w:instrText")
            instruction.set(qn("xml:space"), "preserve")
            instruction.text = f' TOC \\o "1-{toc_depth}" \\h \\z '
            entry.add_run()._r.append(instruction)
            field_marker(entry, "separate")
        link = OxmlElement("w:hyperlink")
        link.set(qn("w:anchor"), bookmark_name)
        link.append(entry.add_run(heading.text, style="Hyperlink")._r)
        entry._p.append(link)
        entries.append((entry, link, bookmark_name, heading.text))
        if index == len(contents):
            field_marker(entry, "end")

    settings = doc.settings.element
    update = settings.find(qn("w:updateFields"))
    if update is None:
        update = OxmlElement("w:updateFields")
        settings.insert_element_before(update, "w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr",
                                       "w:compat", "w:rsids", "m:mathPr")
    update.set(qn("w:val"), "true")
    return entries


def read_toc_labels(python, pipe, source, entries, *, stop=False):
    result = subprocess.run(
        [str(python), "-c", TOC_LAYOUT_SCRIPT, pipe, source.as_uri(), "yes" if stop else "no"],
        capture_output=True, check=True, timeout=TOC_LAYOUT_TIMEOUT_SECONDS,
    )
    lines = json.loads(result.stdout)
    if len(lines) != len(entries):
        raise ValueError("The layout engine returned a different number of contents entries.")
    labels = []
    for line, (_, _, _, heading) in zip(lines, entries):
        title, separator, label = line.rpartition("\t")
        if not separator or " ".join(title.split()) != " ".join(heading.split()) or not label.isdecimal():
            raise ValueError("The layout engine returned an unmatched contents entry.")
        labels.append(label)
    return labels


def add_cached_toc_labels(entries, labels):
    for (paragraph, link, bookmark, _), label in zip(entries, labels):
        # Use separate runs so browser preview can display the cached result and Word can refresh it.
        runs = [paragraph.add_run("\t"), paragraph.add_run(), paragraph.add_run(), paragraph.add_run(),
                paragraph.add_run(label), paragraph.add_run()]
        for index, value in ((1, "begin"), (3, "separate"), (5, "end")):
            marker = OxmlElement("w:fldChar")
            marker.set(qn("w:fldCharType"), value)
            runs[index]._r.append(marker)
        instruction = OxmlElement("w:instrText")
        instruction.set(qn("xml:space"), "preserve")
        instruction.text = f" PAGEREF {bookmark} \\h "
        runs[2]._r.append(instruction)
        # The last entry already has the outer TOC end marker. Keep it after the cached page field.
        previous = link
        for run in runs:
            previous.addnext(run._r)
            previous = run._r


def document_bytes(doc):
    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def cache_toc_pages(doc, entries):
    original = document_bytes(doc)
    try:
        soffice = Path(_get_soffice()).resolve()
        python = soffice.with_name("python.exe") if os.name == "nt" else Path(sys.executable)
        if os.name != "nt" and Path("/usr/bin/python3").is_file():
            python = Path("/usr/bin/python3")
        if not python.is_file():
            logger.warning("M365 TOC cache skipped: layout interpreter unavailable.")
            return original
        if os.name == "nt" and soffice.with_suffix(".com").is_file():
            soffice = soffice.with_suffix(".com")

        with TemporaryDirectory(prefix="entra-toc-") as temporary:
            work = Path(temporary)
            source = work / "report.docx"
            source.write_bytes(original)
            pipe = "EntraTOC" + uuid4().hex
            office = subprocess.Popen(
                [str(soffice), f"-env:UserInstallation={(work / 'profile').as_uri()}", "--headless",
                 "--nodefault", "--norestore", f"--accept=pipe,name={pipe};urp;StarOffice.ServiceManager"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            )
            try:
                labels = read_toc_labels(python, pipe, source, entries)
                add_cached_toc_labels(entries, labels)
                updated = document_bytes(doc)
                source.write_bytes(updated)
                if read_toc_labels(python, pipe, source, entries, stop=True) == labels:
                    return updated
                logger.warning("M365 TOC cache skipped: page labels changed on validation.")
            finally:
                if office.poll() is None:
                    try:
                        subprocess.run([str(python), "-c", TOC_LAYOUT_SCRIPT, pipe, "", "yes"],
                                       capture_output=True, timeout=3)
                        office.wait(timeout=3)
                    except (OSError, subprocess.TimeoutExpired):
                        office.kill()
                        office.wait()
    except subprocess.TimeoutExpired:
        logger.warning("M365 TOC cache skipped: layout deadline exceeded.")
    except ValueError:
        logger.warning("M365 TOC cache skipped: layout results did not match the contents.")
    except Exception:
        # Never log raw LibreOffice output, document paths or headings.
        logger.warning("M365 TOC cache skipped: layout engine unavailable.")
    return original


def add_cover_text(anchor, value, *, size=11, bold=False, before=None, after=None):
    paragraph = anchor.insert_paragraph_before()
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if before is not None:
        paragraph.paragraph_format.space_before = Pt(before)
    if after is not None:
        paragraph.paragraph_format.space_after = Pt(after)
    block = value if isinstance(value, ReportParagraph) else ReportParagraph(text(value))
    start = 0
    for first, last in block.strong:
        if first > start:
            paragraph.add_run(block.value[start:first])
        paragraph.add_run(block.value[first:last]).bold = True
        start = last
    if start < len(block.value):
        paragraph.add_run(block.value[start:])
    for run in paragraph.runs:
        run.font.name = "Segoe UI"
        run.font.size = Pt(size)
        run.font.color.rgb = RGBColor(0, 0, 0)
        if bold:
            run.bold = True
    return paragraph


def add_cover(anchor, project, client, logo):
    def divider(width, before=None):
        paragraph = anchor.insert_paragraph_before()
        if before is not None:
            paragraph.paragraph_format.space_before = Pt(before)
        borders = OxmlElement("w:pBdr")
        bottom = OxmlElement("w:bottom")
        for key, value in (("val", "single"), ("sz", str(width)), ("space", "1"), ("color", "000000")):
            bottom.set(qn(f"w:{key}"), value)
        borders.append(bottom)
        paragraph._p.get_or_add_pPr().insert_element_before(borders, "w:spacing")

    divider(144)
    add_cover_text(anchor, client.upper(), size=22, bold=True, before=6)
    add_cover_text(anchor, project, size=22, bold=True, before=24)
    add_cover_text(anchor, "Final Configuration", size=22, before=24)
    if logo:
        place_logo(anchor.insert_paragraph_before(), logo, height=Inches(1.5), max_width=Inches(3), before=40)
    # One spacing value replaces the block of blank paragraphs in the Azure reference cover.
    divider(8, before=108)
    add_cover_text(anchor, "Abstract", bold=True, before=6)
    add_cover_text(anchor, emphasized(f"This document describes the final configuration of {project} for {client}.",
                                     project, client), before=6)
    add_cover_text(anchor, "Prepared By", before=40)
    brand = Path(__file__).with_name("enfrasys-logo.jpg")
    if brand.is_file():
        place_logo(anchor.insert_paragraph_before(), str(brand), width=Inches(1.5), before=10)
    else:
        add_cover_text(anchor, "Enfrasys", before=10)


# A newly generated document is the initial version of its Change Record.
INITIAL_VERSION = "1.0"


def add_document_control(doc, anchor, generated_date, client, author=None):
    """Change Record and Distribution List. The author is the verified display name of the signed-in operator who
    generated the document, when the server supplied one; otherwise Not recorded."""
    def table_before(headers):
        table = doc.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        for cell, header in zip(table.rows[0].cells, headers):
            cell.text = header
        anchor._p.addprevious(table._tbl)
        return table

    change_title = add_cover_text(anchor, "Change Record", size=14, bold=True)
    change_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    change_title.paragraph_format.page_break_before = True
    change_title.paragraph_format.keep_with_next = True
    changes = table_before(("Date", "Author", "Version", "Change Reference"))
    for cell, value in zip(changes.add_row().cells, (
        f"{generated_date.isoformat()} (UTC)", text(author) if author else "Not recorded", INITIAL_VERSION,
        "Initial generation of this file",
    )):
        cell.text = value

    distribution_title = add_cover_text(anchor, "Distribution List", size=14, bold=True, before=12)
    distribution_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    distribution_title.paragraph_format.keep_with_next = True
    distribution = table_before(("Name", "Position / Team"))
    for company in (client, "Enfrasys Solutions Sdn Bhd"):
        name, position = distribution.add_row().cells
        name.text = text(company)
        position.text = "IT Team"

    for title, *paragraphs in DOCUMENT_CONTROL_LEGAL_DRAFT:
        heading = add_cover_text(anchor, title, size=8, bold=True, before=12, after=0)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
        heading.paragraph_format.left_indent = Inches(2.3)
        heading.paragraph_format.line_spacing = 1.0
        heading.paragraph_format.keep_with_next = True
        for value in paragraphs:
            paragraph = add_cover_text(anchor, value, size=8, before=0, after=0)
            paragraph.paragraph_format.left_indent = Inches(2.3)
            paragraph.paragraph_format.line_spacing = 1.0

    return change_title, changes, distribution


# Each generation writes M365_FINAL_CONFIG_DOCUMENT.md into its own temporary directory (created owner-only by
# tempfile.mkdtemp under the server account's temp folder). It is removed as soon as Pandoc has read it, on success
# and on failure. It is never uploaded, logged or served.
# Markdown workspaces live under the shared Azure upload root (config.UPLOAD_DIR, which follows OUTPUT_DIR), but in an
# isolated subdirectory: Azure's thumbnail route serves any existing file in UPLOAD_DIR/<task_id>/ without an ownership
# check, while the "entra-" prefix keeps this folder out of Azure's task delete and cleanup paths.
WORKSPACE_ROOT = "entra-m365-workspaces"
TASK_LABEL = re.compile(r"entra-[a-f0-9]{32}")


def workspace_root():
    upload_dir = Path(config.UPLOAD_DIR)
    root = upload_dir / WORKSPACE_ROOT
    root.mkdir(mode=0o700, parents=True, exist_ok=True)
    if root.is_symlink() or not root.is_dir() or root.resolve().parent != upload_dir.resolve():
        raise RuntimeError("The Microsoft 365 generation workspace is unavailable.")
    return root


@contextmanager
def generation_workspace(task_id=None):
    """Create UPLOAD_DIR/entra-m365-workspaces/<task_id>/ exclusively and always remove it afterwards."""
    name = task_id if isinstance(task_id, str) and TASK_LABEL.fullmatch(task_id) else uuid4().hex
    workspace = workspace_root() / name
    workspace.mkdir(mode=0o700)
    try:
        yield workspace
    finally:
        shutil.rmtree(workspace, ignore_errors=True)
        if workspace.exists():
            print("[M365] Generation workspace cleanup did not complete.", file=sys.stderr)


GROUPS_WORKBOOK_MARKERS = ("GROUPS_WORKBOOK_OBJECT", "GROUPS_WORKBOOK_LABEL")
# The filename line written by group_excel_embed: 9 pt text with 10 pt after.
WORKBOOK_LABEL_SIZE_PT = 9
WORKBOOK_LABEL_AFTER_PT = 10


def reserve_workbook_icons(doc, markers):
    """Give each workbook marker paragraph the height of the final icon and filename before the layout pass, so the
    cached TOC page numbers account for the embedded objects. The TOC itself is generated unchanged."""
    from group_excel_embed import ICON_HEIGHT_PT

    objects = {marker for marker, _ in markers}
    labels = {label for _, label in markers}
    for paragraph in doc.paragraphs:
        if paragraph.text in objects:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(0)
            paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            paragraph.paragraph_format.line_spacing = Pt(ICON_HEIGHT_PT)
        elif paragraph.text in labels:
            paragraph.paragraph_format.space_before = Pt(0)
            paragraph.paragraph_format.space_after = Pt(WORKBOOK_LABEL_AFTER_PT)
            paragraph.paragraph_format.line_spacing = 1.0
            for run in paragraph.runs:
                run.font.size = Pt(WORKBOOK_LABEL_SIZE_PT)


def build_report(project, client, tenant, captured, sections, logo=None, *, overviews=None, task_id=None,
                 author=None):
    service = entra_service_section(client, captured, sections, overviews)
    return build_m365_report(project, client, tenant, [service], logo, overviews=overviews, task_id=task_id,
                             author=author)


def build_m365_report(project, client, tenant, services: Sequence[ServiceSection], logo=None, *,
                      verified_tenant_display_name=None, group_workbook: bytes | None = None,
                      overviews: Mapping[str, str] | None = None, task_id: str | None = None,
                      author: str | None = None):
    """Render selected service sections from validated results and explicit collection sources."""
    client = report_client_name(client, verified_tenant_display_name)
    generated_date = datetime.now(timezone.utc).date()
    blocks = report_blocks(project, client, tenant, services, overviews)
    service_workbooks = tuple(item for service in services for item in service.embedded_workbooks)
    # Mandatory workbooks (service workbooks such as Users.xlsx and All_Mailboxes.xlsx, and Groups.xlsx) reserve their
    # slots before optional named or oversized-table workbooks are placed.
    mandatory = len(service_workbooks) + (group_workbook is not None)
    blocks, embedded_tables = prepare_embedded_tables(blocks, mandatory)
    if (len(embedded_tables) + mandatory > MAX_EMBEDDED_WORKBOOKS
            or sum(len(item[3]) for item in (*embedded_tables, *service_workbooks))
            + len(group_workbook or b"") > 14 * 1024 * 1024):
        raise ValueError("The report exceeds the embedded workbook limit.")
    with generation_workspace(task_id) as workspace:
        doc = convert_markdown_file(write_markdown_file(blocks, workspace))
    reset_template_headers(doc)
    apply_typography(doc)
    included = [service.name for service in services if service.categories or len(services) == 1]
    document_type = f"{included[0]} Final Configuration" if len(included) == 1 else "Microsoft 365 Final Configuration"
    apply_header_footer(doc, client, project, document_type, logo)
    doc.core_properties.last_modified_by = "Enfrasys"
    doc.core_properties.title = document_type
    doc.core_properties.author = "Enfrasys"

    toc_depth = 4 if any(service.service_id == "purview" for service in services) else 3
    contents = format_converted_body(doc, blocks, toc_depth)
    configuration_tables = doc.tables
    summary = contents[0][1]
    add_cover(summary, project, client, logo)
    control_title, changes, distribution = add_document_control(doc, summary, generated_date, client, author)
    toc_title = add_cover_text(summary, "Table of Contents", size=15, bold=True, after=12)
    toc_title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    toc_title.paragraph_format.page_break_before = True
    toc_title.paragraph_format.keep_with_next = True

    entries = add_contents(doc, summary, contents, toc_depth)
    apply_page_numbering(doc, control_title, summary)
    fix_tables(doc)
    apply_table_widths(changes, (20, 19, 11, 50))
    apply_table_widths(distribution, (35, 65))
    apply_inventory_widths(configuration_tables, blocks)
    apply_status_tables(configuration_tables, blocks)
    reserve_workbook_icons(doc, [(marker, label) for _, marker, label, _ in (*embedded_tables, *service_workbooks)]
                           + ([GROUPS_WORKBOOK_MARKERS] if group_workbook is not None else []))
    document = cache_toc_pages(doc, entries)
    if embedded_tables:
        from group_excel_embed import embed_excel_workbook
        for filename, marker, label_marker, workbook in embedded_tables:
            document = embed_excel_workbook(document, workbook, filename=filename,
                                            marker=marker, label_marker=label_marker)
    if service_workbooks:
        from group_excel_embed import embed_excel_workbook
        for filename, marker, label_marker, workbook in service_workbooks:
            document = embed_excel_workbook(document, workbook, filename=filename,
                                            marker=marker, label_marker=label_marker)
    if group_workbook is not None:
        from group_excel_embed import embed_groups_workbook
        return embed_groups_workbook(document, group_workbook)
    return document
