"""Macro-free Exchange Groups workbook and OOXML embedded-package helper.

The input rows must already have passed the Exchange snapshot validator. This
module performs no collection and does not add directory-only properties.
"""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
from datetime import date, datetime, timezone
from math import isfinite
import re
from xml.sax.saxutils import escape
import zipfile
from xml.etree import ElementTree as ET
from uuid import uuid4

import xlsxwriter


EXCEL_ICON = Path(__file__).with_name("media") / "groups_excel_icon.emf"
# The icon preview is an EMF whose frame also holds a blanked filename line: the visible icon covers only about
# 7-50% of the frame height. The VML image is cropped to the icon (fractions of the preview height) and the shape
# height shrinks by the same fraction, so the icon keeps its visible size and is not distorted. The width, and
# therefore the centre used by the filename tab, is unchanged.
ICON_WIDTH_PT = 76.15
ICON_PREVIEW_HEIGHT_PT = 49.15
ICON_CROP_TOP = 0.04
ICON_CROP_BOTTOM = 0.47
ICON_HEIGHT_PT = round(ICON_PREVIEW_HEIGHT_PT * (1 - ICON_CROP_TOP - ICON_CROP_BOTTOM), 2)


def vml_crop(fraction):
    """VML imagedata crop value in 1/65536 units."""
    return f"{round(fraction * 65536)}f"


# There is no "Security enabled" column. For distribution and mail-enabled security groups it only repeated the group
# type. A Microsoft 365 group can have either value (Microsoft Graph groups overview); no Exchange group command returns
# it, and Microsoft Graph returns securityEnabled only with a permission this application does not have.
COLUMNS = (
    ("Group ID", "groupId"), ("Group name", "displayName"),
    ("Group alias", "alias"), ("Group primary email", "primarySmtpAddress"),
    ("Description", "description"), ("Group email aliases", "emailAddresses"),
    ("Synced from on-premises", "isDirSynced"), ("Group type", "groupType"),
    ("Dynamic membership", "graphDynamicMembership"), ("Group privacy", "accessType"),
    ("Group domain", "groupDomain"), ("Has Teams", "resourceProvisioningOptions"),
    ("Created on", "createdAt"),
)


# Number formats an embedded table may request for its numeric columns.
NUMBER_FORMATS = frozenset({"0", "0.00"})


def build_tabular_workbook(headers, rows, *, worksheet_name="Inventory", widths=None, formats=None,
                           max_rows=2000) -> bytes:
    """Export an approved table without interpreting untrusted text as formulas.

    Optional `widths` (Excel character units) and `formats` (a NUMBER_FORMATS entry or None per column) apply to the
    columns; a number format applies to numeric cells only."""
    if (not isinstance(headers, (tuple, list)) or not 1 <= len(headers) <= 30
            or not all(isinstance(item, str) and 0 < len(item) <= 128 for item in headers)
            or not isinstance(rows, (tuple, list)) or len(rows) > max_rows
            or not isinstance(worksheet_name, str) or not worksheet_name
            or len(worksheet_name) > 31 or any(c in worksheet_name for c in "[]:*?/\\")
            or widths is not None and (not isinstance(widths, (tuple, list)) or len(widths) != len(headers)
                                       or any(type(width) is not int or not 8 <= width <= 120 for width in widths))
            or formats is not None and (not isinstance(formats, (tuple, list)) or len(formats) != len(headers)
                                        or any(item is not None and item not in NUMBER_FORMATS for item in formats))):
        raise ValueError("Invalid embedded Excel table shape.")
    output = BytesIO()
    book = xlsxwriter.Workbook(output, {"in_memory": True, "strings_to_urls": False,
                                         "strings_to_formulas": False})
    sheet = book.add_worksheet(worksheet_name)
    heading = book.add_format({"bold": True, "font_color": "white", "bg_color": "#4472C4", "border": 1})
    normal = book.add_format({"text_wrap": True, "valign": "top"})
    date_style = book.add_format({"num_format": "yyyy-mm-dd hh:mm:ss", "valign": "top"})
    numeric = {item: book.add_format({"num_format": item, "valign": "top"}) for item in set(formats or ()) if item}
    for col, label in enumerate(headers):
        sheet.write_string(0, col, label, heading)
        sheet.set_column(col, col, widths[col] if widths else min(45, max(17, len(label) + 3)))
    for index, row in enumerate(rows, 1):
        if not isinstance(row, (tuple, list)) or len(row) != len(headers):
            raise ValueError("Embedded Excel row width is invalid.")
        for col, value in enumerate(row):
            if value is None:
                sheet.write_string(index, col, "Not set", normal)
            elif type(value) is bool:
                sheet.write_boolean(index, col, value, normal)
            elif type(value) in (int, float) and isfinite(value):
                sheet.write_number(index, col, value, numeric[formats[col]] if formats and formats[col] else normal)
            elif isinstance(value, datetime):
                instant = value.astimezone(timezone.utc).replace(tzinfo=None) if value.tzinfo else value
                sheet.write_datetime(index, col, instant, date_style)
            elif isinstance(value, date):
                sheet.write_datetime(index, col, value, date_style)
            elif isinstance(value, str) and len(value) <= 16000:
                sheet.write_string(index, col, value, normal)
            else:
                raise ValueError("Embedded Excel cell type or size is invalid.")
    sheet.autofilter(0, 0, max(1, len(rows)), len(headers) - 1)
    sheet.freeze_panes(1, 0)
    book.close()
    data = output.getvalue()
    if len(data) > 7 * 1024 * 1024:
        raise ValueError("Embedded Excel workbook exceeds the approved payload limit.")
    return data


def build_multi_sheet_workbook(sheets) -> bytes:
    """Create one bounded, macro-free workbook from already validated report rows.

    Each sheet is (name, columns, rows) or (name, columns, rows, widths); widths are optional column widths in
    Excel character units.
    """
    if (not isinstance(sheets, (tuple, list)) or not 1 <= len(sheets) <= 8
            or any(not isinstance(item, (tuple, list)) or len(item) not in (3, 4) for item in sheets)
            or len({item[0] for item in sheets}) != len(sheets)):
        raise ValueError("Invalid embedded workbook sheets.")
    output = BytesIO()
    book = xlsxwriter.Workbook(output, {"in_memory": True, "strings_to_urls": False,
                                         "strings_to_formulas": False})
    header = book.add_format({"bold": True, "font_color": "white", "bg_color": "#4472C4", "border": 1})
    normal = book.add_format({"text_wrap": True, "valign": "top"})
    for name, columns, rows, *custom in sheets:
        widths = custom[0] if custom else None
        if (not isinstance(name, str) or not name or len(name) > 31
                or any(char in name for char in "[]:*?/\\")
                or not isinstance(columns, (tuple, list)) or not 1 <= len(columns) <= 30
                or any(not isinstance(column, str) or not 0 < len(column) <= 128 for column in columns)
                or not isinstance(rows, (tuple, list)) or len(rows) > 16000):
            book.close()
            raise ValueError("Invalid embedded workbook sheet shape.")
        if widths is not None and (not isinstance(widths, (tuple, list)) or len(widths) != len(columns)
                                   or any(type(width) is not int or not 8 <= width <= 120 for width in widths)):
            book.close()
            raise ValueError("Invalid embedded workbook column widths.")
        sheet = book.add_worksheet(name)
        for column, title in enumerate(columns):
            sheet.write_string(0, column, title, header)
            sheet.set_column(column, column, widths[column] if widths else min(52, max(18, len(title) + 4)))
        for row_index, row in enumerate(rows, 1):
            if not isinstance(row, (tuple, list)) or len(row) != len(columns):
                book.close()
                raise ValueError("Invalid embedded workbook row width.")
            for column, value in enumerate(row):
                if not isinstance(value, str) or len(value) > 16000:
                    book.close()
                    raise ValueError("Invalid embedded workbook cell.")
                sheet.write_string(row_index, column, value, normal)
        sheet.autofilter(0, 0, max(1, len(rows)), len(columns) - 1)
        sheet.freeze_panes(1, 0)
    book.close()
    data = output.getvalue()
    if len(data) > 7 * 1024 * 1024:
        raise ValueError("Embedded Excel workbook exceeds the approved payload limit.")
    return data


# Readable widths (Excel character units) in COLUMNS order: identifiers and addresses fit on one line; descriptions
# and alias lists wrap.
GROUP_WIDTHS = (38, 30, 22, 34, 45, 42, 14, 22, 18, 14, 24, 13, 22)
MAILBOX_COLUMNS = ("Display name", "Email address", "Recipient type", "Archive status", "Last modified time")
MAILBOX_WIDTHS = (32, 40, 24, 16, 22)
COVERAGE_COLUMNS = ("Collection source", "Collection status", "Records", "Notes")
FIELD_NOTE_WIDTHS = (28, 22, 100)
LIMITATION_COLUMNS = ("Field", "Status", "Explanation")
NOT_APPLICABLE = "Not applicable"
NOT_AVAILABLE = "Not available"
NOT_SET = "Not set"
MICROSOFT_365 = "Microsoft 365"
DYNAMIC_DISTRIBUTION = "Dynamic distribution"
# Each limitation states why the column shows a status instead of a value. No value is inferred from a name or a
# related property; Exchange dynamic distribution groups are Exchange recipients, not Entra directory groups.
FIELD_LIMITATIONS = (
    ("Group email aliases", "Available",
     "Only secondary email aliases are shown; the primary address and other address types are excluded. None means "
     "the list has no secondary email aliases. Not available means the list could not be read."),
    ("Group type", "Available",
     "Mail-enabled security groups are security-enabled; distribution groups are not. A Microsoft 365 Group can be "
     "either, which is not part of this report."),
    ("Has Teams", "Partially determined",
     "True means a Microsoft 365 Group explicitly reports a Team. Unknown means the group does "
     "not report a Team; older teams may omit this setting, so Unknown does not mean False. Not applicable for "
     "other group types."),
    ("Dynamic membership", "Partially determined",
     "Not available means the setting of a Microsoft 365 Group could not be read. Distribution and mail-enabled "
     "security groups have assigned members, so the value is False. Dynamic distribution groups use a different "
     "membership mechanism and are Not applicable."),
    ("Group privacy", "Available",
     "Applies to Microsoft 365 Groups only."),
)


def _row_height(values, widths, *, maximum_lines=8):
    """Row height in points for wrapped text: an estimate of the wrapped lines, capped so long text stays readable."""
    lines = 1
    for value, width in zip(values, widths):
        if isinstance(value, str):
            usable = max(1, width - 2)
            estimate = sum(max(1, -(-len(part) // usable)) for part in value.split("\n"))
            lines = max(lines, estimate)
    return 15 * min(lines, maximum_lines)


def _write_text_table(sheet, first_row, columns, rows, widths, header, normal):
    """Write a header and text-only rows; strings are never interpreted as formulas or URLs."""
    for column, title in enumerate(columns):
        sheet.write_string(first_row, column, title, header)
    for offset, row in enumerate(rows, 1):
        if len(row) != len(columns):
            raise ValueError("Invalid embedded workbook row width.")
        for column, value in enumerate(row):
            if not isinstance(value, str) or len(value) > 16000:
                raise ValueError("Invalid embedded workbook cell.")
            sheet.write_string(first_row + offset, column, value, normal)
        sheet.set_row(first_row + offset, _row_height(row, widths))


def _workbook():
    output = BytesIO()
    book = xlsxwriter.Workbook(output, {"in_memory": True, "strings_to_urls": False,
                                         "strings_to_formulas": False, "strings_to_numbers": False})
    header = book.add_format({"bold": True, "font_color": "white", "bg_color": "#4472C4", "border": 1,
                              "text_wrap": True, "valign": "top"})
    normal = book.add_format({"text_wrap": True, "valign": "top"})
    return output, book, header, normal


def _finish(output, book, label):
    book.close()
    data = output.getvalue()
    if len(data) > 7 * 1024 * 1024:
        raise ValueError(f"{label} workbook exceeds the approved payload limit.")
    return data


def _group_cell(record, field, label):
    group_type = record.get("groupType")
    if field == "resourceProvisioningOptions":
        if group_type != MICROSOFT_365:
            return NOT_APPLICABLE
        options = record.get(field)
        return "True" if isinstance(options, list) and "Team" in options else "Unknown"
    if field == "emailAddresses":
        if field not in record or not isinstance(record[field], list):
            return NOT_AVAILABLE
        return "\n".join(str(item)[5:] for item in record[field]) if record[field] else "None"
    if field.startswith("graph"):
        if field in record:
            return str(record[field])
        if label == "Dynamic membership" and group_type == MICROSOFT_365:
            # Get-UnifiedGroup IsMembershipDynamic; its actual Boolean is shown and no value is assumed.
            value = record.get("isMembershipDynamic", NOT_AVAILABLE)
            return NOT_SET if value is None else str(value) if type(value) is bool else NOT_AVAILABLE
        if group_type == DYNAMIC_DISTRIBUTION:
            return NOT_APPLICABLE
        # Microsoft Graph groups overview: these groups have no DynamicMembership group type. A room list is a
        # distribution group of room mailboxes.
        if label == "Dynamic membership" and group_type in {"Distribution", "Mail-enabled security", "Room list"}:
            return "False"
        return NOT_AVAILABLE
    if field not in record:
        return NOT_APPLICABLE if field == "accessType" and group_type != MICROSOFT_365 else NOT_AVAILABLE
    value = record[field]
    if value is None:
        return NOT_SET
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, list):
        return "; ".join(str(item) for item in value) if value else "None"
    return "None" if value == "" else str(value)


def build_groups_workbook(records, *, coverage=()) -> bytes:
    """Create the Groups workbook from validated group records.

    The Groups worksheet holds inventory rows only. Field Notes explains statuses in client-facing language.
    `coverage` remains validated for internal callers but is never included in the client workbook."""
    if len(records) > 2000:
        raise ValueError("Groups workbook exceeds the approved record limit.")
    if isinstance(coverage, str) or any(len(row) != len(COVERAGE_COLUMNS) for row in coverage):
        raise ValueError("Invalid Groups collection coverage.")
    output, book, header, normal = _workbook()
    sheet = book.add_worksheet("Groups")
    for column, width in enumerate(GROUP_WIDTHS):
        sheet.set_column(column, column, width)
    rows = [tuple(_group_cell(record, field, label) for label, field in COLUMNS) for record in records]
    _write_text_table(sheet, 0, [label for label, _ in COLUMNS], rows, GROUP_WIDTHS, header, normal)
    sheet.autofilter(0, 0, max(1, len(rows)), len(COLUMNS) - 1)
    sheet.freeze_panes(1, 0)

    notes = book.add_worksheet("Field Notes")
    for column, width in enumerate(FIELD_NOTE_WIDTHS):
        notes.set_column(column, column, width)
    _write_text_table(notes, 0, LIMITATION_COLUMNS, FIELD_LIMITATIONS, FIELD_NOTE_WIDTHS, header, normal)
    notes.freeze_panes(1, 0)
    return _finish(output, book, "Groups")


def build_mailboxes_workbook(rows) -> bytes:
    """All_Mailboxes.xlsx: every validated mailbox row, text only, with a frozen, filtered header."""
    if not isinstance(rows, (list, tuple)) or len(rows) > 2000:
        raise ValueError("All Mailboxes workbook exceeds the approved record limit.")
    output, book, header, normal = _workbook()
    sheet = book.add_worksheet("All Mailboxes")
    for column, width in enumerate(MAILBOX_WIDTHS):
        sheet.set_column(column, column, width)
    _write_text_table(sheet, 0, MAILBOX_COLUMNS, [tuple(row) for row in rows], MAILBOX_WIDTHS, header, normal)
    sheet.autofilter(0, 0, max(1, len(rows)), len(MAILBOX_COLUMNS) - 1)
    sheet.freeze_panes(1, 0)
    return _finish(output, book, "All Mailboxes")


def embed_groups_workbook(docx: bytes, workbook: bytes, *, marker="GROUPS_WORKBOOK_OBJECT") -> bytes:
    return embed_excel_workbook(docx, workbook, filename="Groups.xlsx", marker=marker,
                                label_marker="GROUPS_WORKBOOK_LABEL")


def embed_excel_workbook(docx: bytes, workbook: bytes, *, filename: str,
                         marker: str, label_marker: str) -> bytes:
    """Replace a unique text marker with an internal Excel embedded package.

    The OOXML package relationship and OLE object refer to the same workbook.
    Word Desktop interaction still requires manual acceptance on a real file.
    """
    if (not re.fullmatch(r"[A-Za-z][A-Za-z0-9_-]{0,45}\.xlsx", filename)
            or not re.fullmatch(r"[A-Z0-9_]{8,80}", marker)
            or not re.fullmatch(r"[A-Z0-9_]{8,80}", label_marker)
            or marker == label_marker):
        raise ValueError("Invalid embedded Excel marker or filename.")
    if not zipfile.is_zipfile(BytesIO(workbook)):
        raise ValueError("Workbook is not an XLSX package.")
    with zipfile.ZipFile(BytesIO(workbook)) as check:
        if "xl/workbook.xml" not in check.namelist() or any("vbaProject" in n for n in check.namelist()):
            raise ValueError("Workbook is not macro-free XLSX.")
    src = zipfile.ZipFile(BytesIO(docx))
    parts = {name: src.read(name) for name in src.namelist()}
    embedded_path = f"word/embeddings/{filename}"
    icon_path = f"word/media/{filename[:-5].lower()}_excel_icon.emf"
    if embedded_path in parts or icon_path in parts:
        raise ValueError("The workbook object is already embedded.")
    document = parts["word/document.xml"].decode("utf-8")
    if document.count(marker) != 1 or document.count(label_marker) != 1:
        raise ValueError("Exactly one workbook object and label marker are required.")
    relationships = ET.fromstring(parts["word/_rels/document.xml.rels"])
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    used = {item.get("Id") for item in relationships}
    def next_id():
        n = 1
        while f"rId{n}" in used:
            n += 1
        used.add(f"rId{n}")
        return f"rId{n}"
    package_id, image_id = next_id(), next_id()
    ET.SubElement(relationships, f"{{{rel_ns}}}Relationship", {
        "Id": package_id,
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
        "Target": f"embeddings/{filename}",
    })
    ET.SubElement(relationships, f"{{{rel_ns}}}Relationship", {
        "Id": image_id,
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "Target": f"media/{filename[:-5].lower()}_excel_icon.emf",
    })
    parts["word/_rels/document.xml.rels"] = ET.tostring(relationships, encoding="utf-8", xml_declaration=True)
    icon = EXCEL_ICON.read_bytes()
    if any(text.encode("utf-16le") in icon for text in ("exel test.xlsx", "GroupData.xlsx", "Groups.xlsx")):
        raise ValueError("The Groups icon must not contain a workbook filename.")
    parts[icon_path] = icon
    parts[embedded_path] = workbook
    def unique_identifier(prefix, maximum):
        while True:
            value = f"{prefix}{1025 + uuid4().int % maximum}"
            if value not in document:
                return value

    shape_id = unique_identifier("_x0000_i", 60_000_000)
    object_id = f"_{1_000_000_000 + uuid4().int % 1_000_000_000}"
    while object_id in document:
        object_id = f"_{1_000_000_000 + uuid4().int % 1_000_000_000}"
    anchor_id = uuid4().hex[:8].upper()
    while anchor_id in document:
        anchor_id = uuid4().hex[:8].upper()
    object_xml = (
        '<w:object xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" '
        f'w:dxaOrig="1520" w:dyaOrig="985" w14:anchorId="{anchor_id}">'
        '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" '
        'o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f">'
        '<v:stroke joinstyle="miter"/><v:formulas>'
        '<v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
        '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/>'
        '<v:f eqn="prod @3 21600 pixelWidth"/><v:f eqn="prod @3 21600 pixelHeight"/>'
        '<v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
        '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
        '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/>'
        '</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
        '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
        f'<v:shape id="{shape_id}" type="#_x0000_t75" '
        f'style="width:{ICON_WIDTH_PT}pt;height:{ICON_HEIGHT_PT}pt" o:ole="">'
        f'<v:imagedata r:id="{image_id}" croptop="{vml_crop(ICON_CROP_TOP)}" '
        f'cropbottom="{vml_crop(ICON_CROP_BOTTOM)}" o:title=""/></v:shape>'
        f'<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" '
        f'ShapeID="{shape_id}" DrawAspect="Icon" ObjectID="{object_id}" r:id="{package_id}"/>'
        '</w:object>'
    )
    def marker_paragraph(value):
        target = f"<w:t>{value}</w:t>"
        position = document.find(target)
        if position < 0:
            raise ValueError("The Groups marker must be a single Word text run.")
        starts = list(re.finditer(r"<w:p(?:\s[^>]*)?>", document[:position]))
        if not starts:
            raise ValueError("The Groups marker has no Word paragraph.")
        start = starts[-1].start()
        end = document.find("</w:p>", position)
        if end < 0:
            raise ValueError("The Groups marker paragraph is incomplete.")
        end += len("</w:p>")
        paragraph = document[start:end]
        if paragraph.count("<w:t>") != 1 or target not in paragraph:
            raise ValueError("The Groups marker paragraph contains other content.")
        return start, end, paragraph

    label_start, label_end, _ = marker_paragraph(label_marker)
    label_xml = (
        '<w:p><w:pPr><w:tabs><w:tab w:pos="760" w:val="center"/></w:tabs>'
        '<w:spacing w:before="0" w:after="200"/></w:pPr><w:r><w:rPr>'
        f'<w:sz w:val="18"/></w:rPr><w:tab/><w:t>{escape(filename)}</w:t></w:r></w:p>'
    )
    document = document[:label_start] + label_xml + document[label_end:]
    object_start, object_end, paragraph = marker_paragraph(marker)
    # Single line spacing so the paragraph is no taller than the cropped icon; the filename follows directly.
    spacing = '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
    # The report reserves the icon height on the marker paragraph for the pre-embedding layout pass (TOC pages);
    # that spacing-only paragraph property is replaced by the final object spacing.
    paragraph = re.sub(r"<w:pPr><w:spacing [^<>]*/></w:pPr>", "<w:pPr/>", paragraph, count=1)
    if "<w:pPr/>" in paragraph:
        paragraph = paragraph.replace("<w:pPr/>", spacing, 1)
    elif "<w:pPr" not in paragraph:
        opening = re.match(r"<w:p(?:\s[^>]*)?>", paragraph)
        if not opening:
            raise ValueError("The Groups object paragraph has an unexpected layout.")
        paragraph = paragraph[:opening.end()] + spacing + paragraph[opening.end():]
    else:
        raise ValueError("The Groups object paragraph has an unexpected layout.")
    paragraph = paragraph.replace(f"<w:t>{marker}</w:t>", object_xml)
    document = document[:object_start] + paragraph + document[object_end:]
    if marker in document or label_marker in document:
        raise ValueError("The Groups markers were not replaced.")
    parts["word/document.xml"] = document.encode("utf-8")
    types_ns = "http://schemas.openxmlformats.org/package/2006/content-types"
    types = ET.fromstring(parts["[Content_Types].xml"])
    ET.SubElement(types, f"{{{types_ns}}}Override", {
        "PartName": f"/{embedded_path}",
        "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    })
    if not any(item.get("Extension") == "emf" for item in types):
        ET.SubElement(types, f"{{{types_ns}}}Default", {"Extension": "emf", "ContentType": "image/x-emf"})
    parts["[Content_Types].xml"] = ET.tostring(types, encoding="utf-8", xml_declaration=True)
    output = BytesIO()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as target:
        for name, data in parts.items():
            target.writestr(name, data)
    return output.getvalue()
