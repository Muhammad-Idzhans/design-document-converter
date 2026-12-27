"""
doc_styles.py — Shared DOCX formatting pipeline.

Contains all document styling functions that are reusable across both
Design Document and Final Config Document generators:
- LibreOffice-based conversions (PPTX→PDF, TOC update)
- Pandoc MD→DOCX conversion
- Enterprise table formatting (borders, widths, banding)
- Typography enforcement (fonts, captions, page breaks)
- Image centering and resizing
- Header/footer application (parameterized for different document types)
- Heading number stripping for Word multilevel lists
"""

import hashlib
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import time
import zipfile
from contextlib import contextmanager
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory, gettempdir
from typing import Optional
from uuid import uuid4

from config import SCRIPT_DIR, _get_soffice, _make_user_profile


# -----------------------------
# Conversions (LibreOffice-only, cross-platform)
# -----------------------------
# PPTX_CONVERSION_TIMEOUT sets how many whole seconds one PPTX-to-PDF conversion may take. Unset keeps the original 180.
PPTX_CONVERSION_TIMEOUT_ENV = "PPTX_CONVERSION_TIMEOUT"
DEFAULT_PPTX_CONVERSION_TIMEOUT = 180
MAX_PPTX_CONVERSION_TIMEOUT = 3600


class PptxConversionTimeout(RuntimeError):
    """LibreOffice did not finish in time. Raised only after its processes were stopped."""


def _log_conversion(message: str) -> None:
    print(f"[pptx_to_pdf] {message}", flush=True)


def get_pptx_conversion_timeout() -> int:
    """Seconds allowed for one PPTX-to-PDF conversion: PPTX_CONVERSION_TIMEOUT, or 180 when it is unset or empty.
    A value that is not a whole number from 1 to 3600 is ignored and logged (without echoing it), so a typo can neither
    switch the limit off nor stop uploads from working."""
    raw = os.getenv(PPTX_CONVERSION_TIMEOUT_ENV)
    if raw is None or not raw.strip():
        return DEFAULT_PPTX_CONVERSION_TIMEOUT
    value = raw.strip()
    if re.fullmatch(r"[0-9]{1,6}", value) and 1 <= int(value) <= MAX_PPTX_CONVERSION_TIMEOUT:
        return int(value)
    _log_conversion(f"ignoring invalid {PPTX_CONVERSION_TIMEOUT_ENV} (it must be a whole number of seconds from 1 to "
                    f"{MAX_PPTX_CONVERSION_TIMEOUT}); using the default {DEFAULT_PPTX_CONVERSION_TIMEOUT}s")
    return DEFAULT_PPTX_CONVERSION_TIMEOUT


_SECRET_PAIR_RE = re.compile(
    r"(?i)\b(api[-_]?key|account[-_]?key|access[-_]?key|token|secret|password|passwd|sig)\b\s*[=:]\s*\S+")
_AUTH_HEADER_RE = re.compile(r"(?i)\bauthorization\b\s*[=:]\s*(?:(?:bearer|basic|digest|negotiate)\s+)?\S+")
_BEARER_RE = re.compile(r"(?i)\bbearer\s+\S+")
_CONTROL_OR_SPACE_RE = re.compile(r"[\x00-\x1f\x7f\s]+")


def sanitize_diagnostic(value, *paths, limit: int = 300) -> str:
    """Make an exception or a LibreOffice message safe to log. The given file paths and names become <path>, key=value
    secrets and bearer tokens are masked, control characters and line breaks collapse to one space, and the text is cut
    to `limit` characters. Only a short tool message is ever passed in, never document content."""
    if isinstance(value, bytes):
        value = value.decode("utf-8", errors="replace")
    text = str(value)
    # Longest first, so a whole path is replaced before the folder or file name inside it. Very short strings are
    # skipped: replacing them would damage unrelated text.
    for raw in sorted({str(p) for p in paths if p and len(str(p)) >= 4}, key=len, reverse=True):
        for variant in {raw, raw.replace("\\", "/"), raw.replace("/", "\\")}:
            text = text.replace(variant, "<path>")
    text = _AUTH_HEADER_RE.sub("Authorization=<redacted>", text)
    text = _SECRET_PAIR_RE.sub(lambda m: m.group(1) + "=<redacted>", text)
    text = _BEARER_RE.sub("Bearer <redacted>", text)
    text = _CONTROL_OR_SPACE_RE.sub(" ", text).strip()
    return text[:limit] + ("..." if len(text) > limit else "")


def _terminate_process_tree(proc: subprocess.Popen) -> bytes:
    """Stop LibreOffice after a timeout or an interruption, and return whatever it had printed. `soffice` is a launcher:
    soffice.bin runs as its own child, so killing only the launcher can leave it running. LibreOffice is started in its
    own process group (see _run_libreoffice), so the whole group is killed, then the launcher is reaped."""
    try:
        if os.name == "nt":
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=30)
        elif os.getpgid(proc.pid) == proc.pid:  # never signal a group that is not LibreOffice's own
            os.killpg(proc.pid, signal.SIGKILL)
    except Exception:
        pass  # already gone, or not signalable: fall through to the direct kill
    try:
        proc.kill()
    except Exception:
        pass
    try:
        return proc.communicate(timeout=10)[1] or b""
    except Exception:
        return b""


# What Pandoc and LibreOffice need from the environment. The rest, with every key of the application, is not passed on.
_CHILD_ENVIRONMENT = re.compile(r"PATH|HOME|USER(NAME|PROFILE)?|LANG|LC_\w+|TZ|TMPDIR|TE?MP|DISPLAY|XDG_\w+|FONTCONFIG_\w+|SYSTEM(ROOT|DRIVE)"
                                r"|WINDIR|COMSPEC|PATHEXT|(LOCAL)?APPDATA|(ALLUSERS|PUBLIC)(PROFILE)?|PROGRAM(FILES|DATA|W6432).*"
                                r"|COMMONPROGRAM.*|HOME(DRIVE|PATH)|NUMBER_OF_PROCESSORS|PROCESSOR_\w+", re.I)


def _child_environment(**extra) -> dict:
    """The environment for a converter that handles document content."""
    return {**{name: value for name, value in os.environ.items() if _CHILD_ENVIRONMENT.fullmatch(name)}, **extra}


def _run_libreoffice(cmd, timeout: int):
    """Run one LibreOffice command. Returns (exit_code, stderr, timed_out); after a timeout the whole LibreOffice process
    tree has been stopped and exit_code is the kill status."""
    options = {"stdout": subprocess.PIPE, "stderr": subprocess.PIPE, "env": _child_environment()}
    if os.name == "nt":
        options["creationflags"] = subprocess.CREATE_NEW_PROCESS_GROUP
    else:
        options["start_new_session"] = True
    proc = subprocess.Popen(cmd, **options)
    try:
        _, stderr = proc.communicate(timeout=timeout)
        return proc.returncode, stderr, False
    except subprocess.TimeoutExpired:
        stderr = _terminate_process_tree(proc)
        return proc.returncode, stderr, True
    except BaseException:
        _terminate_process_tree(proc)
        raise


def require_pptx(path: str) -> None:
    """Refuse an upload that is not a PowerPoint presentation. LibreOffice goes by the content, not by the name, and would
    open a spreadsheet, database or web page with that ending too. The extraction reads the file in the same way later."""
    from pptx import Presentation
    try:
        Presentation(path)
    except Exception:
        raise ValueError("The uploaded file is not a readable PowerPoint presentation (.pptx).") from None


def convert_pptx_to_pdf(pptx_path: str, pdf_path: str) -> None:
    """Convert PPTX to PDF using LibreOffice headless. Raises PptxConversionTimeout (a RuntimeError) on timeout and
    RuntimeError on any other failure. Diagnostics go to the log with paths, file names and secrets removed."""
    abs_pptx = os.path.abspath(pptx_path)
    abs_pdf = os.path.abspath(pdf_path)
    out_dir = os.path.dirname(abs_pdf)
    soffice = _get_soffice()
    user_profile = _make_user_profile()
    timeout = get_pptx_conversion_timeout()
    known = (abs_pptx, abs_pdf, out_dir, user_profile, os.path.basename(abs_pptx), os.path.basename(abs_pdf))
    started = time.monotonic()
    logged = False

    try:
        input_bytes = os.path.getsize(abs_pptx) if os.path.exists(abs_pptx) else "missing"
        _log_conversion(f"start timeout={timeout}s input_bytes={input_bytes}")
        exit_code, stderr, timed_out = _run_libreoffice(
            [soffice, "--headless", "--nologo", "--nofirststartwizard",
             "--norestore",
             f"-env:UserInstallation=file:///{user_profile.replace(os.sep, '/')}",
             "--infilter=Impress MS PowerPoint 2007 XML",  # never another format, whatever the content looks like
             "--convert-to", "pdf", "--outdir", out_dir, abs_pptx],
            timeout)
        duration = time.monotonic() - started
        if timed_out:
            _log_conversion(f"timeout after {duration:.1f}s (limit {timeout}s); LibreOffice processes stopped, "
                            f"exit_code={exit_code} stderr='{sanitize_diagnostic(stderr, *known)}'")
            logged = True
            raise PptxConversionTimeout(f"PPTX to PDF conversion timed out ({timeout}s).")
        if exit_code != 0:
            _log_conversion(f"failed after {duration:.1f}s exit_code={exit_code} "
                            f"stderr='{sanitize_diagnostic(stderr, *known)}'")
            logged = True
            raise RuntimeError(f"LibreOffice exited with code {exit_code}")
        expected_out = os.path.join(out_dir, os.path.splitext(os.path.basename(abs_pptx))[0] + ".pdf")
        if expected_out != abs_pdf and os.path.exists(expected_out):
            os.rename(expected_out, abs_pdf)
        if not os.path.exists(abs_pdf):
            raise RuntimeError("LibreOffice conversion succeeded but output PDF not found.")
        _log_conversion(f"ok duration={duration:.1f}s exit_code=0 pdf_bytes={os.path.getsize(abs_pdf)}")
    except PptxConversionTimeout:
        raise
    except Exception as e:
        if not logged:
            _log_conversion(f"failed after {time.monotonic() - started:.1f}s {type(e).__name__}: "
                            f"{sanitize_diagnostic(e, *known)}")
        raise RuntimeError(f"PPTX to PDF conversion failed: {e}")
    finally:
        shutil.rmtree(user_profile, ignore_errors=True)

def _update_toc_with_libreoffice(docx_path: str) -> None:
    """Fallback TOC update: round-trip DOCX through LibreOffice to force field recalculation."""
    abs_path = os.path.abspath(docx_path)
    out_dir = os.path.dirname(abs_path)
    base_name = os.path.splitext(os.path.basename(abs_path))[0]
    soffice = _get_soffice()

    # Create a backup
    backup_path = abs_path + ".bak"
    shutil.copy2(abs_path, backup_path)

    try:
        # Convert DOCX -> DOCX through LibreOffice (forces field update)
        new_profile = _make_user_profile()
        try:
            subprocess.run(
                [soffice, "--headless", "--norestore",
                 f"-env:UserInstallation=file:///{new_profile.replace(os.sep, '/')}",
                 "--infilter=Microsoft Word 2007-2019 XML",
                 "--convert-to", "docx:Microsoft Word 2007-2019 XML",
                 "--outdir", out_dir, abs_path],
                check=True, timeout=120, env=_child_environment(),
                stdout=subprocess.PIPE, stderr=subprocess.PIPE
            )
        finally:
            shutil.rmtree(new_profile, ignore_errors=True)

        # LibreOffice may produce the output with the same name, check if it exists
        if os.path.exists(abs_path):
            # Remove backup since conversion succeeded
            os.remove(backup_path)
        else:
            # Restore from backup
            os.rename(backup_path, abs_path)
    except Exception as e:
        # Restore from backup on failure
        if os.path.exists(backup_path):
            if os.path.exists(abs_path):
                os.remove(abs_path)
            os.rename(backup_path, abs_path)
        print(f"[TOC Roundtrip] Warning: {e}")
        raise e


# -----------------------------
# Table of contents: linked entries with cached page numbers
# -----------------------------
# The Design Document carries a Word TOC field with no result, so the contents page stays empty in Word's Protected View,
# in LibreOffice and in any PDF made before the fields are updated. populate_toc writes the result Word itself writes for
# that field: one entry per heading with its list number, a hyperlink to a _Toc bookmark on the heading and a PAGEREF page
# number, inside the unchanged TOC field, so Word can still update the table natively. Page numbers come from LibreOffice
# laying out a temporary copy; Word paginates differently, and updates them when fields are updated. The delivered file is
# only saved by python-docx: no style is added or changed, and headers, footers, tables, images, numbering and theme stay as
# they are. Nothing is changed if any step fails.
TOC_LAYOUT_TIMEOUT = 75  # seconds for one layout pass; the first one includes a cold LibreOffice start
TOC_LAYOUT_PASSES = 3  # page numbers are written once a later pass repeats them
# Runs in a Python that has LibreOffice's uno module: connect to the listening office, open the copy read-only without
# updating fields, and print the page of each named bookmark (null when LibreOffice has no such bookmark). Pages only.
_TOC_LAYOUT_SCRIPT = """
import json, sys, time
import uno
from com.sun.star.beans import PropertyValue

pipe, url, names, stop = sys.argv[1:]
local = uno.getComponentContext()
resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
for attempt in range(240 if url else 1):
    try:
        context = resolver.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
        break
    except Exception:
        time.sleep(0.25)
else:
    sys.exit(3)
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
            sys.exit(4)
        try:
            marks = doc.getBookmarks()
            cursor = doc.getCurrentController().getViewCursor()
            pages = []
            with open(names, encoding="utf-8") as handle:
                for name in json.load(handle):
                    if marks.hasByName(name):
                        cursor.gotoRange(marks.getByName(name).getAnchor().getStart(), False)
                        pages.append(cursor.getPage())
                    else:
                        pages.append(None)
            print(json.dumps(pages))
        finally:
            doc.close(True)
finally:
    if stop == "yes":
        desktop.terminate()
"""


def _log_toc(message: str) -> None:
    print(f"[toc] {message}", flush=True)


def _process_group_options() -> dict:
    """Start a helper in its own process group so _terminate_process_tree can stop it and everything it started."""
    if os.name == "nt":
        return {"creationflags": subprocess.CREATE_NEW_PROCESS_GROUP}
    return {"start_new_session": True}


def _toc_layout_tools(windows: bool = os.name == "nt"):
    """(soffice, python) able to lay out a document through UNO, or None. Windows uses LibreOffice's own python.exe and
    soffice.com; Linux uses the system python3 installed with LibreOffice (the app's virtual environment has no uno)."""
    soffice = Path(_get_soffice()).resolve()
    if windows:
        python = soffice.with_name("python.exe")
        if soffice.with_suffix(".com").is_file():
            soffice = soffice.with_suffix(".com")
    else:
        python = Path("/usr/bin/python3") if Path("/usr/bin/python3").is_file() else Path(sys.executable)
    return (soffice, python) if python.is_file() else None


@contextmanager
def _toc_layout_session(tools, work: Path, bookmarks):
    """Start one listening LibreOffice with a private profile in `work` and yield measure(docx_bytes) -> page per bookmark.
    LibreOffice and every process it started are stopped before `work` is removed, also after a timeout."""
    soffice, python = tools
    pipe = "DesignDocToc" + uuid4().hex
    copy, names = work / "layout.docx", work / "bookmarks.json"
    names.write_text(json.dumps(list(bookmarks)), encoding="utf-8")
    office = subprocess.Popen(
        [str(soffice), f"-env:UserInstallation={(work / 'profile').as_uri()}", "--headless", "--invisible", "--nologo",
         "--nodefault", "--norestore", f"--accept=pipe,name={pipe};urp;StarOffice.ServiceManager"],
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, env=_child_environment(),
        **_process_group_options())

    def run(url, stop, timeout):
        proc = subprocess.Popen([str(python), "-c", _TOC_LAYOUT_SCRIPT, pipe, url, str(names), stop],
                                stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL,
                                env=_child_environment(), **_process_group_options())
        try:
            out, _ = proc.communicate(timeout=timeout)
        except BaseException:
            _terminate_process_tree(proc)
            raise
        return proc.returncode, out

    def measure(data: bytes):
        copy.write_bytes(data)
        code, out = run(copy.as_uri(), "no", TOC_LAYOUT_TIMEOUT)
        if code != 0:
            raise RuntimeError(f"the layout pass exited with status {code}")
        return json.loads(out)

    try:
        yield measure
    finally:
        try:
            run("", "yes", 15)  # ask LibreOffice to close itself
            office.wait(timeout=15)
        except Exception:
            pass
        if office.poll() is None:
            _terminate_process_tree(office)


def _toc_list_labels(doc, headings, w):
    """Word's list number of each heading ("2.1"), counted the way Word counts the multilevel list of the heading styles
    over the whole document. A heading gets "" when its numbering is not a plain decimal outline."""
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    try:
        numbering = doc.part.part_related_by(RT.NUMBERING).element
    except Exception:
        return [""] * len(headings)
    styles = {}
    for style in doc.styles.element.iterchildren(w("style")):
        num = style.find(f"{w('pPr')}/{w('numPr')}")
        if num is not None and num.find(w("numId")) is not None:
            level = num.find(w("ilvl"))
            styles[style.get(w("styleId"))] = (num.find(w("numId")).get(w("val")), int(level.get(w("val")) if level is not None else 0))

    def numbered(p):
        direct = p.find(f"{w('pPr')}/{w('numPr')}")
        style = p.find(f"{w('pPr')}/{w('pStyle')}")
        num_id, level = styles.get(style.get(w("val")) if style is not None else None, (None, 0))
        if direct is not None:
            if direct.find(w("numId")) is not None:
                num_id = direct.find(w("numId")).get(w("val"))
            if direct.find(w("ilvl")) is not None:
                level = int(direct.find(w("ilvl")).get(w("val")))
        return (num_id, level) if num_id not in (None, "0") else (None, 0)

    formats = {}

    def levels(num_id):
        if num_id not in formats:
            formats[num_id] = None
            num = next((n for n in numbering.iterchildren(w("num")) if n.get(w("numId")) == num_id), None)
            if num is not None and num.find(w("abstractNumId")) is not None:
                abstract_id = num.find(w("abstractNumId")).get(w("val"))
                abstract = next((a for a in numbering.iterchildren(w("abstractNum")) if a.get(w("abstractNumId")) == abstract_id), None)
                overrides = {int(o.get(w("ilvl"))): o for o in num.iterchildren(w("lvlOverride"))}
                if abstract is not None:
                    found = {}
                    for lvl in abstract.iterchildren(w("lvl")):
                        value = lambda tag: lvl.find(w(tag)).get(w("val")) if lvl.find(w(tag)) is not None else None
                        index = int(lvl.get(w("ilvl")))
                        start = value("start") or "1"
                        override = overrides.get(index)
                        if override is not None and override.find(w("startOverride")) is not None:
                            start = override.find(w("startOverride")).get(w("val"))
                        plain = value("numFmt") in (None, "decimal") and lvl.find(w("lvlRestart")) is None
                        found[index] = (int(start), value("lvlText") or "", plain)
                    formats[num_id] = found
        return formats[num_id]

    wanted = {id(p): index for index, (_, p, _) in enumerate(headings)}
    labels = [""] * len(headings)
    counters = {}
    for p in doc.element.body.iter(w("p")):
        num_id, level = numbered(p)
        definition = levels(num_id) if num_id else None
        if not definition or level not in definition:
            continue
        count = counters.setdefault(num_id, {})
        count[level] = count[level] + 1 if level in count else definition[level][0]
        for deeper in [k for k in count if k > level]:
            del count[deeper]
        if id(p) in wanted:
            start, text, plain = definition[level]
            used = [int(k) - 1 for k in re.findall(r"%(\d)", text)]
            if plain and all(k in definition and definition[k][2] for k in used):
                labels[wanted[id(p)]] = re.sub(r"%(\d)", lambda m: str(count.get(int(m.group(1)) - 1, definition[int(m.group(1)) - 1][0])), text)
    return labels


def _toc_prepare(doc):
    """Replace the empty TOC field paragraph with one linked entry per Heading 1-3 after it, each with a placeholder page
    number, and give every heading a unique _Toc bookmark. Returns [(bookmark, page text node)] or None when the document
    has no empty TOC field or no headings after it."""
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    w = qn
    body = doc.element.body
    field, instruction = None, ""
    for p in body.iterchildren(w("w:p")):
        codes = "".join(t.text or "" for t in p.iter(w("w:instrText")))
        if codes.strip().startswith("TOC"):
            kinds = [f.get(w("w:fldCharType")) for f in p.iter(w("w:fldChar"))]
            if kinds == ["begin", "separate", "end"] and not "".join(t.text or "" for t in p.iter(w("w:t"))).strip():
                field, instruction = p, codes
            break
    if field is None:
        return None
    names = {}
    for style in doc.styles.element.iterchildren(w("w:style")):
        name = style.find(w("w:name"))
        names[style.get(w("w:styleId"))] = (name.get(w("w:val")) if name is not None else "").lower()
    heading_levels = {sid: int(name[-1]) for sid, name in names.items() if name in ("heading 1", "heading 2", "heading 3")}
    toc_styles = {int(name[-1]): sid for sid, name in names.items() if name in ("toc 1", "toc 2", "toc 3")}

    headings, after = [], False
    for p in body.iter(w("w:p")):
        if p is field:
            after = True
            continue
        style = p.find(f"{w('w:pPr')}/{w('w:pStyle')}")
        level = heading_levels.get(style.get(w("w:val"))) if (after and style is not None) else None
        text = " ".join("".join(t.text or "" for t in p.iter(w("w:t"))).split())
        if level and text:
            headings.append((level, p, text))
    if not headings:
        return None
    labels = _toc_list_labels(doc, headings, lambda tag: w(f"w:{tag}"))

    marks = list(body.iter(w("w:bookmarkStart"))) + list(body.iter(w("w:bookmarkEnd")))
    taken = {m.get(w("w:name")) for m in marks if m.get(w("w:name"))}
    next_id = max([int(m.get(w("w:id"))) for m in marks if (m.get(w("w:id")) or "").isdigit()] + [0]) + 1
    serial = 0
    section = doc.sections[0]
    try:
        right_edge = str(int((section.page_width - section.left_margin - section.right_margin) / 635))
    except TypeError:
        right_edge = "9360"

    def run(parent, *children):
        r = OxmlElement("w:r")
        for child in children:
            r.append(child)
        parent.append(r)
        return r

    def element(tag, text=None, **attributes):
        e = OxmlElement(tag)
        for key, value in attributes.items():
            e.set(w(key), value)
        if text is not None:
            e.set(w("xml:space"), "preserve")
            e.text = text
        return e

    plan, entries = [], []
    for (level, heading, text), label in zip(headings, labels):
        anchor = next((b.get(w("w:name")) for b in heading.iterchildren(w("w:bookmarkStart"))
                       if (b.get(w("w:name")) or "").startswith("_Toc")), None)
        if anchor is None:
            while True:
                serial += 1
                anchor = f"_Toc{100000000 + serial}"
                if anchor not in taken:
                    break
            taken.add(anchor)
            properties = heading.find(w("w:pPr"))
            start = element("w:bookmarkStart", **{"w:id": str(next_id), "w:name": anchor})
            if properties is not None:
                properties.addnext(start)
            else:
                heading.insert(0, start)
            heading.append(element("w:bookmarkEnd", **{"w:id": str(next_id)}))
            next_id += 1

        entry = OxmlElement("w:p")
        properties = OxmlElement("w:pPr")
        if level in toc_styles:
            properties.append(element("w:pStyle", **{"w:val": toc_styles[level]}))
        tabs = OxmlElement("w:tabs")
        tabs.append(element("w:tab", **{"w:val": "right", "w:leader": "dot", "w:pos": right_edge}))
        properties.append(tabs)
        entry.append(properties)
        link = element("w:hyperlink", **{"w:anchor": anchor, "w:history": "1"})
        run(link, element("w:t", f"{label} {text}" if label else text))
        run(link, OxmlElement("w:tab"))
        run(link, element("w:fldChar", **{"w:fldCharType": "begin"}))
        run(link, element("w:instrText", f" PAGEREF {anchor} \\h "))
        run(link, element("w:fldChar", **{"w:fldCharType": "separate"}))
        page = element("w:t", "0")
        run(link, page)
        run(link, element("w:fldChar", **{"w:fldCharType": "end"}))
        entry.append(link)
        entries.append(entry)
        plan.append((anchor, page))

    first, last = entries[0], entries[-1]
    marker = first.find(w("w:pPr"))
    for child in (element("w:fldChar", **{"w:fldCharType": "begin"}), element("w:instrText", instruction),
                  element("w:fldChar", **{"w:fldCharType": "separate"})):
        r = OxmlElement("w:r")
        r.append(child)
        marker.addnext(r)
        marker = r
    run(last, element("w:fldChar", **{"w:fldCharType": "end"}))
    for entry in entries:
        field.addprevious(entry)
    field.getparent().remove(field)
    return plan


def _toc_pages(found):
    """Whole page numbers per entry. A heading LibreOffice could not place gets the page of the entry before it (or after
    it, for the first). Returns (pages, how many were placed that way)."""
    pages = [p if isinstance(p, int) and p > 0 else None for p in found]
    placed = [p for p in pages if p is not None]
    if not placed:
        raise ValueError("LibreOffice placed none of the headings")
    missing = pages.count(None)
    if missing > max(3, len(pages) // 10):
        raise ValueError(f"LibreOffice could not place {missing} of {len(pages)} headings")
    previous = placed[0]
    for index, page in enumerate(pages):
        if page is None:
            pages[index] = previous
        previous = pages[index]
    return pages, missing


def populate_toc(docx_path: str) -> bool:
    """Fill the empty TOC field of a saved Design Document with linked, numbered entries and LibreOffice page numbers.
    Returns True when the file was updated. On any failure the file is left exactly as it was, and the reason is logged
    without document text or paths; Word can still build the table itself when fields are updated."""
    from docx import Document
    started = time.monotonic()
    path = Path(docx_path)
    partial = path.with_name(path.name + ".toc-partial")
    try:
        doc = Document(str(path))
        plan = _toc_prepare(doc)
        if plan is None:
            _log_toc("skipped: no empty TOC field with headings after it")
            return False
        tools = _toc_layout_tools()
        if tools is None:
            _log_toc("skipped: no Python with LibreOffice's uno module was found")
            return False
        pages = None
        with TemporaryDirectory(prefix="toc-", ignore_cleanup_errors=True) as work:
            with _toc_layout_session(tools, Path(work), [anchor for anchor, _ in plan]) as measure:
                for passes in range(1, TOC_LAYOUT_PASSES + 1):
                    buffer = BytesIO()
                    doc.save(buffer)
                    found, missing = _toc_pages(measure(buffer.getvalue()))
                    if found == pages:
                        break
                    for (_, node), page in zip(plan, found):
                        node.text = str(page)
                    pages = found
                else:
                    raise ValueError(f"page numbers still changed after {TOC_LAYOUT_PASSES} layout passes")
        doc.save(str(partial))
        os.replace(partial, path)
        _log_toc(f"populated {len(plan)} entries from {passes} layout passes in {time.monotonic() - started:.1f}s"
                 + (f"; {missing} heading(s) LibreOffice could not place use the page of the entry before" if missing else ""))
        return True
    except subprocess.TimeoutExpired:
        _log_toc(f"skipped after {time.monotonic() - started:.1f}s: a layout pass exceeded {TOC_LAYOUT_TIMEOUT}s; "
                 "the document is unchanged")
    except Exception as e:
        _log_toc(f"skipped after {time.monotonic() - started:.1f}s: {type(e).__name__}: "
                 f"{sanitize_diagnostic(e, str(path), str(path.parent), gettempdir())}; the document is unchanged")
    finally:
        try:
            partial.unlink()
        except OSError:
            pass
    return False


# =============================================================================
# Markdown -> DOCX (Pandoc + python-docx post-processing)
# =============================================================================
# This section is structured as a pipeline of focused sub-functions for
# maintainability and testability.

# =============================================================================
# Markdown normalisation (runs on the final Markdown, before Pandoc reads it)
# =============================================================================
# Three faults in pipe tables of the writer output break the Word document, and Pandoc cannot recover from any of them:
#  - A table without its `|---|---|` separator row is not a table: rows that start with "| " become a line block (one
#    paragraph, hard line breaks, leading pipes removed). A table without a blank line before it joins the paragraph above.
#  - A separator row with fewer cells than the header silently drops the extra columns, header and data alike.
#  - Unescaped wildcard domains in a cell, such as `*.contoso.com, *.fabric.microsoft.com`, are read as emphasis, so the
#    asterisks vanish and the text between them turns italic.
# normalise_markdown_for_pandoc repairs only those faults, and only inside pipe tables. Prose, lists, line blocks, fenced and
# indented code, inline code, autolinks and emphasis outside tables are never changed. A table Pandoc already reads in full
# is left alone, whatever its edge pipes or alignment. A second pass changes nothing.
_MD_FENCE_RE = re.compile(r"^ {0,3}(`{3,}(?=[^`]*$)|~{3,})")
_MD_PIPE_START_RE = re.compile(r"^ {0,3}\|")
_MD_PIPE_ROW_RE = re.compile(r"^ {0,3}\|.*\|\s*$")
_MD_SEPARATOR_RE = re.compile(r"^ {0,3}\|?\s*:?-+:?\s*(?:\|\s*:?-+:?\s*)*\|?\s*$")
_MD_CODE_SPAN_RE = re.compile(r"(`+[^`]*`+)")
# Spans inside a table row that must not change: inline code and autolinks such as <https://*.contoso.com>.
_MD_PROTECTED_RE = re.compile(r"(`+[^`]*`+|<[A-Za-z][A-Za-z0-9+.-]*:[^<>\s]*>)")
# A "*" that starts a wildcard domain: followed by ".label.label" or "-label.label" (as in *-my.sharepoint.com) and not part
# of "**", "\*", a word or a code span. Needing two labels leaves italic text such as "*.NET Framework*" alone.
_MD_WILDCARD_STAR_RE = re.compile(r"(?<![\\*\w`])\*(?=[.-]\w[\w-]*\.\w)")


def _md_has_pipe(line: str) -> bool:
    """True when the line has a pipe that is neither escaped nor inside inline code."""
    return "|" in _MD_CODE_SPAN_RE.sub("", line).replace("\\|", "")


def _md_is_separator(line: str) -> bool:
    """A table separator row such as |---|:---:| (edge pipes optional, at least one pipe)."""
    return "|" in line and bool(_MD_SEPARATOR_RE.match(line))


def _md_pipe_cell_count(row: str) -> int:
    """Cells in a pipe row, edge pipes optional. Pipes in code spans and escaped pipes do not split a cell."""
    inner = _MD_CODE_SPAN_RE.sub(lambda m: "x" * len(m.group(0)), row.strip())
    if inner.startswith("|"):
        inner = inner[1:]
    if inner.endswith("|") and not inner.endswith("\\|"):
        inner = inner[:-1]
    return len(re.split(r"(?<!\\)\|", inner))


def _md_escape_wildcards(row: str):
    """Escape the asterisk of wildcard domains in a table row, outside inline code and autolinks. Returns (row, count)."""
    parts = _MD_PROTECTED_RE.split(row)
    count = 0
    for index in range(0, len(parts), 2):
        parts[index], found = _MD_WILDCARD_STAR_RE.subn(r"\\*", parts[index])
        count += found
    return "".join(parts), count


def normalise_markdown_for_pandoc(markdown: str) -> str:
    """Repair what Pandoc cannot read in the pipe tables of writer output: a missing separator row, a separator row narrower
    than the header, a missing blank line around the table, and wildcard asterisks that would be read as emphasis."""
    if not markdown:
        return markdown
    lines = markdown.split("\n")
    out = []
    fence = None  # (character, length) of the open fenced code block
    separators = widened = blanks = wildcards = 0
    i = 0
    while i < len(lines):
        line = lines[i]
        opener = _MD_FENCE_RE.match(line)
        if fence:
            if (opener and opener.group(1)[0] == fence[0] and len(opener.group(1)) >= fence[1]
                    and set(line.strip()) == {fence[0]}):
                fence = None
            out.append(line)
            i += 1
            continue
        if opener:
            fence = (opener.group(1)[0], len(opener.group(1)))
            out.append(line)
            i += 1
            continue
        # A candidate table starts with a pipe on a line that does not continue an earlier pipe line, and runs over the
        # consecutive lines that contain a pipe.
        if _MD_PIPE_START_RE.match(line) and not (i > 0 and _md_has_pipe(lines[i - 1])):
            j = i + 1
            while j < len(lines) and lines[j].strip() and _md_has_pipe(lines[j]) and not _MD_FENCE_RE.match(lines[j]):
                j += 1
            block = lines[i:j]
            columns = _md_pipe_cell_count(block[0])
            if len(block) >= 2 and columns >= 2:
                has_separator = any(_md_is_separator(row) for row in block[:3])
                if not has_separator and _MD_PIPE_ROW_RE.match(block[0]):
                    block.insert(1, "|" + "|".join(["---"] * columns) + "|")
                    separators += 1
                    has_separator = True
                elif _md_is_separator(block[1]) and _md_pipe_cell_count(block[1]) < columns:
                    body = block[1].rstrip()
                    missing = columns - _md_pipe_cell_count(block[1])
                    block[1] = body + ("---|" * missing if body.endswith("|") else "|---" * missing) + block[1][len(body):]
                    widened += 1
                if has_separator:
                    for index, row in enumerate(block):
                        block[index], found = _md_escape_wildcards(row)
                        wildcards += found
                    if out and out[-1].strip():
                        out.append("")
                        blanks += 1
                    out.extend(block)
                    if j < len(lines) and lines[j].strip():
                        out.append("")
                        blanks += 1
                    i = j
                    continue
            out.extend(block)
            i = j
            continue
        out.append(line)
        i += 1
    if separators or widened or blanks or wildcards:
        print(f"[markdown] Normalised for Pandoc: {separators} table separator row(s) added, {widened} narrow separator row(s) "
              f"widened, {blanks} blank line(s) added, {wildcards} wildcard asterisk(s) escaped", flush=True)
    return "\n".join(out)


PANDOC_TIMEOUT_SECONDS = 180
MARKDOWN_FILTER = Path(__file__).resolve().with_name("doc_allow.lua")
MARKDOWN_FILTER_SHA256 = "cd94e3a61e9f7a8d3eba12b4b5e606ffd402c9866fa2bffd76dd2dc8c8a80657"


def trusted_markdown_filter() -> str:
    """The application's own filter. Pandoc accepts an empty filter and then checks nothing, so the digest also stops a
    truncated or edited file."""
    content = MARKDOWN_FILTER.read_bytes().replace(b"\r\n", b"\n")
    if hashlib.sha256(content).hexdigest() != MARKDOWN_FILTER_SHA256:
        raise ValueError("The Markdown filter is not the approved one.")
    return str(MARKDOWN_FILTER)


def is_picture(data: bytes) -> bool:
    """Whether the content starts like a bitmap or Windows metafile. SVG is text that can point to other files: not one."""
    return (data.startswith((b"\x89PNG\r\n", b"\xff\xd8\xff", b"GIF8", b"BM", b"II*\0", b"MM\0*", b"II\xbc\x01",
                             b"\xd7\xcd\xc6\x9a", b"\x01\0\x09\0", b"\x02\0\x09\0"))
            or (data[:4] == b"RIFF" and data[8:12] == b"WEBP") or (data[:4] == b"\x01\0\0\0" and data[40:44] == b" EMF"))


def _pandoc_md_to_raw_docx(md_path: str, docx_path: str, images=()) -> None:
    """Phase 1: Use Pandoc to convert Markdown to a raw DOCX with the Enfrasys template.

    `images` are the names of the pictures in the task's images folder that the Markdown may use. Any other image, also a
    file of this server or a web address, becomes its caption (doc_allow.lua)."""
    import pypandoc

    template_file = str(SCRIPT_DIR / "enfrasys_template.docx")
    if not os.path.exists(template_file):
        raise FileNotFoundError(f"Deployment Error: enfrasys_template.docx is missing at {template_file}")

    task_dir = Path(md_path).parent.resolve()
    allowed = []
    for name in images:
        file = task_dir / "images" / name
        if Path(name).name == name and "\n" not in name and file.is_file() and not file.is_symlink():
            with open(file, "rb") as content:
                if is_picture(content.read(64)):
                    allowed.append(f"images/{name}")
    try:
        subprocess.run(
            # A text that starts with --- or % is content, never settings for Pandoc.
            [pypandoc.get_pandoc_path(), "--from=markdown-yaml_metadata_block-pandoc_title_block", "--to=docx",
             f"--lua-filter={trusted_markdown_filter()}", f"--reference-doc={template_file}", f"--resource-path={task_dir}",
             f"--output={docx_path}", str(Path(md_path).resolve())],
            env=_child_environment(DOC_ALLOWED_IMAGES="\n".join(allowed)), stdin=subprocess.DEVNULL, capture_output=True,
            check=True, timeout=PANDOC_TIMEOUT_SECONDS)
        # The second check, independent of the filter: nothing but pictures may be inside.
        with zipfile.ZipFile(docx_path) as package:
            for part in package.namelist():
                if part.startswith("word/media/") and not part.endswith("/"):
                    with package.open(part) as content:
                        if not is_picture(content.read(64)):
                            raise ValueError("The document contains a file that is not a picture.")
    except Exception as e:
        Path(docx_path).unlink(missing_ok=True)
        if isinstance(e, subprocess.CalledProcessError):
            # Pandoc's own message can contain parts of the document.
            raise RuntimeError(f"Pandoc exited with code {e.returncode}.") from None
        raise


def _apply_header_footer(doc, document_title, client_logo_path,
                          document_type_label="Planning & Design Document",
                          title_separator=" - "):
    """Apply header logos and dynamic footer to all sections.
    
    Args:
        doc: python-docx Document object
        document_title: The project/client title for the footer
        client_logo_path: Path to client logo image (or None)
        document_type_label: Label for footer (e.g., "Planning & Design Document",
                             "Final Configuration Document"). Defaults to Design Document.
    """
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    enfrasys_logo = SCRIPT_DIR / "enfrasys-logo.jpg"

    # --- Header ---
    doc.sections[0].different_first_page_header_footer = True
    header = doc.sections[0].header

    htable = header.add_table(1, 2, Inches(6.0))
    for p in header.paragraphs:
        if not p._element.getparent() == htable._element and p.text.strip() == "":
            p_elem_h = p._element
            p_elem_h.getparent().remove(p_elem_h)

    tblPr_h = htable._tbl.tblPr
    tblBorders = OxmlElement("w:tblBorders")
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "none")
        tblBorders.append(border)
    tblPr_h.append(tblBorders)

    cell_left = htable.cell(0, 0)
    cell_right = htable.cell(0, 1)

    if client_logo_path and os.path.exists(client_logo_path):
        p_left = cell_left.paragraphs[0]
        p_left.alignment = WD_ALIGN_PARAGRAPH.LEFT
        try:
            p_left.add_run().add_picture(str(client_logo_path), height=Inches(0.6))
        except Exception as e:
            print(f"[build_docx] Failed to insert client logo in header: {e}")

    cell_right.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    if os.path.exists(enfrasys_logo):
        p_right = cell_right.paragraphs[0]
        p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        try:
            p_right.add_run().add_picture(str(enfrasys_logo), width=Inches(1.5))
        except Exception as e:
            print(f"[build_docx] Failed to insert Enfrasys logo in header: {e}")

    # --- Footer ---
    clean_title = document_title.replace('\n', '').replace('\r', '').strip()

    for section in doc.sections:
        footer = section.footer
        for p in footer.paragraphs:
            p_element = p._element
            p_element.getparent().remove(p_element)

        para = footer.add_paragraph()
        para.paragraph_format.tab_stops.clear_all()
        para.paragraph_format.tab_stops.add_tab_stop(Inches(6.5), WD_TAB_ALIGNMENT.RIGHT)

        run_left = para.add_run(f"{clean_title}{title_separator}{document_type_label}\t")
        run_left.font.name = 'Segoe UI'
        run_left.font.size = Pt(9)

        run_right = para.add_run()
        run_right.font.name = 'Segoe UI'
        run_right.font.size = Pt(9)

        fldChar_begin = OxmlElement('w:fldChar')
        fldChar_begin.set(qn('w:fldCharType'), 'begin')
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = "PAGE"
        fldChar_end = OxmlElement('w:fldChar')
        fldChar_end.set(qn('w:fldCharType'), 'end')

        run_right._r.append(fldChar_begin)
        run_right._r.append(instrText)
        run_right._r.append(fldChar_end)


def _fix_tables(doc):
    """Enterprise-grade table fix: explicit XML borders, fixed layout, header banding.
    Includes dynamic page width calculation and the LibreOffice <w:tblGrid> skeleton fix.
    """
    from docx.shared import Pt, RGBColor
    from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    ENFRASYS_BLUE = "4472C4"
    ENFRASYS_BLUE_LIGHT = "D6E4F0"
    
    # ---------------------------------------------------------
    # DYNAMIC WIDTH CALCULATION (Fixes the "Weird Spaces")
    # ---------------------------------------------------------
    # Get the actual page dimensions from the first section
    section = doc.sections[0]
    # Dimensions are in EMU. 1 inch = 1440 twips = 914400 EMU. 
    # Therefore, 1 twip = 635 EMU.
    printable_width_emu = section.page_width - section.left_margin - section.right_margin
    PAGE_WIDTH_TWIPS = int(printable_width_emu / 635)

    def cached_row_cells(table):
        # python-docx rebuilds the entire table's cell list on every row.cells access.
        # Slice one full list just as Table.row_cells does, preserving merged-cell references.
        columns = table._column_count
        cells = table._cells
        return [cells[index * columns:(index + 1) * columns] for index in range(len(table.rows))]

    for table in doc.tables:
        tblPr = table._tbl.tblPr
        if tblPr is None:
            tblPr = OxmlElement('w:tblPr')
            table._tbl.insert(0, tblPr)

        # --- Detect if this is a signature/front-matter table ---
        is_signature_table = False
        if len(table.rows) > 0:
            for cell in table.rows[0].cells:
                cell_text = cell.text.lower()
                if "prepared by:" in cell_text or "reviewed by:" in cell_text or "verified by:" in cell_text:
                    is_signature_table = True
                    break

        # --- Detect if this is a horizontal column table (section 3.0 style) ---
        # These tables have labels in the LEFT column instead of a top header row.
        # They are identified by having 2 columns and known left-column labels.
        is_horizontal_table = False
        num_cols = len(table.rows[0].cells) if len(table.rows) > 0 else 0
        horizontal_header_keywords = [
            "field", "exchange version", "policy setting",
            "problem description", "total user", "shared",
            "total mailbox", "smtp relay", "mail flow",
            "public folders", "exchange rules", "outlook client"
        ]
        if num_cols == 2 and not is_signature_table and len(table.rows) > 0:
            first_cell_text = table.rows[0].cells[0].text.strip().lower()
            if any(kw in first_cell_text for kw in horizontal_header_keywords):
                is_horizontal_table = True

        # --- 1. Remove any existing borders and set explicit ones ---
        existing_borders = tblPr.find(qn('w:tblBorders'))
        if existing_borders is not None:
            tblPr.remove(existing_borders)

        tblBorders = OxmlElement('w:tblBorders')
        # Use black borders for ALL tables for consistent visibility
        border_color = "000000"
        for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
            border = OxmlElement(f'w:{border_name}')
            border.set(qn('w:val'), 'single')
            border.set(qn('w:sz'), '8')       # ← Increased from 4 to 8 (1pt visible)
            border.set(qn('w:space'), '0')
            border.set(qn('w:color'), border_color)
            tblBorders.append(border)
        tblPr.append(tblBorders)

        # --- 2. Set table width and align it perfectly to the margin ---
        existing_tblW = tblPr.find(qn('w:tblW'))
        if existing_tblW is not None:
            tblPr.remove(existing_tblW)
        tblW = OxmlElement('w:tblW')
        tblW.set(qn('w:type'), 'dxa')
        tblW.set(qn('w:w'), str(PAGE_WIDTH_TWIPS))
        tblPr.append(tblW)

        # Force Left Alignment to prevent weird side spacing
        existing_jc = tblPr.find(qn('w:jc'))
        if existing_jc is not None:
            tblPr.remove(existing_jc)
        jc = OxmlElement('w:jc')
        jc.set(qn('w:val'), 'left')
        tblPr.append(jc)

        # Strip any rogue indentation
        existing_ind = tblPr.find(qn('w:tblInd'))
        if existing_ind is not None:
            tblPr.remove(existing_ind)
        tblInd = OxmlElement('w:tblInd')
        tblInd.set(qn('w:w'), '0')
        tblInd.set(qn('w:type'), 'dxa')
        tblPr.append(tblInd)

        # --- 3. Set fixed table layout ---
        existing_layout = tblPr.find(qn('w:tblLayout'))
        if existing_layout is not None:
            tblPr.remove(existing_layout)
        tblLayout = OxmlElement('w:tblLayout')
        tblLayout.set(qn('w:type'), 'fixed')
        tblPr.append(tblLayout)

        # --- 4. Distribute column widths and build <w:tblGrid> ---
        # num_cols was already computed above during horizontal table detection
        
        if num_cols > 0:
            # Default: equal distribution
            ratios = [1.0 / num_cols] * num_cols
            
            # Identify table by headers to apply organic proportional widths
            if len(table.rows) > 0 and not is_signature_table:
                headers = [cell.text.strip().lower() for cell in table.rows[0].cells]
                
                if num_cols == 3 and 'id' in headers[0] and 'description' in headers:
                    ratios = [0.10, 0.65, 0.25]  # Design Considerations
                elif num_cols == 3 and 'no' in headers[0] and 'decision' in headers[-1]:
                    ratios = [0.10, 0.45, 0.45]  # Design Decisions
                elif num_cols == 4 and 'item' in headers[0] and 'activities' in headers[1]:
                    ratios = [0.15, 0.45, 0.20, 0.20]  # Task Rollout
                elif num_cols == 2 and 'capability' in headers[0]:
                    ratios = [0.30, 0.70]  # Capabilities
                elif num_cols == 2 and 'component' in headers[0]:
                    ratios = [0.25, 0.75]  # VM Specs
                elif num_cols == 2 and next(iter(headers), "") == "setting":
                    ratios = [0.35, 0.65]  # Final Config Setting | Value
                elif num_cols >= 8 and 'priority' in headers[1]:
                    ratios = [0.15, 0.10, 0.15, 0.15, 0.15, 0.10, 0.10, 0.10] # NSG Rules

            # Horizontal column tables get a 35/65 split
            if is_horizontal_table:
                ratios = [0.35, 0.65]
            
            # Constrain Signature Tables to not span the full page width
            target_page_twips = PAGE_WIDTH_TWIPS
            if is_signature_table:
                target_page_twips = int(PAGE_WIDTH_TWIPS * 0.75) # 75% width centered look
            
            col_widths = [int(target_page_twips * r) for r in ratios]

            # Build the new structural grid for LibreOffice
            existing_tblGrid = table._tbl.find(qn('w:tblGrid'))
            if existing_tblGrid is not None:
                table._tbl.remove(existing_tblGrid)

            tblGrid = OxmlElement('w:tblGrid')
            for w in col_widths:
                gridCol = OxmlElement('w:gridCol')
                gridCol.set(qn('w:w'), str(w))
                tblGrid.append(gridCol)

            # tblGrid MUST be inserted strictly before the first <w:tr>
            first_tr_idx = 0
            for idx, child in enumerate(table._tbl):
                if child.tag == qn('w:tr'):
                    first_tr_idx = idx
                    break
            
            if first_tr_idx > 0:
                table._tbl.insert(first_tr_idx, tblGrid)
            else:
                table._tbl.append(tblGrid)

            # Build the cell list once after the grid is finalized. Reuse it in later passes.
            cells_by_row = cached_row_cells(table)
            # Apply the exact explicit width to every single cell
            for cells in cells_by_row:
                for idx, cell in enumerate(cells):
                    # Safety: skip cells beyond expected column count
                    if idx >= len(col_widths):
                        continue
                    
                    tcPr = cell._tc.get_or_add_tcPr()
                    
                    existing_tcW = tcPr.find(qn('w:tcW'))
                    if existing_tcW is not None:
                        tcPr.remove(existing_tcW)
                        
                    tcW = OxmlElement('w:tcW')
                    tcW.set(qn('w:type'), 'dxa')
                    tcW.set(qn('w:w'), str(col_widths[idx]))
                    tcPr.append(tcW)
        else:
            cells_by_row = cached_row_cells(table)

        # --- 5. Apply table styling ---
        if not is_signature_table and len(table.rows) > 0:

            if is_horizontal_table:
                # --- HORIZONTAL COLUMN TABLE STYLING (Section 3.0) ---
                # The first row is a dummy "Field | Detail" header required by Markdown.
                # Remove it so the table starts with actual data rows.
                if len(table.rows) > 1:
                    header_row_text = cells_by_row[0][0].text.strip().lower()
                    if header_row_text == "field":
                        table._tbl.remove(table.rows[0]._tr)
                        # Row indices changed; rebuild the cache before applying styles.
                        cells_by_row = cached_row_cells(table)

                # Style LEFT column (col 0) with blue bg + white bold text for ALL rows
                # Style RIGHT column (col 1) with alternating bands
                for row_idx, cells in enumerate(cells_by_row):
                    # Left cell: blue background, white bold text
                    left_cell = cells[0]
                    left_tcPr = left_cell._tc.get_or_add_tcPr()
                    existing_shd = left_tcPr.find(qn('w:shd'))
                    if existing_shd is not None:
                        left_tcPr.remove(existing_shd)
                    shading = OxmlElement('w:shd')
                    shading.set(qn('w:val'), 'clear')
                    shading.set(qn('w:color'), 'auto')
                    shading.set(qn('w:fill'), ENFRASYS_BLUE)
                    left_tcPr.append(shading)
                    for p in left_cell.paragraphs:
                        for run in p.runs:
                            run.font.color.rgb = RGBColor(255, 255, 255)
                            run.bold = True
                            run.font.name = 'Segoe UI'
                            run.font.size = Pt(10)

                    # Right cell: alternating light blue band
                    right_cell = cells[1]
                    right_tcPr = right_cell._tc.get_or_add_tcPr()
                    existing_shd_r = right_tcPr.find(qn('w:shd'))
                    if existing_shd_r is not None:
                        right_tcPr.remove(existing_shd_r)
                    if row_idx % 2 == 0:
                        shading_r = OxmlElement('w:shd')
                        shading_r.set(qn('w:val'), 'clear')
                        shading_r.set(qn('w:color'), 'auto')
                        shading_r.set(qn('w:fill'), ENFRASYS_BLUE_LIGHT)
                        right_tcPr.append(shading_r)

                # Do NOT add <w:tblHeader> for horizontal tables (no repeating header)

            else:
                # --- NORMAL TABLE STYLING (top row = header) ---
                for cell in cells_by_row[0]:
                    tcPr = cell._tc.get_or_add_tcPr()
                    existing_shd = tcPr.find(qn('w:shd'))
                    if existing_shd is not None:
                        tcPr.remove(existing_shd)
                    shading = OxmlElement('w:shd')
                    shading.set(qn('w:val'), 'clear')
                    shading.set(qn('w:color'), 'auto')
                    shading.set(qn('w:fill'), ENFRASYS_BLUE)
                    tcPr.append(shading)

                    for p in cell.paragraphs:
                        for run in p.runs:
                            run.font.color.rgb = RGBColor(255, 255, 255)
                            run.bold = True
                            run.font.name = 'Segoe UI'
                            run.font.size = Pt(10)

                for row_idx, cells in enumerate(cells_by_row):
                    if row_idx == 0:
                        continue
                    if row_idx % 2 == 0:
                        for cell in cells:
                            tcPr = cell._tc.get_or_add_tcPr()
                            existing_shd = tcPr.find(qn('w:shd'))
                            if existing_shd is not None:
                                tcPr.remove(existing_shd)
                            shading = OxmlElement('w:shd')
                            shading.set(qn('w:val'), 'clear')
                            shading.set(qn('w:color'), 'auto')
                            shading.set(qn('w:fill'), ENFRASYS_BLUE_LIGHT)
                            tcPr.append(shading)

                first_tr = table.rows[0]._tr
                trPr = first_tr.find(qn('w:trPr'))
                if trPr is None:
                    trPr = OxmlElement('w:trPr')
                    first_tr.insert(0, trPr)
                tblHeader = OxmlElement('w:tblHeader')
                trPr.append(tblHeader)

        # --- 6. Cell formatting: vertical alignment, padding, fonts ---
        for cells in cells_by_row:
            for cell in cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

                tcPr = cell._tc.get_or_add_tcPr()
                tcMar = OxmlElement('w:tcMar')
                for margin_name in ['top', 'bottom', 'left', 'right']:
                    margin = OxmlElement(f'w:{margin_name}')
                    margin.set(qn('w:w'), '40')  
                    margin.set(qn('w:type'), 'dxa')
                    tcMar.append(margin)
                
                existing_mar = tcPr.find(qn('w:tcMar'))
                if existing_mar is not None:
                    tcPr.remove(existing_mar)
                tcPr.append(tcMar)

                for p in cell.paragraphs:
                    p.paragraph_format.space_before = Pt(1)
                    p.paragraph_format.space_after = Pt(1)
                    for run in p.runs:
                        run.font.name = 'Segoe UI'
                        if run.font.size is None:
                            run.font.size = Pt(10)


def _fix_typography_and_captions(doc):
    """Enforce global font, heading sizes, caption styling, page breaks, and text justification."""
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import OxmlElement

    style_rules = {
        'Heading 1': {'size': 15, 'bold': False},
        'Heading 2': {'size': 14, 'bold': False},
        'Heading 3': {'size': 13, 'bold': False},
        'Heading 4': {'size': 12, 'bold': False},
    }

    figure_counter = 1

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        # --- A. FIX IMAGE CAPTIONS (Renumber & Center Safely) ---
        if text.lower().startswith("figure") and ":" in text:
            # Match either "Figure:" OR "Figure N:" — code controls the numbering
            new_text = re.sub(r'(?i)^figure\s*\d*\s*:', f'Figure {figure_counter}:', text)

            # SAFE TEXT REPLACEMENT: Protect inline images from being deleted!
            has_drawing = any(getattr(run._element, "drawing_lst", None) for run in para.runs)

            if has_drawing:
                for run in para.runs:
                    if run.text:
                        run.text = ""
                para.add_run("\n" + new_text)
            else:
                para.text = new_text

            para.alignment = WD_ALIGN_PARAGRAPH.CENTER

            for run in para.runs:
                if run.text.strip():
                    run.font.name = 'Segoe UI'
                    run.font.size = Pt(10)
                    run.font.italic = True
                    run.font.color.rgb = RGBColor(128, 128, 128)

            figure_counter += 1
            continue

        # --- B. STANDARD TEXT JUSTIFICATION ---
        if para.style.name == "Normal":
            # Skip justification if the paragraph contains an image to preserve image alignments
            has_drawing = any(getattr(run._element, "drawing_lst", None) for run in para.runs)
            if not has_drawing:
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # --- C. PAGE BREAKS FOR MAIN SECTIONS ---
        if para.style.name == "Heading 1" or any(text.startswith(f"{i}.0") for i in range(2, 21)):
            if not text.startswith("1.0") and not text.startswith("2.0"):
                para.paragraph_format.page_break_before = True

        # --- D. ENFORCE TYPOGRAPHY SCALING ---
        style_name = para.style.name
        rule = style_rules.get(style_name)

        for run in para.runs:
            run.font.name = 'Segoe UI'
            if rule:
                run.font.size = Pt(rule['size'])
                run.font.bold = rule['bold']
            else:
                if run.font.size is None:
                    run.font.size = Pt(11)

    # --- E. INSERT BLANK LINE BEFORE SUBHEADINGS ---
    # Rule: Insert a blank paragraph before H2/H3/H4 UNLESS the nearest
    # preceding heading is the direct parent (e.g., H1→H2, H2→H3).
    heading_styles = {'Heading 1', 'Heading 2', 'Heading 3', 'Heading 4'}
    parent_of = {'Heading 2': 'Heading 1', 'Heading 3': 'Heading 2', 'Heading 4': 'Heading 3'}
    all_paragraphs = list(doc.paragraphs)

    for i, p in enumerate(all_paragraphs):
        if p.style.name not in parent_of:
            continue
        # Find the nearest preceding heading
        prev_heading_style = None
        for j in range(i - 1, -1, -1):
            if all_paragraphs[j].style.name in heading_styles:
                prev_heading_style = all_paragraphs[j].style.name
                break
        # Skip if the previous heading is the direct parent
        if prev_heading_style == parent_of[p.style.name]:
            continue
        p._element.addprevious(OxmlElement('w:p'))


def _fix_images(doc):
    """Center images and enforce max height with proportional scaling."""
    from docx.shared import Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    # Center image paragraphs (unless explicitly left aligned)
    for p in doc.paragraphs:
        for run in p.runs:
            drawing = getattr(run._element, "drawing_lst", None)
            if drawing:
                if p.alignment != WD_ALIGN_PARAGRAPH.LEFT:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Resize oversized images
    for shape in doc.inline_shapes:
        max_height = Inches(4.5)
        if shape.height > max_height:
            ratio = max_height / float(shape.height)
            shape.height = max_height
            shape.width = int(shape.width * ratio)


def _strip_heading_numbers(doc):
    """Remove hardcoded section numbers from headings so Word's multilevel list numbering takes over."""
    for para in doc.paragraphs:
        if para.style.name in ('Heading 1', 'Heading 2', 'Heading 3', 'Heading 4'):
            text = para.text
            match = re.match(r'^(\d+(\.\d+)+\s+)', text)
            if match:
                to_remove = len(match.group(1))
                for run in para.runs:
                    if to_remove <= 0:
                        break
                    run_len = len(run.text)
                    if run_len <= to_remove:
                        to_remove -= run_len
                        run.text = ""
                    else:
                        run.text = run.text[to_remove:]
                        to_remove = 0
