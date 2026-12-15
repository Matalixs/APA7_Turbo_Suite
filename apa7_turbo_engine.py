"""High-performance multi-core native XML APA 7th Edition formatter."""

from __future__ import annotations

import argparse
from concurrent.futures import ProcessPoolExecutor
import gc
import io
import multiprocessing
from pathlib import Path
import re
import subprocess
import sys
import time
from typing import Any, Dict, List, Optional, Tuple
import unicodedata
import zipfile

# ---------------------------------------------------------------------------
# Startup self-check & resilient XML backend (lxml primary, stdlib fallback)
# ---------------------------------------------------------------------------

def ensure_dependencies(auto_install: bool = True) -> Dict[str, bool]:
    """Verify lxml and psutil; attempt pip install if missing, else fallback."""
    status = {"lxml": False, "psutil": False}
    missing: List[str] = []
    for pkg in ("lxml", "psutil"):
        try:
            __import__(pkg)
            status[pkg] = True
        except ImportError:
            missing.append(pkg)

    if missing and auto_install:
        req_file = Path(__file__).resolve().parent / "requirements.txt"
        cmd = [sys.executable, "-m", "pip", "install", "--quiet"]
        if req_file.exists():
            cmd.extend(["-r", str(req_file)])
        else:
            cmd.extend(missing)
        try:
            subprocess.run(
                cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=45,
                check=False,
            )
        except Exception:
            pass

        for pkg in list(missing):
            try:
                __import__(pkg)
                status[pkg] = True
            except ImportError:
                status[pkg] = False

    return status


if multiprocessing.current_process().name == "MainProcess":
    ensure_dependencies(auto_install=True)

try:
    from lxml import etree as ET  # type: ignore

    USING_LXML = True
except ImportError:
    import xml.etree.ElementTree as ET  # type: ignore

    USING_LXML = False

from hw_detector import get_hardware_profile, print_hardware_telemetry

# ---------------------------------------------------------------------------
# Constants & OOXML Namespaces
# ---------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
DEFAULT_COVER_DIR = BASE_DIR / "caratula_entrada"
DEFAULT_INPUT_DIR = BASE_DIR / "trabajos_entrada"
DEFAULT_OUTPUT_DIR = BASE_DIR / "trabajos_listos_APA7"

BATCH_SIZE = 10

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture"

W_HEADER_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
)
W_IMAGE_REL_TYPE = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
)
HEADER_CONTENT_TYPE = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
)

LETTER_W_EMU = "7772400"   # 8.5 in * 914400 EMU/in
LETTER_H_EMU = "10058400"  # 11.0 in * 914400 EMU/in
SUPPORTED_COVER_EXTS = {".png", ".jpg", ".jpeg"}

if not USING_LXML:
    for _prefix, _uri in (
        ("w", W_NS),
        ("r", R_NS),
        ("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006"),
        ("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"),
        ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
        ("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture"),
    ):
        ET.register_namespace(_prefix, _uri)

MONOSPACE_FONTS = {
    "consolas",
    "courier new",
    "courier",
    "lucida console",
    "fira code",
    "jetbrains mono",
    "monaco",
    "menlo",
    "dejavu sans mono",
    "source code pro",
    "cascadia code",
    "cascadia mono",
}

CANONICAL_SECTIONS: List[Tuple[int, str, Tuple[str, ...]]] = [
    (0, "resumen", ("resumen", "abstract", "sumario")),
    (1, "introduccion", ("introduccion", "introduction")),
    (
        2,
        "desarrollo",
        (
            "desarrollo",
            "marco teorico",
            "revision de la literatura",
            "fundamentacion teorica",
            "antecedentes",
            "cuerpo del trabajo",
        ),
    ),
    (
        3,
        "metodologia",
        ("metodologia", "metodo", "materiales y metodos", "diseno metodologico"),
    ),
    (
        4,
        "resultados",
        ("resultados", "analisis de resultados", "discusion", "hallazgos"),
    ),
    (
        5,
        "conclusion",
        ("conclusion", "conclusiones", "conclusiones y recomendaciones", "recomendaciones"),
    ),
    (
        6,
        "referencias",
        (
            "referencias",
            "referencias bibliograficas",
            "bibliografia",
            "lista de referencias",
            "references",
        ),
    ),
    (7, "anexos", ("anexos", "anexo", "apendice", "apendices")),
]

PAGE_BREAK_BEFORE_ROLES = {"introduccion", "conclusion", "referencias", "anexos"}


# ---------------------------------------------------------------------------
# XML Helpers
# ---------------------------------------------------------------------------

def wtag(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def rtag(local: str) -> str:
    return f"{{{R_NS}}}{local}"


def xml_space_attr() -> str:
    return f"{{{XML_NS}}}space"


def parse_xml_bytes(data: bytes) -> Any:
    if USING_LXML:
        parser = ET.XMLParser(remove_blank_text=False, recover=True)
        return ET.fromstring(data, parser=parser)
    return ET.fromstring(data)


def serialize_xml(root: Any) -> bytes:
    if USING_LXML:
        return ET.tostring(
            root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )
    return ET.tostring(root, encoding="utf-8", xml_declaration=True)


def make_el(tag: str, attrib: Optional[Dict[str, str]] = None) -> Any:
    return ET.Element(tag, attrib or {})


def sub_el(parent: Any, tag: str, attrib: Optional[Dict[str, str]] = None) -> Any:
    return ET.SubElement(parent, tag, attrib or {})


def get_or_create(parent: Any, tag: str, insert_first: bool = False) -> Any:
    child = parent.find(tag)
    if child is None:
        child = make_el(tag)
        if insert_first:
            parent.insert(0, child)
        else:
            parent.append(child)
    return child


def remove_children(parent: Any, tag: str) -> None:
    for child in list(parent.findall(tag)):
        parent.remove(child)


# ---------------------------------------------------------------------------
# Text Normalization & Classification Helpers
# ---------------------------------------------------------------------------

def strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch))


def normalize_heading_key(text: str) -> str:
    cleaned = strip_accents(text).lower().strip()
    cleaned = re.sub(r"^\d+(?:\.\d+)*\.?\s*", "", cleaned)
    cleaned = re.sub(r"[:.\-–—]+$", "", cleaned).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


def match_canonical_section(text: str) -> Optional[Tuple[int, str]]:
    key = normalize_heading_key(text)
    if not key or len(key) > 65:
        return None
    for rank, role, aliases in CANONICAL_SECTIONS:
        if key in aliases:
            return rank, role
    if re.match(r"^(?:anexo|apendice)\s+[a-z0-9]+$", key):
        return 7, "anexos"
    return None


def get_paragraph_text(p: Any) -> str:
    parts: List[str] = []
    for node in p.iter():
        if node.tag == wtag("t") and node.text:
            parts.append(node.text)
        elif node.tag == wtag("tab"):
            parts.append("\t")
        elif node.tag == wtag("br"):
            br_type = node.get(wtag("type"), "")
            if br_type != "page":
                parts.append(" ")
    return "".join(parts)


def has_page_break(p: Any) -> bool:
    for br in p.iter(wtag("br")):
        if br.get(wtag("type")) == "page":
            return True
    ppr = p.find(wtag("pPr"))
    if ppr is not None and ppr.find(wtag("pageBreakBefore")) is not None:
        return True
    return False


def has_drawing_or_media(p: Any) -> bool:
    for tag in (wtag("drawing"), wtag("pict")):
        if p.find(f".//{tag}") is not None:
            return True
    return False


def is_empty_paragraph(p: Any) -> bool:
    if has_drawing_or_media(p) or has_page_break(p):
        return False
    return not get_paragraph_text(p).strip()


def is_standalone_page_break(p: Any) -> bool:
    return has_page_break(p) and not get_paragraph_text(p).strip() and not has_drawing_or_media(p)


def make_page_break_p() -> Any:
    p = make_el(wtag("p"))
    r = sub_el(p, wtag("r"))
    sub_el(r, wtag("br"), {wtag("type"): "page"})
    return p


def get_style_id(p: Any) -> str:
    ppr = p.find(wtag("pPr"))
    if ppr is not None:
        ps = ppr.find(wtag("pStyle"))
        if ps is not None:
            return ps.get(wtag("val"), "") or ""
    return ""


def get_paragraph_jc(p: Any) -> str:
    ppr = p.find(wtag("pPr"))
    if ppr is not None:
        jc = ppr.find(wtag("jc"))
        if jc is not None:
            return (jc.get(wtag("val"), "") or "").lower()
    return ""


def is_monospace_paragraph(p: Any) -> bool:
    style_id = get_style_id(p).lower()
    if any(tok in style_id for tok in ("code", "codigo", "preformat", "verbatim")):
        return True
    runs = list(p.findall(wtag("r")))
    if not runs:
        return False
    mono_runs = 0
    text_runs = 0
    for r in runs:
        if not "".join(t.text or "" for t in r.findall(wtag("t"))).strip():
            continue
        text_runs += 1
        rpr = r.find(wtag("rPr"))
        if rpr is not None:
            rf = rpr.find(wtag("rFonts"))
            if rf is not None:
                fonts = {
                    (rf.get(wtag("ascii")) or "").lower(),
                    (rf.get(wtag("hAnsi")) or "").lower(),
                    (rf.get(wtag("cs")) or "").lower(),
                }
                if fonts & MONOSPACE_FONTS:
                    mono_runs += 1
    return text_runs > 0 and mono_runs == text_runs


def is_list_paragraph(p: Any) -> bool:
    ppr = p.find(wtag("pPr"))
    if ppr is not None and ppr.find(wtag("numPr")) is not None:
        return True
    style_id = get_style_id(p).lower()
    return "list" in style_id or "bullet" in style_id


def is_block_quote_paragraph(p: Any, text: str) -> bool:
    style_id = get_style_id(p).lower()
    if any(k in style_id for k in ("quote", "cita", "blockquote")):
        return True
    ppr = p.find(wtag("pPr"))
    if ppr is not None:
        ind = ppr.find(wtag("ind"))
        if ind is not None:
            left = int(ind.get(wtag("left"), "0") or "0")
            first_line = int(ind.get(wtag("firstLine"), "0") or "0")
            hanging = int(ind.get(wtag("hanging"), "0") or "0")
            if left >= 700 and first_line == 0 and hanging == 0 and len(text.split()) >= 40:
                return True
    return False


def is_all_runs_bold_or_italic(p: Any) -> Tuple[bool, bool]:
    runs = [
        r
        for r in p.findall(wtag("r"))
        if "".join(t.text or "" for t in r.findall(wtag("t"))).strip()
    ]
    if not runs:
        return False, False
    bold_count = 0
    italic_count = 0
    for r in runs:
        rpr = r.find(wtag("rPr"))
        if rpr is not None:
            b = rpr.find(wtag("b"))
            if b is not None and b.get(wtag("val"), "1") not in ("0", "false"):
                bold_count += 1
            i = rpr.find(wtag("i"))
            if i is not None and i.get(wtag("val"), "1") not in ("0", "false"):
                italic_count += 1
    return bold_count == len(runs), italic_count == len(runs)


def collapse_spaces_in_paragraph(p: Any) -> None:
    """Collapse accidental double/triple spaces in non-code text runs."""
    prev_ended_space = False
    for r in p.findall(wtag("r")):
        for t in r.findall(wtag("t")):
            if not t.text:
                continue
            txt = re.sub(r"[ ]{2,}", " ", t.text)
            if prev_ended_space and txt.startswith(" "):
                txt = txt.lstrip(" ")
            prev_ended_space = txt.endswith(" ")
            t.text = txt
            if txt.startswith(" ") or txt.endswith(" "):
                t.set(xml_space_attr(), "preserve")
            elif xml_space_attr() in t.attrib:
                del t.attrib[xml_space_attr()]


# ---------------------------------------------------------------------------
# APA 7 Styling Helpers
# ---------------------------------------------------------------------------

def apply_rpr_apa7(
    rpr: Any,
    font_name: str,
    sz_half_pt: str,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
) -> None:
    rfonts = get_or_create(rpr, wtag("rFonts"), insert_first=True)
    rfonts.set(wtag("ascii"), font_name)
    rfonts.set(wtag("hAnsi"), font_name)
    rfonts.set(wtag("cs"), font_name)
    rfonts.set(wtag("eastAsia"), font_name)

    color = get_or_create(rpr, wtag("color"))
    color.set(wtag("val"), "000000")

    sz = get_or_create(rpr, wtag("sz"))
    sz.set(wtag("val"), sz_half_pt)
    sz_cs = get_or_create(rpr, wtag("szCs"))
    sz_cs.set(wtag("val"), sz_half_pt)

    if bold is True:
        b = get_or_create(rpr, wtag("b"))
        if wtag("val") in b.attrib:
            del b.attrib[wtag("val")]
        bcs = get_or_create(rpr, wtag("bCs"))
        if wtag("val") in bcs.attrib:
            del bcs.attrib[wtag("val")]
    elif bold is False:
        remove_children(rpr, wtag("b"))
        remove_children(rpr, wtag("bCs"))

    if italic is True:
        it = get_or_create(rpr, wtag("i"))
        if wtag("val") in it.attrib:
            del it.attrib[wtag("val")]
        itcs = get_or_create(rpr, wtag("iCs"))
        if wtag("val") in itcs.attrib:
            del itcs.attrib[wtag("val")]
    elif italic is False:
        remove_children(rpr, wtag("i"))
        remove_children(rpr, wtag("iCs"))


def format_paragraph_apa7(
    p: Any,
    font_name: str,
    sz_half_pt: str,
    jc: Optional[str] = "left",
    first_line: int = 0,
    left_indent: int = 0,
    hanging: int = 0,
    style_id: Optional[str] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    strip_numpr: bool = False,
    keep_existing_jc: bool = False,
    keep_existing_ind: bool = False,
) -> None:
    ppr = get_or_create(p, wtag("pPr"), insert_first=True)

    if style_id is not None:
        ps = get_or_create(ppr, wtag("pStyle"), insert_first=True)
        ps.set(wtag("val"), style_id)
    elif strip_numpr:
        remove_children(ppr, wtag("pStyle"))

    if strip_numpr:
        remove_children(ppr, wtag("numPr"))

    spacing = get_or_create(ppr, wtag("spacing"))
    spacing.set(wtag("before"), "0")
    spacing.set(wtag("after"), "0")
    spacing.set(wtag("line"), "480")
    spacing.set(wtag("lineRule"), "auto")

    if not keep_existing_ind:
        remove_children(ppr, wtag("ind"))
        if first_line or left_indent or hanging:
            ind = sub_el(ppr, wtag("ind"))
            if left_indent:
                ind.set(wtag("left"), str(left_indent))
            if first_line:
                ind.set(wtag("firstLine"), str(first_line))
            if hanging:
                ind.set(wtag("hanging"), str(hanging))

    if not keep_existing_jc and jc is not None:
        jc_el = get_or_create(ppr, wtag("jc"))
        jc_el.set(wtag("val"), jc)

    # Paragraph mark rPr
    p_rpr = get_or_create(ppr, wtag("rPr"))
    apply_rpr_apa7(p_rpr, font_name, sz_half_pt, bold=bold, italic=italic)

    for r in p.findall(wtag("r")):
        rpr = get_or_create(r, wtag("rPr"), insert_first=True)
        apply_rpr_apa7(rpr, font_name, sz_half_pt, bold=bold, italic=italic)


def set_paragraph_text(p: Any, new_text: str, font_name: str, sz_half_pt: str, bold: bool = False, italic: bool = False) -> None:
    """Replace runs inside a paragraph with a single clean formatted run."""
    ppr = p.find(wtag("pPr"))
    for child in list(p):
        if child is not ppr:
            p.remove(child)
    r = sub_el(p, wtag("r"))
    rpr = sub_el(r, wtag("rPr"))
    apply_rpr_apa7(rpr, font_name, sz_half_pt, bold=bold, italic=italic)
    t = sub_el(r, wtag("t"))
    if new_text.startswith(" ") or new_text.endswith(" "):
        t.set(xml_space_attr(), "preserve")
    t.text = new_text


# ---------------------------------------------------------------------------
# References Normalization & Sorting
# ---------------------------------------------------------------------------

_MANUAL_BULLET_RE = re.compile(
    r"^\s*(?:[\u2022\u2023\u25E6\u2043\-\*•–—]+|\(?\d{1,3}[.)\]])\s+"
)
_BARE_YEAR_RE = re.compile(
    r"^(.{3,90}?)(?:,\s*|\s+)((?:19|20)\d{2}[a-z]?)(?:\s*[.,]?\s*)(.*)$"
)


def clean_reference_text(text: str) -> str:
    txt = re.sub(r"\s+", " ", text).strip()
    txt = _MANUAL_BULLET_RE.sub("", txt).strip()
    # Normalize year in parentheses if not already parenthesized near author
    if not re.search(r"\(\s*(?:19|20)\d{2}[a-z]?\s*\)|\(\s*s\.?\s*f\.?\s*\)", txt[:120], re.IGNORECASE):
        m = _BARE_YEAR_RE.match(txt)
        if m and "http" not in m.group(1).lower():
            author_part = m.group(1).rstrip(" ,")
            if author_part.endswith(".") and not re.search(r"\b[A-ZÁÉÍÓÚÑ]\.$", author_part):
                author_part = author_part[:-1]
            year = m.group(2)
            rest = m.group(3).lstrip(" .")
            txt = f"{author_part} ({year}). {rest}" if rest else f"{author_part} ({year})."
    return txt


def reference_sort_key(text: str) -> str:
    cleaned = strip_accents(text).lower()
    cleaned = re.sub(r"^[^a-z0-9]+", "", cleaned)
    return cleaned


# ---------------------------------------------------------------------------
# Heading Detection, Cover Detection & Section Reordering
# ---------------------------------------------------------------------------

def detect_heading_level(p: Any, text: str) -> Optional[int]:
    """Heuristically classify paragraph as APA Heading Level 1, 2, or 3."""
    if not text or len(text) > 120:
        return None
    if has_drawing_or_media(p) or is_list_paragraph(p) or is_monospace_paragraph(p):
        return None

    style_id = get_style_id(p).lower()
    if style_id in ("heading1", "heading 1", "titulo1", "título1", "title"):
        return 1
    if style_id in ("heading2", "heading 2", "titulo2", "título2"):
        return 2
    if style_id in ("heading3", "heading 3", "titulo3", "título3"):
        return 3

    canonical = match_canonical_section(text)
    if canonical is not None:
        return 1

    # Numbered heading heuristics: 1.1.1 -> L3, 1.1 -> L2, 1. -> L1
    if re.match(r"^\d+\.\d+\.\d+\.?\s+\S", text):
        return 3
    if re.match(r"^\d+\.\d+\.?\s+\S", text):
        return 2
    if re.match(r"^\d+\.\s+[A-ZÁÉÍÓÚÑ]", text) and len(text.split()) <= 10:
        return 1

    # Formatting cues: short line without trailing sentence period, all bold or centered
    if text.endswith(".") or text.endswith(",") or text.endswith(";"):
        return None
    if re.match(r"^(?:tabla|figura)\s+\d+", text, re.IGNORECASE):
        return None

    all_bold, all_italic = is_all_runs_bold_or_italic(p)
    jc = get_paragraph_jc(p)
    word_cnt = len(text.split())
    if word_cnt <= 12:
        if all_bold and all_italic:
            return 3
        if jc == "center" and all_bold:
            return 1
        if all_bold:
            return 2
    return None


def detect_cover_end_index(elements: List[Any]) -> int:
    """Return index of first body element AFTER the Cover Page (Portada)."""
    if not elements:
        return 0

    non_empty_count = 0
    for idx, el in enumerate(elements):
        if el.tag == wtag("tbl"):
            return idx if non_empty_count >= 2 else 0
        if el.tag != wtag("p"):
            continue
        if is_standalone_page_break(el):
            return idx + 1 if non_empty_count >= 1 else idx

        txt = get_paragraph_text(el).strip()
        if not txt:
            continue

        canonical = match_canonical_section(txt)
        if canonical is not None or normalize_heading_key(txt) in ("indice", "tabla de contenido"):
            return idx if non_empty_count >= 2 else 0

        if len(txt) > 180:
            return idx if non_empty_count >= 2 else 0

        non_empty_count += 1
        if has_page_break(el):
            return idx + 1

        if non_empty_count > 14:
            return idx

    return 0


def reorder_body_sections(
    body_elements: List[Any],
) -> Tuple[List[Any], bool, Dict[str, int]]:
    """Split body into major sections and stably reorder if out of canonical order."""
    # Group elements into preamble + canonical sections
    preamble: List[Any] = []
    sections: List[Tuple[int, str, List[Any]]] = []
    current_rank: Optional[int] = None
    current_role: Optional[str] = None
    current_items: List[Any] = []

    for el in body_elements:
        if el.tag == wtag("p"):
            txt = get_paragraph_text(el).strip()
            canonical = match_canonical_section(txt) if txt else None
            if canonical is not None:
                if current_role is not None:
                    sections.append((current_rank, current_role, current_items))  # type: ignore[arg-type]
                current_rank, current_role = canonical
                current_items = [el]
                continue

        if current_role is not None:
            current_items.append(el)
        else:
            preamble.append(el)

    if current_role is not None:
        sections.append((current_rank, current_role, current_items))  # type: ignore[arg-type]

    ranks = [sec[0] for sec in sections]
    reordered = ranks != sorted(ranks)
    if reordered:
        # Stable sort by canonical rank
        sections = sorted(sections, key=lambda item: item[0])

    rebuilt: List[Any] = list(preamble)
    section_counts: Dict[str, int] = {}
    for _rank, role, items in sections:
        section_counts[role] = section_counts.get(role, 0) + 1
        # Strip trailing standalone page breaks inside a moved block so we place clean ones
        cleaned_items = list(items)
        while cleaned_items and cleaned_items[-1].tag == wtag("p") and is_standalone_page_break(cleaned_items[-1]):
            cleaned_items.pop()
        if role in PAGE_BREAK_BEFORE_ROLES:
            if not rebuilt or not (rebuilt[-1].tag == wtag("p") and is_standalone_page_break(rebuilt[-1])):
                rebuilt.append(make_page_break_p())
        rebuilt.extend(cleaned_items)

    return rebuilt, reordered, section_counts


# ---------------------------------------------------------------------------
# TOC Builder (Word Native TOC Field + Readable Preview)
# ---------------------------------------------------------------------------

def build_toc_elements(
    headings: List[Tuple[int, str]],
    font_name: str,
    sz_half_pt: str,
) -> List[Any]:
    """Create a dedicated TOC page with native Word TOC field and readable preview."""
    elems: List[Any] = []

    title_p = make_el(wtag("p"))
    set_paragraph_text(title_p, "Índice", font_name, sz_half_pt, bold=True, italic=False)
    format_paragraph_apa7(
        title_p,
        font_name,
        sz_half_pt,
        jc="center",
        first_line=0,
        style_id="Normal",
        bold=True,
        italic=False,
    )
    elems.append(title_p)

    # Begin TOC field + instruction
    fld_p = make_el(wtag("p"))
    format_paragraph_apa7(fld_p, font_name, sz_half_pt, jc="left", first_line=0, style_id="Normal")

    r_begin = sub_el(fld_p, wtag("r"))
    sub_el(r_begin, wtag("fldChar"), {wtag("fldCharType"): "begin"})

    r_instr = sub_el(fld_p, wtag("r"))
    instr = sub_el(r_instr, wtag("instrText"), {xml_space_attr(): "preserve"})
    instr.text = ' TOC \\o "1-3" \\h \\z \\u '

    r_sep = sub_el(fld_p, wtag("r"))
    sub_el(r_sep, wtag("fldChar"), {wtag("fldCharType"): "separate"})
    elems.append(fld_p)

    # Readable preview entries inside the TOC field so it is never blank
    for level, title in headings:
        entry_p = make_el(wtag("p"))
        indent = (level - 1) * 360
        prefix = "" if level == 1 else ("  " * (level - 1))
        set_paragraph_text(entry_p, f"{prefix}{title}", font_name, sz_half_pt, bold=(level == 1), italic=False)
        format_paragraph_apa7(
            entry_p,
            font_name,
            sz_half_pt,
            jc="left",
            left_indent=indent,
            first_line=0,
            style_id="Normal",
            bold=(level == 1),
            italic=False,
        )
        elems.append(entry_p)

    # Close TOC field
    end_p = make_el(wtag("p"))
    format_paragraph_apa7(end_p, font_name, sz_half_pt, jc="left", first_line=0, style_id="Normal")
    r_end = sub_el(end_p, wtag("r"))
    sub_el(r_end, wtag("fldChar"), {wtag("fldCharType"): "end"})
    elems.append(end_p)

    elems.append(make_page_break_p())
    return elems


# ---------------------------------------------------------------------------
# Package Parts: styles.xml, settings.xml, header_apa7.xml, rels & Content_Types
# ---------------------------------------------------------------------------

def build_apa7_styles_xml(
    existing_bytes: Optional[bytes], font_name: str, sz_half_pt: str
) -> bytes:
    """Update or create word/styles.xml with APA 7 Normal and Heading 1-3 styles."""
    if existing_bytes:
        root = parse_xml_bytes(existing_bytes)
    else:
        root = make_el(wtag("styles"))

    # Update docDefaults
    doc_defaults = get_or_create(root, wtag("docDefaults"), insert_first=True)
    rpr_default = get_or_create(doc_defaults, wtag("rPrDefault"))
    rpr_d = get_or_create(rpr_default, wtag("rPr"))
    apply_rpr_apa7(rpr_d, font_name, sz_half_pt)

    ppr_default = get_or_create(doc_defaults, wtag("pPrDefault"))
    ppr_d = get_or_create(ppr_default, wtag("pPr"))
    sp_d = get_or_create(ppr_d, wtag("spacing"))
    sp_d.set(wtag("before"), "0")
    sp_d.set(wtag("after"), "0")
    sp_d.set(wtag("line"), "480")
    sp_d.set(wtag("lineRule"), "auto")

    existing_styles = {
        s.get(wtag("styleId")): s for s in root.findall(wtag("style")) if s.get(wtag("styleId"))
    }

    def upsert_style(
        style_id: str,
        name: str,
        jc: str,
        bold: bool,
        italic: bool,
        first_line: int = 0,
        outline_lvl: Optional[int] = None,
        based_on: Optional[str] = None,
    ) -> None:
        st = existing_styles.get(style_id)
        if st is None:
            st = sub_el(root, wtag("style"), {wtag("type"): "paragraph", wtag("styleId"): style_id})
        else:
            st.set(wtag("type"), "paragraph")

        nm = get_or_create(st, wtag("name"), insert_first=True)
        nm.set(wtag("val"), name)

        if based_on:
            bo = get_or_create(st, wtag("basedOn"))
            bo.set(wtag("val"), based_on)

        ppr = get_or_create(st, wtag("pPr"))
        sp = get_or_create(ppr, wtag("spacing"))
        sp.set(wtag("before"), "0")
        sp.set(wtag("after"), "0")
        sp.set(wtag("line"), "480")
        sp.set(wtag("lineRule"), "auto")

        jc_el = get_or_create(ppr, wtag("jc"))
        jc_el.set(wtag("val"), jc)

        remove_children(ppr, wtag("ind"))
        if first_line:
            ind = sub_el(ppr, wtag("ind"))
            ind.set(wtag("firstLine"), str(first_line))

        if outline_lvl is not None:
            ol = get_or_create(ppr, wtag("outlineLvl"))
            ol.set(wtag("val"), str(outline_lvl))
            get_or_create(ppr, wtag("keepNext"))

        rpr = get_or_create(st, wtag("rPr"))
        apply_rpr_apa7(rpr, font_name, sz_half_pt, bold=bold, italic=italic)

    upsert_style("Normal", "Normal", "left", bold=False, italic=False, first_line=720)
    upsert_style("Heading1", "heading 1", "center", bold=True, italic=False, outline_lvl=0, based_on="Normal")
    upsert_style("Heading2", "heading 2", "left", bold=True, italic=False, outline_lvl=1, based_on="Normal")
    upsert_style("Heading3", "heading 3", "left", bold=True, italic=True, outline_lvl=2, based_on="Normal")

    return serialize_xml(root)


def build_apa7_header_xml(font_name: str, sz_half_pt: str) -> bytes:
    """Create word/header_apa7.xml with dynamic PAGE field aligned top-right."""
    xml_str = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:hdr xmlns:w="{W_NS}">'
        "<w:p>"
        "<w:pPr>"
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        '<w:jc w:val="right"/>'
        "</w:pPr>"
        "<w:r>"
        "<w:rPr>"
        f'<w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>'
        '<w:color w:val="000000"/>'
        f'<w:sz w:val="{sz_half_pt}"/><w:szCs w:val="{sz_half_pt}"/>'
        "</w:rPr>"
        '<w:fldChar w:fldCharType="begin"/>'
        "</w:r>"
        "<w:r>"
        f'<w:instrText xml:space="preserve"> PAGE </w:instrText>'
        "</w:r>"
        "<w:r>"
        '<w:fldChar w:fldCharType="separate"/>'
        "</w:r>"
        "<w:r>"
        "<w:rPr>"
        f'<w:rFonts w:ascii="{font_name}" w:hAnsi="{font_name}" w:cs="{font_name}"/>'
        '<w:color w:val="000000"/>'
        f'<w:sz w:val="{sz_half_pt}"/><w:szCs w:val="{sz_half_pt}"/>'
        "</w:rPr>"
        "<w:t>1</w:t>"
        "</w:r>"
        "<w:r>"
        '<w:fldChar w:fldCharType="end"/>'
        "</w:r>"
        "</w:p>"
        "</w:hdr>"
    )
    return xml_str.encode("utf-8")


def update_settings_xml(existing_bytes: Optional[bytes]) -> bytes:
    if existing_bytes:
        root = parse_xml_bytes(existing_bytes)
    else:
        root = make_el(wtag("settings"))
    upd = get_or_create(root, wtag("updateFields"))
    upd.set(wtag("val"), "true")
    return serialize_xml(root)


def ensure_header_relationship(rels_bytes: Optional[bytes], target: str = "header_apa7.xml") -> Tuple[bytes, str]:
    if rels_bytes:
        root = parse_xml_bytes(rels_bytes)
    else:
        root = make_el(f"{{{PKG_REL_NS}}}Relationships")

    rel_tag = f"{{{PKG_REL_NS}}}Relationship"
    existing_ids = set()
    for rel in root.findall(rel_tag):
        rid = rel.get("Id", "")
        existing_ids.add(rid)
        if rel.get("Target") == target and rel.get("Type") == W_HEADER_REL_TYPE:
            return serialize_xml(root), rid

    idx = 1
    while f"rId{idx}" in existing_ids:
        idx += 1
    new_rid = f"rId{idx}"
    sub_el(
        root,
        rel_tag,
        {"Id": new_rid, "Type": W_HEADER_REL_TYPE, "Target": target},
    )
    return serialize_xml(root), new_rid


def ensure_header_content_type(ct_bytes: bytes, part_name: str = "/word/header_apa7.xml") -> bytes:
    root = parse_xml_bytes(ct_bytes)
    ov_tag = f"{{{CT_NS}}}Override"
    for ov in root.findall(ov_tag):
        if ov.get("PartName") == part_name:
            return serialize_xml(root)
    sub_el(root, ov_tag, {"PartName": part_name, "ContentType": HEADER_CONTENT_TYPE})
    return serialize_xml(root)


def ensure_image_relationship(
    rels_bytes: Optional[bytes], target: str
) -> Tuple[bytes, str]:
    if rels_bytes:
        root = parse_xml_bytes(rels_bytes)
    else:
        root = make_el(f"{{{PKG_REL_NS}}}Relationships")

    rel_tag = f"{{{PKG_REL_NS}}}Relationship"
    existing_ids = set()
    for rel in root.findall(rel_tag):
        rid = rel.get("Id", "")
        existing_ids.add(rid)
        if rel.get("Target") == target and rel.get("Type") == W_IMAGE_REL_TYPE:
            return serialize_xml(root), rid

    idx = 1
    while f"rId{idx}" in existing_ids:
        idx += 1
    new_rid = f"rId{idx}"
    sub_el(
        root,
        rel_tag,
        {"Id": new_rid, "Type": W_IMAGE_REL_TYPE, "Target": target},
    )
    return serialize_xml(root), new_rid


def ensure_image_content_type(ct_bytes: bytes, ext: str, mime: str) -> bytes:
    root = parse_xml_bytes(ct_bytes)
    def_tag = f"{{{CT_NS}}}Default"
    ext_clean = ext.lstrip(".").lower()
    for df in root.findall(def_tag):
        if (df.get("Extension") or "").lower() == ext_clean:
            return serialize_xml(root)
    sub_el(root, def_tag, {"Extension": ext_clean, "ContentType": mime})
    return serialize_xml(root)


def build_full_bleed_cover_section_p(img_rid: str) -> Any:
    """Build Page 1 section paragraph with full-bleed Letter image and 0 cm margins."""
    xml_str = (
        f'<w:p xmlns:w="{W_NS}" xmlns:r="{R_NS}" '
        f'xmlns:wp="{WP_NS}" xmlns:a="{A_NS}" xmlns:pic="{PIC_NS}">'
        "<w:pPr>"
        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
        "<w:sectPr>"
        '<w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/>'
        "<w:titlePg/>"
        "</w:sectPr>"
        "</w:pPr>"
        "<w:r>"
        "<w:rPr><w:noProof/></w:rPr>"
        "<w:drawing>"
        '<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        'relativeHeight="251658240" behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{LETTER_W_EMU}" cy="{LETTER_H_EMU}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        "<wp:wrapNone/>"
        '<wp:docPr id="9001" name="Portada APA7"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        "<a:graphic>"
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        "<pic:pic>"
        "<pic:nvPicPr>"
        '<pic:cNvPr id="9001" name="Portada APA7"/>'
        "<pic:cNvPicPr/>"
        "</pic:nvPicPr>"
        "<pic:blipFill>"
        f'<a:blip r:embed="{img_rid}"/>'
        "<a:stretch><a:fillRect/></a:stretch>"
        "</pic:blipFill>"
        "<pic:spPr>"
        "<a:xfrm>"
        '<a:off x="0" y="0"/>'
        f'<a:ext cx="{LETTER_W_EMU}" cy="{LETTER_H_EMU}"/>'
        "</a:xfrm>"
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        "</pic:spPr>"
        "</pic:pic>"
        "</a:graphicData>"
        "</a:graphic>"
        "</wp:anchor>"
        "</w:drawing>"
        "</w:r>"
        "</w:p>"
    )
    return parse_xml_bytes(xml_str.encode("utf-8"))


def configure_sect_pr(
    sect_pr: Any, header_rid: str, starts_after_visual_cover: bool = False
) -> None:
    remove_children(sect_pr, wtag("headerReference"))
    remove_children(sect_pr, wtag("type"))
    remove_children(sect_pr, wtag("titlePg"))

    hdr_ref = make_el(wtag("headerReference"), {wtag("type"): "default", rtag("id"): header_rid})
    sect_pr.insert(0, hdr_ref)

    if starts_after_visual_cover:
        sec_type = make_el(wtag("type"), {wtag("val"): "nextPage"})
        insert_idx = 1
        for child in list(sect_pr):
            if child.tag in (wtag("headerReference"), wtag("footerReference")):
                insert_idx = list(sect_pr).index(child) + 1
        sect_pr.insert(insert_idx, sec_type)

    pg_sz = get_or_create(sect_pr, wtag("pgSz"))
    pg_sz.set(wtag("w"), "12240")
    pg_sz.set(wtag("h"), "15840")
    if wtag("orient") in pg_sz.attrib:
        del pg_sz.attrib[wtag("orient")]

    pg_mar = get_or_create(sect_pr, wtag("pgMar"))
    pg_mar.set(wtag("top"), "1440")
    pg_mar.set(wtag("bottom"), "1440")
    pg_mar.set(wtag("left"), "1440")
    pg_mar.set(wtag("right"), "1440")
    pg_mar.set(wtag("header"), "720")
    pg_mar.set(wtag("footer"), "720")
    pg_mar.set(wtag("gutter"), "0")


# ---------------------------------------------------------------------------
# Core Document Transformation Pipeline
# ---------------------------------------------------------------------------

def process_single_docx(
    input_path_str: str,
    use_arial: bool = False,
    force_toc: bool = False,
    output_dir: Optional[str] = None,
    cover_image_path: Optional[str] = None,
) -> Dict[str, Any]:
    """Transform a single .docx file in memory to APA 7th Edition and save *_APA7.docx."""
    t0 = time.perf_counter()
    in_path = Path(input_path_str)
    if output_dir:
        out_folder = Path(output_dir)
        out_folder.mkdir(parents=True, exist_ok=True)
        out_path = out_folder / f"{in_path.stem}_APA7.docx"
    else:
        out_path = in_path.with_name(f"{in_path.stem}_APA7.docx")

    font_name = "Arial" if use_arial else "Times New Roman"
    sz_half_pt = "22" if use_arial else "24"

    raw_bytes = in_path.read_bytes()
    in_buf = io.BytesIO(raw_bytes)

    with zipfile.ZipFile(in_buf, "r") as zin:
        entries: Dict[str, bytes] = {name: zin.read(name) for name in zin.namelist()}

    doc_root = parse_xml_bytes(entries["word/document.xml"])
    body = doc_root.find(wtag("body"))
    if body is None:
        raise ValueError(f"Documento inválido sin <w:body>: {in_path.name}")

    # Separate final sectPr from body elements
    sect_pr = body.find(wtag("sectPr"))
    if sect_pr is None:
        sect_pr = make_el(wtag("sectPr"))
    body_children = [el for el in list(body) if el is not sect_pr]

    # Step 1: Detect [INDICE] marker & purge consecutive empty paragraphs / extra spaces
    has_indice_marker = False
    cleaned_children: List[Any] = []
    prev_was_empty = False
    prev_was_page_break = False

    for el in body_children:
        if el.tag == wtag("p"):
            txt = get_paragraph_text(el)
            if "[INDICE]" in txt or "[ÍNDICE]" in txt:
                has_indice_marker = True
                stripped_marker = txt.replace("[INDICE]", "").replace("[ÍNDICE]", "").strip()
                if not stripped_marker:
                    continue
                set_paragraph_text(el, stripped_marker, font_name, sz_half_pt)

            if is_standalone_page_break(el):
                if not prev_was_page_break and cleaned_children:
                    cleaned_children.append(el)
                prev_was_page_break = True
                prev_was_empty = False
                continue

            if is_empty_paragraph(el):
                # Purge consecutive empty paragraphs (and skip leading empty lines)
                if not cleaned_children or prev_was_empty or prev_was_page_break:
                    continue
                # Look ahead? We purge ALL purely blank filler paragraphs in rescue mode
                prev_was_empty = True
                continue

            if not is_monospace_paragraph(el):
                collapse_spaces_in_paragraph(el)

            prev_was_empty = False
            prev_was_page_break = False
            cleaned_children.append(el)
        else:
            prev_was_empty = False
            prev_was_page_break = False
            cleaned_children.append(el)

    # Remove purely empty paragraphs left over (keep content clean)
    cleaned_children = [
        el
        for el in cleaned_children
        if not (el.tag == wtag("p") and is_empty_paragraph(el))
    ]

    # Step 2: Detect Cover Page vs Body Elements
    cover_end = detect_cover_end_index(cleaned_children)
    cover_elements = cleaned_children[:cover_end]
    rest_elements = cleaned_children[cover_end:]

    # Ensure a clean page break separates Cover Page from Body if cover exists
    if cover_elements:
        while cover_elements and cover_elements[-1].tag == wtag("p") and is_standalone_page_break(cover_elements[-1]):
            cover_elements.pop()
        while rest_elements and rest_elements[0].tag == wtag("p") and is_standalone_page_break(rest_elements[0]):
            rest_elements.pop(0)

    # Step 3: Logical Reordering of Main Academic Sections
    rest_elements, reordered, section_counts = reorder_body_sections(rest_elements)

    # Step 4: Word count, estimated pages, and TOC decision
    all_text_words = 0
    for el in rest_elements:
        if el.tag == wtag("p"):
            all_text_words += len(get_paragraph_text(el).split())
        elif el.tag == wtag("tbl"):
            for t in el.iter(wtag("t")):
                if t.text:
                    all_text_words += len(t.text.split())

    est_pages = round(all_text_words / 275.0, 2)
    major_section_count = len(section_counts)

    apply_toc = (
        force_toc
        or has_indice_marker
        or est_pages >= 8.0
        or all_text_words >= 2200
        or (major_section_count >= 5 and all_text_words >= 1500)
    )

    # Step 5: Format Cover Page (preserve alignment, no first-line indent)
    for el in cover_elements:
        if el.tag == wtag("p") and not is_standalone_page_break(el):
            if has_drawing_or_media(el) and not get_paragraph_text(el).strip():
                format_paragraph_apa7(
                    el, font_name, sz_half_pt, jc="center", first_line=0, style_id="Normal"
                )
                continue
            jc = get_paragraph_jc(el) or "center"
            all_b, all_i = is_all_runs_bold_or_italic(el)
            format_paragraph_apa7(
                el,
                font_name,
                sz_half_pt,
                jc=jc,
                first_line=0,
                style_id="Normal",
                bold=True if all_b else None,
                italic=True if all_i else None,
            )

    # Step 6: Format Body, Normalize References, Captions, Headings & Protect Special Elements
    formatted_body: List[Any] = []
    headings_for_toc: List[Tuple[int, str]] = []
    in_references = False
    ref_buffer: List[Tuple[str, Any]] = []
    expect_caption_title_next = False

    def flush_references() -> None:
        if not ref_buffer:
            return
        ref_buffer.sort(key=lambda item: reference_sort_key(item[0]))
        for cleaned_txt, ref_p in ref_buffer:
            original_txt = re.sub(r"\s+", " ", get_paragraph_text(ref_p)).strip()
            # Keep original runs (and italic titles) when the entry is already clean
            keep_runs = cleaned_txt == original_txt
            if not keep_runs:
                set_paragraph_text(ref_p, cleaned_txt, font_name, sz_half_pt, bold=False, italic=False)
            format_paragraph_apa7(
                ref_p,
                font_name,
                sz_half_pt,
                jc="left",
                left_indent=720,
                hanging=720,
                first_line=0,
                style_id="Normal",
                bold=False,
                italic=None if keep_runs else False,
                strip_numpr=True,
            )
            formatted_body.append(ref_p)
        ref_buffer.clear()

    for el in rest_elements:
        if el.tag != wtag("p"):
            if in_references:
                flush_references()
            formatted_body.append(el)
            expect_caption_title_next = False
            continue

        if is_standalone_page_break(el):
            if in_references:
                flush_references()
                in_references = False
            if not formatted_body or not (
                formatted_body[-1].tag == wtag("p") and is_standalone_page_break(formatted_body[-1])
            ):
                formatted_body.append(el)
            expect_caption_title_next = False
            continue

        txt = get_paragraph_text(el).strip()
        canonical = match_canonical_section(txt)

        if canonical is not None:
            if in_references:
                flush_references()
            _rank, role = canonical
            in_references = role == "referencias"
            expect_caption_title_next = False

            # Ensure page break before major sections
            if role in PAGE_BREAK_BEFORE_ROLES:
                if formatted_body and not (
                    formatted_body[-1].tag == wtag("p") and is_standalone_page_break(formatted_body[-1])
                ):
                    formatted_body.append(make_page_break_p())

            format_paragraph_apa7(
                el,
                font_name,
                sz_half_pt,
                jc="center",
                first_line=0,
                style_id="Heading1",
                bold=True,
                italic=False,
            )
            headings_for_toc.append((1, txt))
            formatted_body.append(el)
            continue

        # Inside References section: collect & normalize entries
        if in_references:
            if not txt:
                continue
            cleaned_ref = clean_reference_text(txt)
            if cleaned_ref:
                ref_buffer.append((cleaned_ref, el))
            continue

        # Protected elements: monospace code blocks
        if is_monospace_paragraph(el):
            expect_caption_title_next = False
            formatted_body.append(el)
            continue

        # Protected elements: drawings/images
        if has_drawing_or_media(el) and len(txt) < 120:
            expect_caption_title_next = False
            format_paragraph_apa7(
                el,
                font_name,
                sz_half_pt,
                jc=get_paragraph_jc(el) or "center",
                first_line=0,
                style_id="Normal",
            )
            formatted_body.append(el)
            continue

        # Protected elements: bulleted/numbered lists
        if is_list_paragraph(el):
            expect_caption_title_next = False
            format_paragraph_apa7(
                el,
                font_name,
                sz_half_pt,
                jc="left",
                keep_existing_ind=True,
                keep_existing_jc=True,
            )
            formatted_body.append(el)
            continue

        # Protected elements: block quotes
        if is_block_quote_paragraph(el, txt):
            expect_caption_title_next = False
            format_paragraph_apa7(
                el,
                font_name,
                sz_half_pt,
                jc="left",
                left_indent=720,
                first_line=0,
                style_id="Normal",
            )
            formatted_body.append(el)
            continue

        # APA 7 Table / Figure captions
        cap_match = re.match(
            r"^((?:Tabla|Figura)\s+\d+[a-zA-Z]?)(?:\s*[:.\-–—]\s*|\s+)(.+)$",
            txt,
            re.IGNORECASE,
        )
        standalone_cap_match = re.match(
            r"^((?:Tabla|Figura)\s+\d+[a-zA-Z]?)\.?\s*$", txt, re.IGNORECASE
        )
        if cap_match:
            label = cap_match.group(1).strip()
            title_txt = cap_match.group(2).strip()
            set_paragraph_text(el, label, font_name, sz_half_pt, bold=True, italic=False)
            format_paragraph_apa7(
                el, font_name, sz_half_pt, jc="left", first_line=0, style_id="Normal", bold=True, italic=False
            )
            formatted_body.append(el)

            title_p = make_el(wtag("p"))
            set_paragraph_text(title_p, title_txt, font_name, sz_half_pt, bold=False, italic=True)
            format_paragraph_apa7(
                title_p, font_name, sz_half_pt, jc="left", first_line=0, style_id="Normal", bold=False, italic=True
            )
            formatted_body.append(title_p)
            expect_caption_title_next = False
            continue
        elif standalone_cap_match:
            set_paragraph_text(
                el, standalone_cap_match.group(1).strip(), font_name, sz_half_pt, bold=True, italic=False
            )
            format_paragraph_apa7(
                el, font_name, sz_half_pt, jc="left", first_line=0, style_id="Normal", bold=True, italic=False
            )
            formatted_body.append(el)
            expect_caption_title_next = True
            continue
        elif expect_caption_title_next and len(txt) <= 140:
            format_paragraph_apa7(
                el, font_name, sz_half_pt, jc="left", first_line=0, style_id="Normal", bold=False, italic=True
            )
            formatted_body.append(el)
            expect_caption_title_next = False
            continue

        expect_caption_title_next = False

        # Headings Hierarchy (Levels 1, 2, 3)
        h_level = detect_heading_level(el, txt)
        if h_level == 1:
            format_paragraph_apa7(
                el, font_name, sz_half_pt, jc="center", first_line=0, style_id="Heading1", bold=True, italic=False
            )
            headings_for_toc.append((1, txt))
            formatted_body.append(el)
            continue
        elif h_level == 2:
            format_paragraph_apa7(
                el, font_name, sz_half_pt, jc="left", first_line=0, style_id="Heading2", bold=True, italic=False
            )
            headings_for_toc.append((2, txt))
            formatted_body.append(el)
            continue
        elif h_level == 3:
            format_paragraph_apa7(
                el, font_name, sz_half_pt, jc="left", first_line=0, style_id="Heading3", bold=True, italic=True
            )
            headings_for_toc.append((3, txt))
            formatted_body.append(el)
            continue

        # Standard narrative paragraph: APA 7 left-aligned, 1.27 cm first-line indent
        format_paragraph_apa7(
            el, font_name, sz_half_pt, jc="left", first_line=720, style_id="Normal"
        )
        formatted_body.append(el)

    if in_references:
        flush_references()

    # Step 7: Assemble final body ([Full-Bleed Visual Cover] -> Cover -> [Page Break] -> [TOC + Page Break] -> Body -> sectPr)
    final_children: List[Any] = []
    rels_bytes = entries.get("word/_rels/document.xml.rels")

    has_visual_cover = False
    if cover_image_path:
        cov_path = Path(cover_image_path)
        if cov_path.is_file():
            ext = cov_path.suffix.lower().lstrip(".")
            if ext == "jpg":
                mime = "image/jpeg"
            elif ext == "jpeg":
                mime = "image/jpeg"
            else:
                ext = "png"
                mime = "image/png"
            media_rel_target = f"media/cover_apa7.{ext}"
            entries[f"word/{media_rel_target}"] = cov_path.read_bytes()
            entries["[Content_Types].xml"] = ensure_image_content_type(
                entries["[Content_Types].xml"], ext, mime
            )
            rels_bytes, img_rid = ensure_image_relationship(rels_bytes, media_rel_target)
            final_children.append(build_full_bleed_cover_section_p(img_rid))
            has_visual_cover = True

    if cover_elements:
        final_children.extend(cover_elements)
        final_children.append(make_page_break_p())

    if apply_toc:
        toc_elems = build_toc_elements(headings_for_toc, font_name, sz_half_pt)
        final_children.extend(toc_elems)

    # Prevent duplicate page break right after TOC or Cover
    while (
        formatted_body
        and formatted_body[0].tag == wtag("p")
        and is_standalone_page_break(formatted_body[0])
        and final_children
        and (
            is_standalone_page_break(final_children[-1])
            or (has_visual_cover and len(final_children) == 1)
        )
    ):
        formatted_body.pop(0)

    final_children.extend(formatted_body)

    # Rebuild <w:body> with <w:sectPr> guaranteed as last child
    for child in list(body):
        body.remove(child)
    for child in final_children:
        body.append(child)

    # Update rels, content types, styles, settings, header, and sectPr
    rels_bytes, header_rid = ensure_header_relationship(rels_bytes, "header_apa7.xml")
    entries["word/_rels/document.xml.rels"] = rels_bytes
    entries["word/header_apa7.xml"] = build_apa7_header_xml(font_name, sz_half_pt)
    entries["[Content_Types].xml"] = ensure_header_content_type(
        entries["[Content_Types].xml"], "/word/header_apa7.xml"
    )
    entries["word/styles.xml"] = build_apa7_styles_xml(
        entries.get("word/styles.xml"), font_name, sz_half_pt
    )
    entries["word/settings.xml"] = update_settings_xml(entries.get("word/settings.xml"))

    configure_sect_pr(sect_pr, header_rid, starts_after_visual_cover=has_visual_cover)
    body.append(sect_pr)

    entries["word/document.xml"] = serialize_xml(doc_root)

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)

    out_path.write_bytes(out_buf.getvalue())
    elapsed_ms = round((time.perf_counter() - t0) * 1000.0, 2)

    return {
        "input": str(in_path),
        "output": str(out_path),
        "name": in_path.name,
        "output_name": out_path.name,
        "elapsed_ms": elapsed_ms,
        "words": all_text_words,
        "est_pages": est_pages,
        "toc_applied": apply_toc,
        "reordered": reordered,
        "cover_applied": has_visual_cover,
        "headings_count": len(headings_for_toc),
    }


def _worker_task(
    args_tuple: Tuple[str, bool, bool, Optional[str], Optional[str]]
) -> Dict[str, Any]:
    path_str, use_arial, force_toc, output_dir, cover_image_path = args_tuple
    try:
        res = process_single_docx(
            path_str,
            use_arial=use_arial,
            force_toc=force_toc,
            output_dir=output_dir,
            cover_image_path=cover_image_path,
        )
        res["ok"] = True
        return res
    except Exception as exc:
        return {
            "ok": False,
            "input": path_str,
            "name": Path(path_str).name,
            "error": str(exc),
        }


# ---------------------------------------------------------------------------
# File Collection & Paginated Batch Execution
# ---------------------------------------------------------------------------

def collect_docx_files(inputs: List[str]) -> List[Path]:
    found: List[Path] = []
    seen = set()
    for raw in inputs:
        p = Path(raw).resolve()
        if not p.exists():
            print(f"[AVISO] Ruta no encontrada: {raw}", flush=True)
            continue
        if p.is_dir():
            candidates = sorted(p.rglob("*.docx"))
        else:
            candidates = [p] if p.suffix.lower() == ".docx" else []

        for item in candidates:
            if item.name.startswith("~$") or item.stem.endswith("_APA7"):
                continue
            key = str(item).lower()
            if key not in seen:
                seen.add(key)
                found.append(item)
    return found


def find_cover_image(explicit_cover: Optional[str] = None) -> Optional[Path]:
    """Resolve cover image from --cover or from caratula_entrada/."""
    if explicit_cover:
        p = Path(explicit_cover).resolve()
        if p.is_file() and p.suffix.lower() in SUPPORTED_COVER_EXTS:
            return p
        print(f"[AVISO] Imagen de portada no válida o no encontrada: {explicit_cover}", flush=True)
        return None

    if DEFAULT_COVER_DIR.is_dir():
        candidates = sorted(
            item
            for item in DEFAULT_COVER_DIR.iterdir()
            if item.is_file() and item.suffix.lower() in SUPPORTED_COVER_EXTS
        )
        if candidates:
            return candidates[0]
    return None


def ensure_workflow_folders() -> None:
    for folder in (DEFAULT_COVER_DIR, DEFAULT_INPUT_DIR, DEFAULT_OUTPUT_DIR):
        folder.mkdir(parents=True, exist_ok=True)


def run_batch_pipeline(
    files: List[Path],
    use_arial: bool = False,
    force_toc: bool = False,
    batch_size: int = BATCH_SIZE,
    workers_override: Optional[int] = None,
    output_dir: Optional[Path] = None,
    cover_image: Optional[Path] = None,
) -> List[Dict[str, Any]]:
    profile = print_hardware_telemetry()
    workers = workers_override if workers_override and workers_override >= 1 else profile["optimal_workers"]
    xml_mode = "lxml-C" if USING_LXML else "stdlib-ElementTree"
    font_label = "Arial 11 pt" if use_arial else "Times New Roman 12 pt"
    cover_label = cover_image.name if cover_image else "Ninguna"
    print(
        f"[MOTOR] XML: {xml_mode} | Fuente: {font_label} | Archivos: {len(files)} | "
        f"Tamaño de lote: {batch_size} | Portada visual: {cover_label}",
        flush=True,
    )

    batches = [files[i : i + batch_size] for i in range(0, len(files), batch_size)]
    total_batches = len(batches)
    all_results: List[Dict[str, Any]] = []
    suite_t0 = time.perf_counter()
    out_dir_str = str(output_dir) if output_dir else None
    cover_str = str(cover_image) if cover_image else None

    for b_idx, batch in enumerate(batches, start=1):
        b_t0 = time.perf_counter()
        tasks = [(str(f), use_arial, force_toc, out_dir_str, cover_str) for f in batch]
        max_w = min(workers, len(tasks))

        if max_w == 1:
            batch_results = [_worker_task(t) for t in tasks]
        else:
            with ProcessPoolExecutor(max_workers=max_w) as pool:
                batch_results = list(pool.map(_worker_task, tasks))

        batch_ms = round((time.perf_counter() - b_t0) * 1000.0, 2)
        ok_count = sum(1 for r in batch_results if r.get("ok"))

        for r in batch_results:
            if r.get("ok"):
                toc_txt = "Índice: SÍ" if r["toc_applied"] else "Índice: NO"
                reord_txt = " | Reordenado: SÍ" if r["reordered"] else ""
                cov_txt = " | Portada: SÍ" if r.get("cover_applied") else ""
                print(
                    f"  -> {r['name']} => {r['output_name']} | "
                    f"{r['elapsed_ms']:.2f} ms | {r['words']} pal. (~{r['est_pages']:.1f} pág.) | "
                    f"{toc_txt}{reord_txt}{cov_txt}",
                    flush=True,
                )
            else:
                print(f"  [ERROR] {r['name']}: {r.get('error')}", flush=True)

        print(
            f"Lote {b_idx}/{total_batches}: {ok_count}/{len(batch)} archivos listos en {batch_ms:.2f} ms",
            flush=True,
        )
        all_results.extend(batch_results)
        gc.collect()

    total_ms = round((time.perf_counter() - suite_t0) * 1000.0, 2)
    ok_total = sum(1 for r in all_results if r.get("ok"))
    print(
        f"[FIN] {ok_total}/{len(files)} documentos formateados bajo APA 7 en {total_ms:.2f} ms totales.",
        flush=True,
    )
    return all_results


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="APA7 Turbo Engine - Formateador XML multi-núcleo por lotes (Normas APA 7.ª ed.)."
    )
    parser.add_argument(
        "targets",
        nargs="*",
        help="Uno o más archivos .docx o carpetas con documentos Word (si se omite, usa trabajos_entrada/).",
    )
    parser.add_argument(
        "--arial",
        action="store_true",
        help="Usar Arial 11 pt en lugar de Times New Roman 12 pt.",
    )
    parser.add_argument(
        "--toc",
        action="store_true",
        help="Forzar inserción de Índice/Tabla de Contenido incluso en documentos cortos.",
    )
    parser.add_argument(
        "--cover",
        type=str,
        default=None,
        help="Ruta a una imagen .png/.jpg para insertar como portada a página completa en la página 1.",
    )
    parser.add_argument(
        "--output-dir",
        type=str,
        default=None,
        help="Carpeta destino para guardar los documentos formateados.",
    )
    parser.add_argument(
        "--batch-size",
        type=int,
        default=BATCH_SIZE,
        help="Cantidad máxima de documentos por lote (por defecto: 10).",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=None,
        help="Sobrescribir el número automático de procesos paralelos.",
    )
    return parser.parse_args(argv)


def main() -> int:
    ensure_dependencies(auto_install=True)
    ensure_workflow_folders()
    args = parse_args()

    default_mode = len(args.targets) == 0
    if default_mode:
        files = collect_docx_files([str(DEFAULT_INPUT_DIR)])
        output_dir: Optional[Path] = (
            Path(args.output_dir).resolve() if args.output_dir else DEFAULT_OUTPUT_DIR
        )
        if not files:
            print(
                f"[AVISO] La carpeta '{DEFAULT_INPUT_DIR.name}/' está vacía. "
                f"Coloca tus documentos .docx en '{DEFAULT_INPUT_DIR.name}/' "
                f"(y opcionalmente una portada en '{DEFAULT_COVER_DIR.name}/') "
                "o arrastra archivos sobre Formatear_APA7.bat.",
                flush=True,
            )
            return 0
    else:
        files = collect_docx_files(args.targets)
        output_dir = Path(args.output_dir).resolve() if args.output_dir else None
        if not files:
            print("[AVISO] No se encontraron archivos .docx válidos para procesar.", flush=True)
            return 1

    cover_image = find_cover_image(args.cover)
    results = run_batch_pipeline(
        files,
        use_arial=args.arial,
        force_toc=args.toc,
        batch_size=max(1, args.batch_size),
        workers_override=args.workers,
        output_dir=output_dir,
        cover_image=cover_image,
    )
    return 0 if all(r.get("ok") for r in results) else 2


if __name__ == "__main__":
    raise SystemExit(main())
