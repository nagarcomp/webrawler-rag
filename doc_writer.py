"""
doc_writer.py
=============
Builds a well-structured .docx file from a list of PageSummary objects.

Document structure
------------------
  Cover page  — seed URL, depth, crawl stats, timestamp
  Table of Contents  — auto-generated bookmarked list
  Per-page section  (one per PageSummary)
    H1  Page title
    ── Metadata table (URL, depth, word count)
    H2  "Intent"
    ── Intent paragraph
    H2  "Content Summary"
    ── Summary paragraph
    ── Error notice (if page failed)
  Back page  — usage guidance for RAG consumers

License-safe dependencies
--------------------------
- python-docx (MIT)
"""

from __future__ import annotations

import logging
import os
from datetime import datetime
from typing import List, Optional
from urllib.parse import urlparse

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from summariser import PageSummary, ProgramData

logger = logging.getLogger(__name__)

# ── Colour palette ─────────────────────────────────────────────────────────────

CLR_BRAND      = RGBColor(0x1F, 0x39, 0x64)   # dark navy  — H1
CLR_ACCENT     = RGBColor(0x2E, 0x74, 0xB5)   # medium blue — H2
CLR_TABLE_HDR  = RGBColor(0x2E, 0x74, 0xB5)
CLR_TABLE_ALT  = RGBColor(0xDD, 0xEB, 0xF7)
CLR_WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
CLR_DARK_TEXT  = RGBColor(0x1A, 0x1A, 0x2E)
CLR_MUTED      = RGBColor(0x60, 0x60, 0x60)
CLR_RULE       = RGBColor(0xBF, 0xBF, 0xBF)
CLR_WARN_BG    = RGBColor(0xFF, 0xF3, 0xCD)   # amber — error notice
CLR_INTENT_BG  = RGBColor(0xE8, 0xF4, 0xFD)   # light blue — intent callout
CLR_CODE_BG    = RGBColor(0xF2, 0xF2, 0xF2)
CLR_DEPTH_COLS = [
    RGBColor(0x1F, 0x39, 0x64),   # depth 0
    RGBColor(0x2E, 0x74, 0xB5),   # depth 1
    RGBColor(0x17, 0x6B, 0x87),   # depth 2
    RGBColor(0x0D, 0x6E, 0x40),   # depth 3
    RGBColor(0x6A, 0x0D, 0xAD),   # depth 4+
]


# ── Low-level XML helpers ──────────────────────────────────────────────────────

def _rgb_hex(rgb: RGBColor) -> str:
    return str(rgb).upper()


def _set_cell_bg(cell, rgb: RGBColor):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  _rgb_hex(rgb))
    tcPr.append(shd)


def _set_para_shading(para, rgb: RGBColor):
    pPr = para._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"),   "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"),  _rgb_hex(rgb))
    pPr.append(shd)


def _add_bottom_border(para, rgb: RGBColor = CLR_RULE):
    pPr  = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot  = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    "6")
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), _rgb_hex(rgb))
    pBdr.append(bot)
    pPr.append(pBdr)


def _horizontal_rule(doc: Document):
    para = doc.add_paragraph()
    _add_bottom_border(para)
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(6)
    return para


def _set_cell_padding(cell, top=60, bottom=60, left=100, right=100):
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    mar  = OxmlElement("w:tcMar")
    for side, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"),    str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcPr.append(mar)


def _add_bookmark(para, bookmark_id: int, name: str):
    """Wrap paragraph text in a Word bookmark (used for TOC links)."""
    run   = para.runs[0] if para.runs else para.add_run("")
    r_elm = run._r
    bm_start = OxmlElement("w:bookmarkStart")
    bm_start.set(qn("w:id"),   str(bookmark_id))
    bm_start.set(qn("w:name"), name)
    r_elm.addprevious(bm_start)
    bm_end = OxmlElement("w:bookmarkEnd")
    bm_end.set(qn("w:id"), str(bookmark_id))
    r_elm.addnext(bm_end)


# ── Document-level helpers ─────────────────────────────────────────────────────

def _setup_doc() -> Document:
    doc = Document()
    for section in doc.sections:
        section.top_margin    = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin   = Cm(2.5)
        section.right_margin  = Cm(2.5)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    return doc


def _depth_colour(depth: int) -> RGBColor:
    idx = min(depth, len(CLR_DEPTH_COLS) - 1)
    return CLR_DEPTH_COLS[idx]


def _add_heading(doc: Document, text: str, level: int, bookmark_id: Optional[int] = None) -> None:
    para = doc.add_paragraph()
    para.paragraph_format.space_before   = Pt(14 if level == 1 else 10 if level == 2 else 6)
    para.paragraph_format.space_after    = Pt(4)
    para.paragraph_format.keep_with_next = True

    if level == 1:
        run = para.add_run(text)
        run.bold = True
        run.font.size      = Pt(15)
        run.font.color.rgb = CLR_BRAND
        _add_bottom_border(para)
    elif level == 2:
        run = para.add_run(text)
        run.bold = True
        run.font.size      = Pt(12)
        run.font.color.rgb = CLR_ACCENT
    else:
        run = para.add_run(text)
        run.bold = True
        run.font.size      = Pt(10.5)
        run.font.color.rgb = CLR_DARK_TEXT

    if bookmark_id is not None:
        _add_bookmark(para, bookmark_id, f"page_{bookmark_id}")


def _add_body_text(doc: Document, text: str, shading: Optional[RGBColor] = None) -> None:
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(2)
    para.paragraph_format.space_after  = Pt(6)
    run = para.add_run(text)
    run.font.size      = Pt(10.5)
    run.font.color.rgb = CLR_DARK_TEXT
    if shading:
        _set_para_shading(para, shading)
        para.paragraph_format.left_indent = Cm(0.4)


def _add_meta_table(doc: Document, ps: PageSummary) -> None:
    """Render a 2-column key-value table with URL / Depth / Words."""
    rows_data = [
        ("URL",       ps.url),
        ("Depth",     str(ps.depth)),
        ("Word Count", f"{ps.word_count:,}" if ps.word_count else "N/A"),
    ]
    table = doc.add_table(rows=len(rows_data), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    # fixed column widths
    for row_idx, (key, value) in enumerate(rows_data):
        row  = table.rows[row_idx]
        bg   = CLR_TABLE_ALT if row_idx % 2 == 0 else CLR_WHITE

        key_cell = row.cells[0]
        _set_cell_bg(key_cell, CLR_TABLE_HDR)
        _set_cell_padding(key_cell)
        key_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        kp = key_cell.paragraphs[0]
        kp.paragraph_format.space_before = Pt(2)
        kp.paragraph_format.space_after  = Pt(2)
        kr = kp.add_run(key)
        kr.bold            = True
        kr.font.size       = Pt(9)
        kr.font.color.rgb  = CLR_WHITE

        val_cell = row.cells[1]
        _set_cell_bg(val_cell, bg)
        _set_cell_padding(val_cell)
        val_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        vp = val_cell.paragraphs[0]
        vp.paragraph_format.space_before = Pt(2)
        vp.paragraph_format.space_after  = Pt(2)
        vr = vp.add_run(value)
        vr.font.size       = Pt(9)
        vr.font.color.rgb  = CLR_DARK_TEXT
        # make URLs slightly smaller to avoid overflow
        if key == "URL":
            vr.font.size = Pt(7.5)

    # spacing after table
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_error_notice(doc: Document, error_text: str) -> None:
    para = doc.add_paragraph()
    para.paragraph_format.left_indent = Cm(0.4)
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after  = Pt(6)
    _set_para_shading(para, CLR_WARN_BG)
    run = para.add_run(f"⚠  Note: {error_text}")
    run.font.size      = Pt(9.5)
    run.font.color.rgb = RGBColor(0x85, 0x61, 0x04)
    run.italic         = True


# ── Cover page ─────────────────────────────────────────────────────────────────

def _add_cover_page(
    doc:          Document,
    seed_url:     str,
    max_depth:    int,
    total_pages:  int,
    success_pages: int,
    summariser_mode: str,
    generated_at: datetime,
) -> None:
    # Main title
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_before = Pt(72)
    title_para.paragraph_format.space_after  = Pt(8)
    tr = title_para.add_run("Web Crawl RAG Dataset")
    tr.bold            = True
    tr.font.size       = Pt(30)
    tr.font.color.rgb  = CLR_BRAND

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.paragraph_format.space_after = Pt(4)
    sr = sub.add_run("Structured knowledge base for Retrieval-Augmented Generation")
    sr.font.size      = Pt(14)
    sr.font.color.rgb = CLR_ACCENT
    sr.italic         = True

    _horizontal_rule(doc)

    # Stats table
    domain = urlparse(seed_url).netloc or seed_url
    stats = [
        ("Seed URL",         seed_url),
        ("Domain",           domain),
        ("Max Depth",        str(max_depth)),
        ("Pages Crawled",    str(total_pages)),
        ("Pages Succeeded",  str(success_pages)),
        ("Failed Pages",     str(total_pages - success_pages)),
        ("Summariser Mode",  summariser_mode.upper()),
        ("Generated At",     generated_at.strftime("%Y-%m-%d  %H:%M:%S UTC")),
    ]
    table = doc.add_table(rows=len(stats), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, (k, v) in enumerate(stats):
        row = table.rows[i]
        bg  = CLR_TABLE_ALT if i % 2 == 0 else CLR_WHITE

        kc = row.cells[0]
        _set_cell_bg(kc, CLR_TABLE_HDR)
        _set_cell_padding(kc)
        kp = kc.paragraphs[0]
        kr = kp.add_run(k)
        kr.bold           = True
        kr.font.size      = Pt(10)
        kr.font.color.rgb = CLR_WHITE

        vc = row.cells[1]
        _set_cell_bg(vc, bg)
        _set_cell_padding(vc)
        vp = vc.paragraphs[0]
        vr = vp.add_run(v)
        vr.font.size      = Pt(10)
        vr.font.color.rgb = CLR_DARK_TEXT
        if k == "Seed URL":
            vr.font.size = Pt(8)

    doc.add_page_break()


# ── Table of Contents ──────────────────────────────────────────────────────────

def _add_toc(doc: Document, summaries: List[PageSummary]) -> None:
    _add_heading(doc, "Table of Contents", level=1)

    for idx, ps in enumerate(summaries):
        bm_id = idx + 1
        para  = doc.add_paragraph()
        para.paragraph_format.left_indent  = Cm(0.3 * (ps.depth + 1))
        para.paragraph_format.space_before = Pt(2)
        para.paragraph_format.space_after  = Pt(2)

        # depth badge
        badge = para.add_run(f"[D{ps.depth}] ")
        badge.font.size      = Pt(8)
        badge.font.color.rgb = _depth_colour(ps.depth)
        badge.bold           = True

        # title text
        label = ps.title or ps.url
        if len(label) > 100:
            label = label[:97] + "…"
        title_run = para.add_run(label)
        title_run.font.size      = Pt(10)
        title_run.font.color.rgb = CLR_ACCENT
        title_run.underline      = True

        # error flag
        if ps.error:
            err_run = para.add_run("  ⚠ failed")
            err_run.font.size      = Pt(8)
            err_run.font.color.rgb = RGBColor(0xDC, 0x35, 0x45)
            err_run.italic         = True

    doc.add_page_break()


# ── Per-page section ───────────────────────────────────────────────────────────

def _add_page_section(doc: Document, ps: PageSummary, section_num: int, bookmark_id: int) -> None:
    """Write a complete section for one crawled page."""

    # ── H1: title ──────────────────────────────────────────────────────────────
    display_title = ps.title or ps.url
    if len(display_title) > 120:
        display_title = display_title[:117] + "…"

    _add_heading(
        doc,
        f"{section_num}. {display_title}",
        level       = 1,
        bookmark_id = bookmark_id,
    )

    # ── metadata table ─────────────────────────────────────────────────────────
    _add_meta_table(doc, ps)

    # ── Intent ─────────────────────────────────────────────────────────────────
    _add_heading(doc, "Intent", level=2)
    _add_body_text(doc, ps.intent or "(intent unavailable)", shading=CLR_INTENT_BG)

    # ── Content Summary ────────────────────────────────────────────────────────
    _add_heading(doc, "Content Summary", level=2)
    if ps.summary:
        _add_body_text(doc, ps.summary)
    else:
        _add_body_text(doc, "(No content could be extracted from this page.)")

    # ── Error notice ───────────────────────────────────────────────────────────
    if ps.error:
        _add_error_notice(doc, ps.error)

    _horizontal_rule(doc)


# ── Back page ──────────────────────────────────────────────────────────────────

def _add_back_page(doc: Document) -> None:
    doc.add_page_break()
    _add_heading(doc, "RAG Usage Guidance", level=1)

    guidance_items = [
        (
            "Chunking strategy",
            "Each section between horizontal rules (one per URL) is an ideal atomic chunk. "
            "Preserve the URL metadata so retrievers can cite the source.",
        ),
        (
            "Embedding",
            "Embed 'Intent' + 'Content Summary' together for dense retrieval. "
            "The title and URL can be stored as metadata fields.",
        ),
        (
            "Freshness",
            "Re-run the crawler periodically to keep the knowledge base current. "
            "Use the 'Generated At' timestamp on the cover page to track staleness.",
        ),
        (
            "Quality filter",
            "Pages marked ⚠ failed contain no summarised content and should be "
            "excluded from the vector index until they can be re-crawled successfully.",
        ),
        (
            "Depth interpretation",
            "[D0] = seed URL (most authoritative). "
            "[D1] = one hop from seed. "
            "[D2+] = deeper; may be less directly relevant to the core topic.",
        ),
    ]

    for title, body in guidance_items:
        h3_para = doc.add_paragraph()
        h3_para.paragraph_format.space_before = Pt(8)
        h3_para.paragraph_format.space_after  = Pt(2)
        hr = h3_para.add_run(title)
        hr.bold            = True
        hr.font.size       = Pt(11)
        hr.font.color.rgb  = CLR_ACCENT
        _add_body_text(doc, body)


# ── Program catalog helpers ────────────────────────────────────────────────────

def _add_bullet_list(doc: Document, items: List[str], indent_cm: float = 0.4) -> None:
    """Render a list of strings as indented bullet points."""
    for item in items:
        para = doc.add_paragraph(style="List Bullet")
        para.paragraph_format.left_indent  = Cm(indent_cm)
        para.paragraph_format.space_before = Pt(1)
        para.paragraph_format.space_after  = Pt(1)
        run = para.add_run(item)
        run.font.size      = Pt(10)
        run.font.color.rgb = CLR_DARK_TEXT


def _add_quick_facts_table(doc: Document, pd: ProgramData) -> None:
    """Render a 2-column quick-facts table for a program."""
    rows_data = [
        ("Institution / Provider", pd.institution or "—"),
        ("Degree / Certificate",   pd.degree_type  or _infer_degree_type(pd.program_name, pd.title)),
        ("Duration",               pd.duration     or "—"),
        ("Delivery Mode",          pd.mode         or "—"),
        ("Fee",                    pd.fee          or "—"),
        ("URL",                    pd.url),
    ]
    table = doc.add_table(rows=len(rows_data), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    for row_idx, (key, value) in enumerate(rows_data):
        row = table.rows[row_idx]
        bg  = CLR_TABLE_ALT if row_idx % 2 == 0 else CLR_WHITE

        kc = row.cells[0]
        _set_cell_bg(kc, CLR_TABLE_HDR)
        _set_cell_padding(kc)
        kp = kc.paragraphs[0]
        kp.paragraph_format.space_before = Pt(2)
        kp.paragraph_format.space_after  = Pt(2)
        kr = kp.add_run(key)
        kr.bold           = True
        kr.font.size      = Pt(9)
        kr.font.color.rgb = CLR_WHITE

        vc = row.cells[1]
        _set_cell_bg(vc, bg)
        _set_cell_padding(vc)
        vp = vc.paragraphs[0]
        vp.paragraph_format.space_before = Pt(2)
        vp.paragraph_format.space_after  = Pt(2)
        vr = vp.add_run(value)
        vr.font.size      = Pt(9 if key != "URL" else 7.5)
        vr.font.color.rgb = CLR_DARK_TEXT

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_curriculum_table(doc: Document, modules: List[str], details: List[str]) -> None:
    """Render curriculum modules as a numbered table with optional descriptions."""
    if not modules:
        _add_body_text(doc, "(Curriculum details not available for this program.)")
        return

    table = doc.add_table(rows=1 + len(modules), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header row
    hdr = table.rows[0]
    for cell, label in zip(hdr.cells, ["Module", "Description / Topics"]):
        _set_cell_bg(cell, CLR_TABLE_HDR)
        _set_cell_padding(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(2)
        r = p.add_run(label)
        r.bold           = True
        r.font.size      = Pt(9)
        r.font.color.rgb = CLR_WHITE

    for idx, module in enumerate(modules):
        row = table.rows[idx + 1]
        bg  = CLR_TABLE_ALT if idx % 2 == 0 else CLR_WHITE

        # Module name cell
        mc = row.cells[0]
        _set_cell_bg(mc, bg)
        _set_cell_padding(mc)
        mp = mc.paragraphs[0]
        mp.paragraph_format.space_before = Pt(2)
        mp.paragraph_format.space_after  = Pt(2)
        mr = mp.add_run(f"{idx + 1}. {module}")
        mr.font.size      = Pt(9)
        mr.font.color.rgb = CLR_DARK_TEXT
        mr.bold           = True

        # Detail cell
        dc = row.cells[1]
        _set_cell_bg(dc, bg)
        _set_cell_padding(dc)
        dp = dc.paragraphs[0]
        dp.paragraph_format.space_before = Pt(2)
        dp.paragraph_format.space_after  = Pt(2)
        detail = details[idx] if idx < len(details) else ""
        # Truncate long detail text
        if len(detail) > 400:
            detail = detail[:397] + "…"
        dr = dp.add_run(detail or "—")
        dr.font.size      = Pt(8.5)
        dr.font.color.rgb = CLR_DARK_TEXT

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _infer_degree_type(program_name: str, title: str) -> str:
    """Heuristically infer degree/cert type from program name."""
    text = (program_name + " " + title).lower()
    if "postgraduate diploma" in text or "pg diploma" in text or "epgd" in text:
        return "Post-Graduate Diploma"
    if "pg program" in text or "post graduate program" in text:
        return "PG Program"
    if "master" in text or " ms " in text or " mba " in text:
        return "Masters Degree"
    if "certificate" in text:
        return "Certificate"
    if "bachelor" in text or " bca " in text or " bba " in text:
        return "Bachelor's Degree"
    if "doctor" in text or " dba " in text or " phd " in text:
        return "Doctorate"
    return "Program"


def _add_program_cover(
    doc: Document,
    seed_url: str,
    total_programs: int,
    link_filter: str,
    generated_at: datetime,
) -> None:
    """Cover page for the program catalog document."""
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.space_before = Pt(60)
    title_para.paragraph_format.space_after  = Pt(8)
    tr = title_para.add_run("Program Catalog")
    tr.bold           = True
    tr.font.size      = Pt(32)
    tr.font.color.rgb = CLR_BRAND

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.paragraph_format.space_after = Pt(4)
    sr = sub.add_run(f'Programs under "{link_filter}"')
    sr.font.size      = Pt(15)
    sr.font.color.rgb = CLR_ACCENT
    sr.italic         = True

    _horizontal_rule(doc)

    domain = urlparse(seed_url).netloc or seed_url
    stats = [
        ("Source Site",       seed_url),
        ("Domain",            domain),
        ("Section / Filter",  link_filter),
        ("Programs Found",    str(total_programs)),
        ("Generated At",      generated_at.strftime("%Y-%m-%d  %H:%M:%S UTC")),
    ]
    table = doc.add_table(rows=len(stats), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for i, (k, v) in enumerate(stats):
        row = table.rows[i]
        bg  = CLR_TABLE_ALT if i % 2 == 0 else CLR_WHITE
        kc = row.cells[0]
        _set_cell_bg(kc, CLR_TABLE_HDR)
        _set_cell_padding(kc)
        kr = kc.paragraphs[0].add_run(k)
        kr.bold = True; kr.font.size = Pt(10); kr.font.color.rgb = CLR_WHITE
        vc = row.cells[1]
        _set_cell_bg(vc, bg)
        _set_cell_padding(vc)
        vr = vc.paragraphs[0].add_run(v)
        vr.font.size = Pt(10 if k != "Source Site" else 8)
        vr.font.color.rgb = CLR_DARK_TEXT

    doc.add_page_break()


def _add_program_toc(doc: Document, programs: List[ProgramData]) -> None:
    """Table of contents for the program catalog."""
    _add_heading(doc, "Programs Index", level=1)
    for idx, pd in enumerate(programs):
        para  = doc.add_paragraph()
        para.paragraph_format.left_indent  = Cm(0.4)
        para.paragraph_format.space_before = Pt(2)
        para.paragraph_format.space_after  = Pt(2)

        num_run = para.add_run(f"{idx + 1:>2}.  ")
        num_run.font.size      = Pt(10)
        num_run.font.color.rgb = CLR_MUTED

        label = pd.program_name or pd.title or pd.url
        if len(label) > 110:
            label = label[:107] + "…"
        title_run = para.add_run(label)
        title_run.font.size      = Pt(10)
        title_run.font.color.rgb = CLR_ACCENT
        title_run.underline      = True

        if pd.institution:
            inst_run = para.add_run(f"  —  {pd.institution}")
            inst_run.font.size      = Pt(9)
            inst_run.font.color.rgb = CLR_MUTED
            inst_run.italic         = True

        if pd.error:
            err_run = para.add_run("  ⚠ failed")
            err_run.font.size      = Pt(8)
            err_run.font.color.rgb = RGBColor(0xDC, 0x35, 0x45)
            err_run.italic         = True

    doc.add_page_break()


def _add_faculty_table(doc: Document, faculty: List[dict]) -> None:
    """Render faculty as a 3-column table: Name | Designation | Research Interests."""
    if not faculty:
        return
    table = doc.add_table(rows=1 + len(faculty), cols=3)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header
    hdr = table.rows[0]
    for cell, label in zip(hdr.cells, ["Name", "Designation / Affiliation", "Research Interests"]):
        _set_cell_bg(cell, CLR_TABLE_HDR)
        _set_cell_padding(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(2)
        r = p.add_run(label)
        r.bold = True; r.font.size = Pt(9); r.font.color.rgb = CLR_WHITE

    for i, f in enumerate(faculty):
        row = table.rows[i + 1]
        bg  = CLR_TABLE_ALT if i % 2 == 0 else CLR_WHITE
        for cell, val in zip(row.cells, [f.get("name",""), f.get("designation",""), f.get("research","")]):
            _set_cell_bg(cell, bg)
            _set_cell_padding(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(2)
            r = p.add_run(val)
            r.font.size      = Pt(8.5)
            r.font.color.rgb = CLR_DARK_TEXT

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_curriculum_full_table(
    doc: Document,
    modules: List[str],
    details: List[str],
    topics_all: List[List[str]],
) -> None:
    """Render curriculum modules as a 3-column table: #  Module  Description + Topics."""
    if not modules:
        _add_body_text(doc, "(Curriculum details not available for this program.)")
        return

    table = doc.add_table(rows=1 + len(modules), cols=3)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Header row
    hdr = table.rows[0]
    for cell, label in zip(hdr.cells, ["#", "Module", "Description & Key Topics"]):
        _set_cell_bg(cell, CLR_TABLE_HDR)
        _set_cell_padding(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(2)
        r = p.add_run(label)
        r.bold = True; r.font.size = Pt(9); r.font.color.rgb = CLR_WHITE

    for idx, module in enumerate(modules):
        row = table.rows[idx + 1]
        bg  = CLR_TABLE_ALT if idx % 2 == 0 else CLR_WHITE

        # Number
        nc = row.cells[0]
        _set_cell_bg(nc, bg); _set_cell_padding(nc)
        nr = nc.paragraphs[0].add_run(str(idx + 1))
        nr.bold = True; nr.font.size = Pt(9); nr.font.color.rgb = CLR_ACCENT

        # Module name
        mc = row.cells[1]
        _set_cell_bg(mc, bg); _set_cell_padding(mc)
        mp = mc.paragraphs[0]
        mp.paragraph_format.space_before = Pt(2)
        mp.paragraph_format.space_after  = Pt(2)
        mr = mp.add_run(module)
        mr.bold = True; mr.font.size = Pt(9); mr.font.color.rgb = CLR_DARK_TEXT

        # Description + topics
        dc = row.cells[2]
        _set_cell_bg(dc, bg); _set_cell_padding(dc)
        dp = dc.paragraphs[0]
        dp.paragraph_format.space_before = Pt(2)
        dp.paragraph_format.space_after  = Pt(2)
        desc   = (details[idx] if idx < len(details) else "")[:350]
        topics = topics_all[idx] if idx < len(topics_all) else []
        combined = desc
        if topics:
            topic_str = "  •  ".join(t[:80] for t in topics[:8])
            combined  = (combined + "\nTopics: " + topic_str) if combined else "Topics: " + topic_str
        if len(combined) > 450:
            combined = combined[:447] + "…"
        dr = dp.add_run(combined or "—")
        dr.font.size      = Pt(8.5)
        dr.font.color.rgb = CLR_DARK_TEXT

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_fee_breakdown_table(doc: Document, fee: str, breakdown: List[str]) -> None:
    """Render fee total + itemised breakdown as a 2-column table."""
    rows_data = []
    if fee:
        rows_data.append(("Total Fee", fee))
    for line in breakdown:
        # Split "Label: Amount" into two cells
        if ": " in line:
            label, amount = line.split(": ", 1)
            rows_data.append((label.strip(), amount.strip()))
        else:
            rows_data.append(("", line))

    if not rows_data:
        return

    table = doc.add_table(rows=len(rows_data), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    for i, (label, value) in enumerate(rows_data):
        row = table.rows[i]
        bg  = CLR_TABLE_ALT if i % 2 == 0 else CLR_WHITE
        is_total = (label == "Total Fee")

        kc = row.cells[0]
        _set_cell_bg(kc, CLR_TABLE_HDR if is_total else bg)
        _set_cell_padding(kc)
        kp = kc.paragraphs[0]
        kp.paragraph_format.space_before = Pt(2)
        kp.paragraph_format.space_after  = Pt(2)
        kr = kp.add_run(label)
        kr.bold           = True
        kr.font.size      = Pt(9)
        kr.font.color.rgb = CLR_WHITE if is_total else CLR_DARK_TEXT

        vc = row.cells[1]
        _set_cell_bg(vc, CLR_TABLE_ALT if is_total else bg)
        _set_cell_padding(vc)
        vp = vc.paragraphs[0]
        vp.paragraph_format.space_before = Pt(2)
        vp.paragraph_format.space_after  = Pt(2)
        vr = vp.add_run(value)
        vr.font.size      = Pt(9)
        vr.font.color.rgb = CLR_DARK_TEXT
        if is_total:
            vr.bold = True

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_registration_steps_table(doc: Document, steps: List[dict]) -> None:
    """Render registration steps as a 2-column table: Step | Description."""
    if not steps:
        return
    table = doc.add_table(rows=1 + len(steps), cols=2)
    table.style     = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.LEFT

    hdr = table.rows[0]
    for cell, label in zip(hdr.cells, ["Step", "Description"]):
        _set_cell_bg(cell, CLR_TABLE_HDR)
        _set_cell_padding(cell)
        p = cell.paragraphs[0]
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(2)
        r = p.add_run(label)
        r.bold = True; r.font.size = Pt(9); r.font.color.rgb = CLR_WHITE

    for i, step in enumerate(steps):
        row = table.rows[i + 1]
        bg  = CLR_TABLE_ALT if i % 2 == 0 else CLR_WHITE
        for cell, val in zip(row.cells, [step.get("step",""), step.get("description","")]):
            _set_cell_bg(cell, bg); _set_cell_padding(cell)
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after  = Pt(2)
            r = p.add_run(val[:300])
            r.font.size      = Pt(9)
            r.font.color.rgb = CLR_DARK_TEXT
            if cell == row.cells[0]:
                r.bold = True

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def _add_faq_section(doc: Document, faqs: List[dict], max_faqs: int = 10) -> None:
    """Render FAQ as indented Q/A paragraphs."""
    for faq in faqs[:max_faqs]:
        q = faq.get("question", "").strip()
        a = faq.get("answer", "").strip()
        if not q:
            continue
        # Question
        q_para = doc.add_paragraph()
        q_para.paragraph_format.space_before = Pt(5)
        q_para.paragraph_format.space_after  = Pt(1)
        q_para.paragraph_format.left_indent  = Cm(0.3)
        qr = q_para.add_run(f"Q: {q}")
        qr.bold           = True
        qr.font.size      = Pt(9.5)
        qr.font.color.rgb = CLR_ACCENT
        # Answer
        if a:
            a_para = doc.add_paragraph()
            a_para.paragraph_format.space_before = Pt(1)
            a_para.paragraph_format.space_after  = Pt(4)
            a_para.paragraph_format.left_indent  = Cm(0.6)
            ar = a_para.add_run(a[:600])
            ar.font.size      = Pt(9)
            ar.font.color.rgb = CLR_DARK_TEXT


def _add_program_section(doc: Document, pd: ProgramData, section_num: int) -> None:
    """Write a complete, richly formatted section for one program."""

    # ── H1: Program name ───────────────────────────────────────────────────────
    display_name = pd.program_name or pd.title or pd.url
    if len(display_name) > 130:
        display_name = display_name[:127] + "…"
    _add_heading(doc, f"{section_num}. {display_name}", level=1, bookmark_id=section_num)

    # ── Quick-facts table ──────────────────────────────────────────────────────
    _add_quick_facts_table(doc, pd)

    # ── Description / Overview ─────────────────────────────────────────────────
    if pd.description:
        _add_heading(doc, "Program Overview", level=2)
        _add_body_text(doc, pd.description, shading=CLR_INTENT_BG)

    # ── Program Highlights ─────────────────────────────────────────────────────
    if pd.highlights:
        _add_heading(doc, "Program Highlights", level=2)
        _add_bullet_list(doc, pd.highlights)

    # ── Faculty ────────────────────────────────────────────────────────────────
    if pd.faculty:
        _add_heading(doc, "Faculty", level=2)
        _add_faculty_table(doc, pd.faculty)

    # ── Curriculum / Modules ───────────────────────────────────────────────────
    if pd.curriculum:
        _add_heading(doc, "Curriculum / Modules", level=2)
        _add_curriculum_full_table(doc, pd.curriculum, pd.curriculum_detail, pd.curriculum_topics)

    # ── Hands-On Projects ─────────────────────────────────────────────────────
    if pd.projects:
        _add_heading(doc, "Hands-On Learning through Projects", level=2)
        _add_bullet_list(doc, pd.projects)

    # ── Learning Outcomes ──────────────────────────────────────────────────────
    if pd.learning_outcomes:
        _add_heading(doc, "Learning Outcomes", level=2)
        _add_bullet_list(doc, pd.learning_outcomes)

    # ── Tools & Technologies ───────────────────────────────────────────────────
    if pd.tools_skills:
        _add_heading(doc, "Tools & Technologies", level=2)
        tools_para = doc.add_paragraph()
        tools_para.paragraph_format.space_before = Pt(2)
        tools_para.paragraph_format.space_after  = Pt(6)
        tr = tools_para.add_run("  •  ".join(pd.tools_skills[:30]))
        tr.font.size      = Pt(9.5)
        tr.font.color.rgb = CLR_DARK_TEXT

    # ── Fee Structure ─────────────────────────────────────────────────────────
    if pd.fee or pd.fee_breakdown:
        _add_heading(doc, "Fee Structure", level=2)
        _add_fee_breakdown_table(doc, pd.fee, pd.fee_breakdown)

    # ── Eligibility ────────────────────────────────────────────────────────────
    if pd.eligibility:
        _add_heading(doc, "Eligibility", level=2)
        _add_body_text(doc, pd.eligibility)

    # ── Registration Process ───────────────────────────────────────────────────
    if pd.registration_steps:
        _add_heading(doc, "Registration Process", level=2)
        _add_registration_steps_table(doc, pd.registration_steps)

    # ── Batch Start Date ───────────────────────────────────────────────────────
    if pd.batch_dates:
        _add_heading(doc, "Upcoming Batches", level=2)
        _add_bullet_list(doc, pd.batch_dates)

    # ── Contact Information ────────────────────────────────────────────────────
    if pd.contact_info:
        _add_heading(doc, "Contact Information", level=2)
        _add_body_text(doc, pd.contact_info)

    # ── FAQ ───────────────────────────────────────────────────────────────────
    if pd.faq:
        _add_heading(doc, "Frequently Asked Questions", level=2)
        _add_faq_section(doc, pd.faq)

    # ── Error notice ───────────────────────────────────────────────────────────
    if pd.error:
        _add_error_notice(doc, pd.error)

    _horizontal_rule(doc)


def build_program_catalog(
    programs:    List[ProgramData],
    output_path: str,
    seed_url:    str,
    link_filter: str = "Explore Programs",
) -> str:
    """
    Build and save a rich program-catalog .docx document.

    Parameters
    ----------
    programs    : List of ProgramData objects from summariser.extract_all_as_programs()
    output_path : Full path for the output .docx file
    seed_url    : The original seed URL (for cover page)
    link_filter : The section/button filter used (shown on cover page)

    Returns
    -------
    output_path after the file has been saved.
    """
    doc = _setup_doc()
    now = datetime.utcnow()

    # ── Cover page ─────────────────────────────────────────────────────────────
    _add_program_cover(
        doc,
        seed_url       = seed_url,
        total_programs = len(programs),
        link_filter    = link_filter,
        generated_at   = now,
    )

    # ── Programs index (TOC) ───────────────────────────────────────────────────
    _add_program_toc(doc, programs)

    # ── Per-program sections ───────────────────────────────────────────────────
    for idx, pd in enumerate(programs):
        _add_program_section(doc, pd, section_num=idx + 1)

    # ── Save ───────────────────────────────────────────────────────────────────
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    doc.save(output_path)
    logger.info("Program catalog saved → %s", output_path)
    return output_path


# ── Main entry point ───────────────────────────────────────────────────────────

def build_document(
    summaries:       List[PageSummary],
    output_path:     str,
    seed_url:        str,
    max_depth:       int,
    summariser_mode: str = "local",
) -> str:
    """
    Build and save the .docx document.

    Parameters
    ----------
    summaries       : List of PageSummary objects from summariser.py
    output_path     : Full path for the output .docx file
    seed_url        : The original seed URL (for cover page)
    max_depth       : Max crawl depth (for cover page)
    summariser_mode : 'local' or 'openai' (for cover page label)

    Returns
    -------
    output_path after the file has been saved.
    """
    doc = _setup_doc()
    now = datetime.utcnow()

    success_pages = sum(1 for ps in summaries if not ps.error or ps.summary)

    # ── Cover ───────────────────────────────────────────────────────────────
    _add_cover_page(
        doc,
        seed_url        = seed_url,
        max_depth       = max_depth,
        total_pages     = len(summaries),
        success_pages   = success_pages,
        summariser_mode = summariser_mode,
        generated_at    = now,
    )

    # ── Table of Contents ───────────────────────────────────────────────────
    _add_toc(doc, summaries)

    # ── Per-page sections ───────────────────────────────────────────────────
    for idx, ps in enumerate(summaries):
        _add_page_section(doc, ps, section_num=idx + 1, bookmark_id=idx + 1)

    # ── RAG usage guidance ──────────────────────────────────────────────────
    _add_back_page(doc)

    # ── Save ────────────────────────────────────────────────────────────────
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    doc.save(output_path)
    logger.info("Document saved → %s", output_path)
    return output_path
