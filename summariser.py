"""
summariser.py
=============
Generates a structured summary (intent + brief content) for each crawled page.

Two modes are supported, controlled by the SUMMARISER_MODE env-var or the
``mode`` constructor argument:

  local   — Pure Python heuristics; no network calls, no API key required.
            Extracts the first N meaningful sentences + top keywords.

  openai  — Calls OpenAI Chat Completions (gpt-4o-mini by default) to produce
            a concise intent + summary paragraph.  Requires OPENAI_API_KEY.

Both modes return a ``PageSummary`` dataclass with identical fields so the
document writer is mode-agnostic.

License-safe dependencies
--------------------------
- openai >= 1.0  (MIT)   — optional; only used in ``openai`` mode
"""

from __future__ import annotations

import json as _json
import logging
import os
import re
import textwrap
from dataclasses import dataclass, field
from typing import List, Optional

from bs4 import BeautifulSoup

logger = logging.getLogger(__name__)

# ── Data model ─────────────────────────────────────────────────────────────────

@dataclass
class PageSummary:
    """Processed summary for a single page — fed directly to the doc writer."""

    url:         str
    depth:       int
    title:       str
    intent:      str          # one-line purpose of the page
    summary:     str          # concise content description (2–5 sentences)
    word_count:  int          = 0
    error:       Optional[str] = None


# ── Program page data model ────────────────────────────────────────────────────

@dataclass
class ProgramData:
    """Rich structured data extracted from a single program/course page."""

    url:                str
    title:              str            = ""
    program_name:       str            = ""
    institution:        str            = ""
    degree_type:        str            = ""
    duration:           str            = ""
    mode:               str            = ""
    fee:                str            = ""   # total fee string
    fee_breakdown:      List[str]      = field(default_factory=list)  # itemised fee lines
    description:        str            = ""
    highlights:         List[str]      = field(default_factory=list)
    curriculum:         List[str]      = field(default_factory=list)  # module names (JSON-LD)
    curriculum_detail:  List[str]      = field(default_factory=list)  # module descriptions
    curriculum_topics:  List[List[str]]= field(default_factory=list)  # topics per module
    projects:           List[str]      = field(default_factory=list)
    learning_outcomes:  List[str]      = field(default_factory=list)
    eligibility:        str            = ""
    tools_skills:       List[str]      = field(default_factory=list)
    faculty:            List[dict]     = field(default_factory=list)  # {name, designation, research}
    registration_steps: List[dict]     = field(default_factory=list)  # {step, description}
    batch_dates:        List[str]      = field(default_factory=list)
    contact_info:       str            = ""
    faq:                List[dict]     = field(default_factory=list)  # {question, answer}
    error:              Optional[str]  = None


# ── Program data extractor ─────────────────────────────────────────────────────

def _first_text_after_heading(soup: BeautifulSoup, heading_text: str, max_chars: int = 600) -> str:
    """Find heading containing heading_text, return text of following siblings."""
    for h in soup.find_all(["h1", "h2", "h3", "h4"]):
        if heading_text.lower() in h.get_text(strip=True).lower():
            parts: List[str] = []
            for sib in h.find_next_siblings():
                if sib.name in ("h1", "h2", "h3", "h4"):
                    break
                t = sib.get_text(separator=" ", strip=True)
                if t:
                    parts.append(t)
                if sum(len(p) for p in parts) > max_chars:
                    break
            if parts:
                return " ".join(parts)[:max_chars]
    return ""


def _bullet_items_after_heading(soup: BeautifulSoup, heading_text: str, max_items: int = 20) -> List[str]:
    """Find a heading and return bullet/list items in the following sibling block."""
    for h in soup.find_all(["h1", "h2", "h3", "h4"]):
        if heading_text.lower() in h.get_text(strip=True).lower():
            for sib in h.find_next_siblings():
                if sib.name in ("h1", "h2", "h3", "h4"):
                    break
                if sib.name in ("ul", "ol"):
                    items = [li.get_text(separator=" ", strip=True) for li in sib.find_all("li")]
                    return [i for i in items if i][:max_items]
                # sometimes items are in div > p or plain text lines
                items = [p.get_text(strip=True) for p in sib.find_all(["p", "li"])]
                items = [i for i in items if len(i) > 5]
                if items:
                    return items[:max_items]
    return []


def _extract_jsonld_course(raw_html: str) -> dict:
    """Return the first schema.org/Course JSON-LD block as a dict, or {}."""
    try:
        soup = BeautifulSoup(raw_html, "lxml")
        for script in soup.find_all("script", type="application/ld+json"):
            try:
                data = _json.loads(script.string or "")
                if isinstance(data, dict) and data.get("@type") == "Course":
                    return data
            except Exception:
                continue
    except Exception:
        pass
    return {}


def _extract_jsonld_curriculum(raw_html: str) -> List[str]:
    """Return module names from schema.org/ItemList (curriculum list) JSON-LD."""
    modules: List[str] = []
    try:
        soup = BeautifulSoup(raw_html, "lxml")
        for script in soup.find_all("script", type="application/ld+json"):
            try:
                data = _json.loads(script.string or "")
                if isinstance(data, dict) and data.get("@type") == "ItemList":
                    for item in data.get("itemListElement", []):
                        course = item.get("item", {})
                        name = course.get("name", "").strip()
                        if name:
                            modules.append(name)
            except Exception:
                continue
    except Exception:
        pass
    return modules


def _has_class(tag, cls_name: str) -> bool:
    """Exact CSS class membership check — avoids substring false-matches."""
    return cls_name in (tag.get("class") or [])


def _find_all_by_class(soup: BeautifulSoup, tag_name, cls_name: str):
    """Find all tags that have cls_name as an exact class (not substring)."""
    return soup.find_all(tag_name, class_=lambda c: c and cls_name in c if c else False)


def _find_by_class(soup: BeautifulSoup, tag_name, cls_name: str):
    """Find first tag that has cls_name as an exact class."""
    return soup.find(tag_name, class_=lambda c: c and cls_name in c if c else False)


def _extract_faculty(soup: BeautifulSoup) -> List[dict]:
    """
    Extract faculty from .faculty-card divs.
    Each card has: h3.faculty-name, p.faculty-qualification, div.faculty-card__body > p (research).
    """
    faculty: List[dict] = []

    # Exact class match: 'faculty-card' in class list (not substring of class names)
    faculty_cards = _find_all_by_class(soup, "div", "faculty-card")
    for fc in faculty_cards:
        name_tag = _find_by_class(fc, "h3", "faculty-name") or fc.find("h3")
        name = name_tag.get_text(strip=True) if name_tag else ""

        qual_tag = _find_by_class(fc, "p", "faculty-qualification")
        designation = qual_tag.get_text(separator=" ", strip=True) if qual_tag else ""

        research = ""
        body_div = _find_by_class(fc, "div", "faculty-card__body")
        if body_div:
            p = body_div.find("p")
            if p:
                research = p.get_text(separator=" ", strip=True)

        if name:
            faculty.append({"name": name, "designation": designation, "research": research})

    # Deduplicate by name (slider/carousel repeats same cards)
    seen_names: set = set()
    faculty = [f for f in faculty if f["name"] not in seen_names and not seen_names.add(f["name"])]  # type: ignore[func-returns-value]

    if faculty:
        return faculty

    # Fallback: h3 cards inside section.faculty-section
    fac_section = soup.find("section", class_=lambda c: c and "faculty-section" in c if c else False)
    if fac_section:
        for h3 in fac_section.find_all("h3"):
            name = h3.get_text(strip=True)
            designation, research = "", ""
            for sib in h3.find_next_siblings()[:4]:
                if sib.name == "h3":
                    break
                t = sib.get_text(separator=" ", strip=True)
                if "research" in t.lower() or "interest" in t.lower():
                    research = t
                elif t and not designation:
                    designation = t
            if name:
                faculty.append({"name": name, "designation": designation, "research": research})
    return faculty


def _extract_curriculum_accordion(soup: BeautifulSoup) -> tuple:
    """
    Extract curriculum modules from .accordion-item accordion structure.
    Returns (module_names, module_descriptions, module_topics_list).
    Each entry in module_topics_list is a List[str] of topic strings for that module.
    """
    names: List[str] = []
    descs: List[str] = []
    topics_all: List[List[str]] = []

    # Find curriculum section by exact class membership
    curr_section = _find_by_class(soup, "section", "new-curriculum-section")
    if not curr_section:
        # Fallback: any section/div with 'curriculum' in its classes
        curr_section = soup.find(
            True,
            class_=lambda c: c and any("curriculum" in x.lower() for x in c) if c else False
        )
    if not curr_section:
        return names, descs, topics_all

    # Accordion root: class gl-accordion-new
    accordion_root = _find_by_class(curr_section, "div", "gl-accordion-new")
    if not accordion_root:
        return names, descs, topics_all

    # Each direct-child div is one module item (class varies, often 'accordion-item rounded')
    children = [ch for ch in accordion_root.children
                if hasattr(ch, "name") and ch.name == "div"]

    for item in children:
        # Module name: p.accordion-head__title inside div.accordion-head
        head = _find_by_class(item, "div", "accordion-head")
        name_p = None
        if head:
            name_p = (_find_by_class(head, "p", "accordion-head__title")
                      or head.find("p"))
        module_name = name_p.get_text(strip=True) if name_p else ""
        if not module_name:
            continue

        # Module body: div.accordion-body > div.accordion-content
        body = _find_by_class(item, "div", "accordion-body")
        if not body:
            body = _find_by_class(item, "div", "accordion-content")

        desc = ""
        topics: List[str] = []

        if body:
            in_topics = False
            for p in body.find_all("p"):
                t = p.get_text(separator=" ", strip=True)
                t = " ".join(t.split())
                if not t:
                    continue
                if "topics covered" in t.lower():
                    in_topics = True
                    continue
                if in_topics:
                    for chunk in t.split(","):
                        clean = " ".join(chunk.split())
                        if clean and len(clean) > 3:
                            topics.append(clean)
                elif not desc and len(t) > 30:
                    desc = t[:500]

            # Also check for <ul><li> topics
            if not topics:
                ul = body.find("ul")
                if ul:
                    topics = [li.get_text(separator=" ", strip=True)
                              for li in ul.find_all("li")
                              if li.get_text(strip=True)]

        names.append(module_name)
        descs.append(desc)
        topics_all.append(topics)

    return names, descs, topics_all


def _extract_projects(soup: BeautifulSoup) -> List[str]:
    """
    Extract hands-on project names from the 'Hands-On Learning through Projects' section.
    Project names live as li or p elements inside the section body.
    """
    projects: List[str] = []
    for h in soup.find_all("h2"):
        if "hands-on" in h.get_text(strip=True).lower():
            node = h
            for _ in range(10):
                node = node.parent
                if node is None:
                    break
                cls = node.get("class") or []
                if "section-layout" in cls or "section-color" in cls or (
                        "section" in cls and "gl-grid" in cls):
                    sec_body = _find_by_class(node, "div", "section-body")
                    target = sec_body or node
                    for li in target.find_all("li"):
                        t = li.get_text(separator=" ", strip=True)
                        if 5 < len(t) < 200:
                            projects.append(t)
                    if not projects:
                        for p in target.find_all("p"):
                            t = p.get_text(strip=True)
                            if 10 < len(t) < 150:
                                projects.append(t)
                    break
            break

    seen: set = set()
    result: List[str] = []
    for p in projects:
        if p not in seen:
            seen.add(p)
            result.append(p)
    return result[:15]

def _extract_fee_breakdown(soup: BeautifulSoup) -> tuple:
    """
    Extract fee using exact class selectors:
    - p.prog-fee  → total fee line  (e.g. 'Total fee: ₹ 6,00,000 + GST')
    - div.fees-num → each instalment row
    Returns (total_fee_string, [breakdown_line, ...]).
    """
    # Total fee: p.prog-fee
    total_fee = ""
    prog_fee_p = _find_by_class(soup, "p", "prog-fee")
    if prog_fee_p:
        total_fee = prog_fee_p.get_text(separator=" ", strip=True)

    # Breakdown: each div.fees-num
    breakdown: List[str] = []
    fee_rows = _find_all_by_class(soup, "div", "fees-num")
    for row in fee_rows:
        text = row.get_text(separator="\n", strip=True)
        lines = [l.strip() for l in text.splitlines() if l.strip()]
        # Skip noise lines
        clean = [l for l in lines
                 if not l.lower().startswith("*")
                 and "apply now" not in l.lower()
                 and "simultaneously" not in l.lower()]
        if clean:
            combined = "  ".join(clean)
            breakdown.append(combined)

    # Fallback: program-fee__details div if above failed
    if not total_fee and not breakdown:
        fee_div = _find_by_class(soup, "div", "program-fee__details")
        if fee_div:
            raw = fee_div.get_text(separator="\n", strip=True)
            for line in raw.splitlines():
                line = line.strip()
                if not line or line.lower().startswith("*") or "apply now" in line.lower():
                    continue
                if "total fee" in line.lower() and "₹" in line:
                    total_fee = line
                elif "₹" in line:
                    breakdown.append(line)

    return total_fee, breakdown


def _extract_registration_steps(soup: BeautifulSoup) -> List[dict]:
    """
    Extract registration steps using h3.process-card__title + p.process-card__subtitle.
    """
    steps: List[dict] = []
    titles    = _find_all_by_class(soup, "h3", "process-card__title")
    subtitles = _find_all_by_class(soup, "p",  "process-card__subtitle")
    for i, title_tag in enumerate(titles):
        step_title = title_tag.get_text(strip=True)
        step_desc  = subtitles[i].get_text(separator=" ", strip=True) if i < len(subtitles) else ""
        if step_title:
            steps.append({"step": step_title, "description": step_desc})
    return steps


def _extract_batch_dates(soup: BeautifulSoup) -> List[str]:
    """
    Extract batch start dates from h3.bactches-card__date (typo is intentional — it's in the site CSS).
    Also picks up an optional status line from p.bactches-card__status.
    """
    dates: List[str] = []
    date_tags   = _find_all_by_class(soup, "h3", "bactches-card__date")
    status_tags = _find_all_by_class(soup, "p",  "bactches-card__status")
    for i, dtag in enumerate(date_tags):
        date_str = dtag.get_text(separator=" ", strip=True)
        if i < len(status_tags):
            status = status_tags[i].get_text(strip=True)
            if status:
                date_str = f"{date_str}  ({status})"
        if date_str:
            dates.append(date_str)
    return dates


def _extract_contact_info(soup: BeautifulSoup) -> str:
    """
    Extract contact info from div.guidance-section.
    Returns phone numbers and email addresses as a readable string.
    """
    guidance = _find_by_class(soup, "div", "guidance-section")
    if not guidance:
        return ""
    parts: List[str] = []
    for chunk in guidance.get_text(separator=" | ", strip=True).split("|"):
        chunk = chunk.strip()
        if re.search(r"[\d\-\+]{7,}|@", chunk):
            if 3 < len(chunk) < 100:
                parts.append(chunk)
    return "  |  ".join(parts)[:300]


def _extract_faq(soup: BeautifulSoup, max_items: int = 10) -> List[dict]:
    """
    Extract FAQ Q&A pairs from the 'Frequently asked questions' section.
    The FAQ uses h3 (question) + following <p> tags (answer).
    Category headings (e.g. 'ePGD Details', 'Faculty, Curriculum') are skipped.
    """
    faqs: List[dict] = []

    # Find FAQ section by heading text
    faq_heading = None
    for h in soup.find_all("h2"):
        if "frequently" in h.get_text(strip=True).lower():
            faq_heading = h
            break

    if not faq_heading:
        return faqs

    # Walk up to the section container
    faq_section = None
    node = faq_heading
    for _ in range(8):
        node = node.parent
        if node is None:
            break
        cls = node.get("class") or []
        if "section" in cls and "section-head" not in cls:
            faq_section = node
            break

    if not faq_section:
        return faqs

    # FAQ items: accordion items OR h3+p pairs
    # Try accordion-item first
    acc_items = _find_all_by_class(faq_section, "div", "accordion-item")
    if acc_items:
        for item in acc_items[:max_items * 3]:  # allow extra for category headers
            head = _find_by_class(item, "div", "accordion-head")
            body = _find_by_class(item, "div", "accordion-body")
            q = head.get_text(separator=" ", strip=True) if head else ""
            a = body.get_text(separator=" ", strip=True) if body else ""
            # Skip pure category headings (no "?")
            if q and "?" in q:
                faqs.append({"question": q, "answer": a[:600]})
            if len(faqs) >= max_items:
                break
    else:
        # Fallback: h3 = question, following <p> = answer
        # Skip h3s that are category headers (no "?")
        for h3 in faq_section.find_all("h3"):
            q = h3.get_text(strip=True)
            if not q or "?" not in q:
                continue
            answer_parts: List[str] = []
            for sib in h3.find_next_siblings():
                if sib.name == "h3":
                    break
                t = sib.get_text(separator=" ", strip=True)
                if t:
                    answer_parts.append(t)
                if sum(len(x) for x in answer_parts) > 600:
                    break
            faqs.append({"question": q, "answer": " ".join(answer_parts)[:600]})
            if len(faqs) >= max_items:
                break

    return faqs


def extract_program_data(url: str, title: str, raw_html: str, plain_text: str) -> ProgramData:
    """
    Extract all structured data from a program/course page.

    Priority order for each field:
      1. JSON-LD schema.org/Course  — most reliable, clean
      2. CSS-class targeted extractors  — precise DOM selectors
      3. Heading-based heuristics  — fallback for other sites
    """
    pd = ProgramData(url=url, title=title)

    if not raw_html:
        pd.error = "No HTML available"
        return pd

    # Parse once with ALL tags intact for JSON-LD scripts
    full_soup = BeautifulSoup(raw_html, "lxml")

    # ── 1. JSON-LD Course block ────────────────────────────────────────────────
    course_ld = _extract_jsonld_course(raw_html)
    if course_ld:
        pd.program_name = course_ld.get("name", "").strip()
        pd.description  = course_ld.get("description", "").strip()
        providers = course_ld.get("provider", [])
        if isinstance(providers, dict):
            providers = [providers]
        pd.institution = ", ".join(p.get("name", "") for p in providers if p.get("name"))
        instance = course_ld.get("hasCourseInstance", {})
        if isinstance(instance, list):
            instance = instance[0] if instance else {}
        pd.mode = instance.get("courseMode", "")
        workload = instance.get("courseWorkload", "")
        if workload:
            m = re.match(r"P(\d+)([YMW])", workload)
            if m:
                n, unit = m.group(1), m.group(2)
                _unit_map = {"Y": "year(s)", "M": "month(s)", "W": "week(s)"}
                pd.duration = f"{n} {_unit_map.get(unit, unit)}"
        offers   = course_ld.get("offers", {})
        fee_desc = offers.get("description", "")
        price    = offers.get("price")
        curr_sym = offers.get("priceCurrency", "")
        if fee_desc:
            pd.fee = fee_desc.strip()
        elif price is not None:
            pd.fee = f"{curr_sym} {price:,.0f}".strip() if isinstance(price, (int, float)) else str(price)

    # ── 2. JSON-LD curriculum (ItemList) → module names ───────────────────────
    pd.curriculum = _extract_jsonld_curriculum(raw_html)

    # Strip only rendering noise — keep nav/footer/form so fee/batch/registration sections survive
    for tag in full_soup(["script", "style", "noscript", "iframe"]):
        tag.decompose()
    soup = full_soup   # re-use cleaned soup

    # ── 3. Quick-facts fallbacks ───────────────────────────────────────────────
    if not pd.program_name:
        h2 = soup.find("h2", class_=lambda c: c and "section-title" in " ".join(c) if c else False)
        if not h2:
            h2 = soup.find("h2")
        pd.program_name = h2.get_text(strip=True) if h2 else title

    if not pd.institution:
        h1 = soup.find("h1")
        pd.institution = h1.get_text(strip=True) if h1 else ""

    if not pd.duration:
        m = re.search(r"(\d+\s*(?:month|year|week)s?)", plain_text, re.IGNORECASE)
        pd.duration = m.group(1).strip() if m else ""

    if not pd.mode:
        for kw in ["Online", "Blended", "On-campus", "Hybrid"]:
            if kw.lower() in plain_text.lower():
                pd.mode = kw
                break

    # ── 4. Description / Overview ─────────────────────────────────────────────
    if not pd.description:
        sec_desc = soup.find("p", class_=lambda c: c and "section-sectitle" in " ".join(c) if c else False)
        if sec_desc:
            pd.description = sec_desc.get_text(separator=" ", strip=True)
        if not pd.description:
            pd.description = (
                _first_text_after_heading(soup, "overview") or
                _first_text_after_heading(soup, "about") or
                plain_text[:600].strip()
            )

    # ── 5. Highlights ─────────────────────────────────────────────────────────
    _raw_hl = (
        _bullet_items_after_heading(soup, "highlight") or
        _bullet_items_after_heading(soup, "benefit")
    )
    _seen_hl: set = set()
    pd.highlights = [h for h in _raw_hl if h not in _seen_hl and not _seen_hl.add(h)]  # type: ignore[func-returns-value]

    # ── 6. Faculty ────────────────────────────────────────────────────────────
    pd.faculty = _extract_faculty(soup)

    # ── 7. Curriculum accordion (names + descriptions + topics per module) ────
    acc_names, acc_descs, acc_topics = _extract_curriculum_accordion(soup)
    if acc_names:
        # Prefer accordion names over JSON-LD if accordion found
        pd.curriculum        = acc_names
        pd.curriculum_detail = acc_descs
        pd.curriculum_topics = acc_topics
    else:
        # Fallback: heuristic heading-based extraction
        if not pd.curriculum:
            pd.curriculum = (
                _bullet_items_after_heading(soup, "curriculum") or
                _bullet_items_after_heading(soup, "syllabus") or
                _bullet_items_after_heading(soup, "modules")
            )
        # Build detail from headings for each module
        pd.curriculum_detail = [
            _first_text_after_heading(soup, mod, max_chars=300)
            for mod in pd.curriculum[:10]
        ]
        pd.curriculum_topics = [[] for _ in pd.curriculum]

    # ── 8. Hands-on Projects ──────────────────────────────────────────────────
    pd.projects = _extract_projects(soup)

    # ── 9. Learning Outcomes ──────────────────────────────────────────────────
    # CSS class first: li.career-support__item
    lo_items = _find_all_by_class(soup, "li", "career-support__item")
    if lo_items:
        pd.learning_outcomes = [li.get_text(separator=" ", strip=True)
                                 for li in lo_items if li.get_text(strip=True)]
    else:
        pd.learning_outcomes = (
            _bullet_items_after_heading(soup, "learning outcome") or
            _bullet_items_after_heading(soup, "you will learn") or
            _bullet_items_after_heading(soup, "what you will") or
            _bullet_items_after_heading(soup, "skills you")
        )

    # ── 10. Tools & Skills ────────────────────────────────────────────────────
    # Walk to 'Languages and Tools' section body and collect li items (deduplicated)
    tools: List[str] = []
    for h in soup.find_all("h2"):
        if "languages and tools" in h.get_text(strip=True).lower() or \
           "tools covered" in h.get_text(strip=True).lower():
            node = h
            for _ in range(8):
                node = node.parent
                if node is None:
                    break
                cls = node.get("class") or []
                if "section" in cls and "section-head" not in cls:
                    sec_body = _find_by_class(node, "div", "section-body") or node
                    seen_tools: set = set()
                    for li in sec_body.find_all("li"):
                        t = li.get_text(strip=True)
                        # Tools are short names (Python, SQL, Docker…)
                        if 1 < len(t) < 60 and t not in seen_tools:
                            seen_tools.add(t)
                            tools.append(t)
                    break
            break
    pd.tools_skills = tools or (
        _bullet_items_after_heading(soup, "tools") or
        _bullet_items_after_heading(soup, "skills")
    )

    # ── 11. Fee breakdown from DOM ────────────────────────────────────────────
    total_fee_dom, fee_lines = _extract_fee_breakdown(soup)
    if total_fee_dom and not pd.fee:
        pd.fee = total_fee_dom
    if fee_lines:
        pd.fee_breakdown = fee_lines
    # Fee heuristic fallback
    if not pd.fee:
        mf = re.search(
            r"(?:total\s+fee|fee(?:\s+structure)?)[^\d₹$€£]*([₹$€£]?\s*[\d,]+(?:\.\d+)?)",
            plain_text, re.IGNORECASE,
        )
        if mf:
            pd.fee = mf.group(0)[:120].strip()

    # ── 12. Eligibility ───────────────────────────────────────────────────────
    # CSS class first
    elig_items = soup.find_all(
        class_=lambda c: c and "course-eligibility_list--point" in " ".join(c) if c else False
    )
    if elig_items:
        pd.eligibility = "  •  ".join(
            li.get_text(separator=" ", strip=True) for li in elig_items if li.get_text(strip=True)
        )
    if not pd.eligibility:
        pd.eligibility = (
            _first_text_after_heading(soup, "eligibility", max_chars=600) or
            _first_text_after_heading(soup, "who can apply", max_chars=600)
        )

    # ── 13. Registration Steps ────────────────────────────────────────────────
    pd.registration_steps = _extract_registration_steps(soup)

    # ── 14. Batch Dates ───────────────────────────────────────────────────────
    pd.batch_dates = _extract_batch_dates(soup)

    # ── 15. Contact Information ───────────────────────────────────────────────
    pd.contact_info = _extract_contact_info(soup)

    # ── 16. FAQ ───────────────────────────────────────────────────────────────
    pd.faq = _extract_faq(soup, max_items=10)

    return pd


# ── Local heuristic summariser ─────────────────────────────────────────────────

_SENTENCE_SPLIT  = re.compile(r"(?<=[.!?])\s+")
_STOPWORDS: set[str] = {
    "a", "an", "the", "and", "or", "but", "in", "on", "at", "to", "for",
    "of", "with", "by", "from", "is", "are", "was", "were", "be", "been",
    "being", "have", "has", "had", "do", "does", "did", "will", "would",
    "could", "should", "may", "might", "shall", "can", "it", "its",
    "this", "that", "these", "those", "i", "we", "you", "he", "she", "they",
    "as", "if", "so", "not", "no", "nor", "yet", "both", "either", "also",
    "just", "than", "then", "when", "where", "which", "who", "whom",
    "how", "what", "about", "into", "through", "during", "before",
    "after", "above", "below", "between", "each", "more", "most",
    "other", "some", "such", "own", "same", "than", "too", "very",
    "s", "t", "re", "ve", "ll", "d", "m",
}

_MAX_SUMMARY_SENTENCES = 5
_MAX_INTENT_WORDS      = 15
_MAX_KEYWORDS          = 10


def _top_keywords(text: str, n: int = _MAX_KEYWORDS) -> List[str]:
    """Return the *n* most frequent non-stopword tokens (lowercase, alpha-only)."""
    words = re.findall(r"[a-z]{3,}", text.lower())
    freq: dict[str, int] = {}
    for w in words:
        if w not in _STOPWORDS:
            freq[w] = freq.get(w, 0) + 1
    return [w for w, _ in sorted(freq.items(), key=lambda kv: -kv[1])[:n]]


def _heuristic_intent(title: str, meta_desc: str, plain_text: str) -> str:
    """Produce a one-line intent from title + meta description + first sentence."""
    if meta_desc and len(meta_desc) > 20:
        # Truncate meta_desc to a clean sentence
        first_sent = _SENTENCE_SPLIT.split(meta_desc)[0]
        return first_sent[:200].strip()

    if title:
        base = re.sub(r"\s*[|\-–—]\s*.*$", "", title).strip()
        if len(base) > 10:
            return f"Page covering: {base}"

    sentences = _SENTENCE_SPLIT.split(plain_text.strip())
    for s in sentences[:3]:
        if len(s.split()) >= 5:
            return s[:200].strip()

    return "General information page"


def _heuristic_summary(plain_text: str, word_limit: int = 120) -> str:
    """
    Extract the most informative sentences (up to *word_limit* words).
    Prefer earlier sentences which tend to be topic sentences.
    """
    sentences = [s.strip() for s in _SENTENCE_SPLIT.split(plain_text) if len(s.split()) >= 5]
    result_sentences: List[str] = []
    total_words = 0

    for sent in sentences[:30]:            # consider first 30 sentences at most
        wc = len(sent.split())
        if total_words + wc > word_limit:
            break
        result_sentences.append(sent)
        total_words += wc
        if len(result_sentences) >= _MAX_SUMMARY_SENTENCES:
            break

    if not result_sentences:
        return plain_text[:500].strip() + ("…" if len(plain_text) > 500 else "")

    return " ".join(result_sentences)


def summarise_local(
    url:        str,
    depth:      int,
    title:      str,
    plain_text: str,
    meta_desc:  str,
) -> PageSummary:
    """Pure-heuristic summariser — no API calls."""
    intent  = _heuristic_intent(title, meta_desc, plain_text)
    summary = _heuristic_summary(plain_text)
    return PageSummary(
        url        = url,
        depth      = depth,
        title      = title,
        intent     = intent,
        summary    = summary,
        word_count = len(plain_text.split()),
    )


# ── OpenAI-backed summariser ───────────────────────────────────────────────────

_OPENAI_MODEL           = os.getenv("SUMMARISER_OPENAI_MODEL", "gpt-4o-mini")
_OPENAI_MAX_TOKENS      = 300
_OPENAI_TEXT_CHAR_LIMIT = 6000   # truncate plain_text before sending to API

_SYSTEM_PROMPT = textwrap.dedent("""\
    You are a precise content analyst that helps build RAG training data.
    For every web page you receive, produce a JSON object with exactly two keys:
      "intent"  — one sentence (≤ 20 words) describing the page's purpose.
      "summary" — 2–4 sentences summarising the key information on the page.
    Respond ONLY with the raw JSON. No markdown fences, no explanation.
""")

_USER_TEMPLATE = textwrap.dedent("""\
    URL: {url}
    Title: {title}
    Meta description: {meta_desc}

    Page text (truncated):
    {text}
""")


def summarise_openai(
    url:        str,
    depth:      int,
    title:      str,
    plain_text: str,
    meta_desc:  str,
    client=None,     # openai.OpenAI instance, injected by Summariser
) -> PageSummary:
    """OpenAI-backed summariser — requires a configured openai.OpenAI client."""
    import json as _json

    truncated_text = plain_text[:_OPENAI_TEXT_CHAR_LIMIT]
    user_msg = _USER_TEMPLATE.format(
        url       = url,
        title     = title,
        meta_desc = meta_desc or "(none)",
        text      = truncated_text,
    )

    try:
        response = client.chat.completions.create(
            model       = _OPENAI_MODEL,
            messages    = [
                {"role": "system", "content": _SYSTEM_PROMPT},
                {"role": "user",   "content": user_msg},
            ],
            max_tokens  = _OPENAI_MAX_TOKENS,
            temperature = 0.2,
        )
        raw = response.choices[0].message.content.strip()
        data = _json.loads(raw)
        return PageSummary(
            url        = url,
            depth      = depth,
            title      = title,
            intent     = data.get("intent", "").strip(),
            summary    = data.get("summary", "").strip(),
            word_count = len(plain_text.split()),
        )
    except Exception as exc:
        logger.warning("OpenAI summarise failed for %s — falling back to local. Error: %s", url, exc)
        # graceful fallback to heuristic
        ps = summarise_local(url, depth, title, plain_text, meta_desc)
        ps.error = f"OpenAI error (used local fallback): {exc}"
        return ps


# ── Summariser orchestrator ────────────────────────────────────────────────────

class Summariser:
    """
    Orchestrates per-page summarisation.

    Parameters
    ----------
    mode : str
        ``'local'`` (default) or ``'openai'``.
    openai_api_key : str | None
        Required only when ``mode='openai'``. Falls back to ``OPENAI_API_KEY``
        environment variable.
    """

    def __init__(self, mode: str = "local", openai_api_key: Optional[str] = None):
        self.mode = mode.lower().strip()
        self._openai_client = None

        if self.mode == "openai":
            api_key = openai_api_key or os.getenv("OPENAI_API_KEY")
            if not api_key:
                raise ValueError(
                    "mode='openai' requires OPENAI_API_KEY env-var or openai_api_key argument."
                )
            try:
                import openai  # noqa: F401 — optional dependency
                self._openai_client = openai.OpenAI(api_key=api_key)
                logger.info("Summariser: OpenAI mode active (model=%s)", _OPENAI_MODEL)
            except ImportError:
                raise ImportError(
                    "openai package not found. Install it with: pip install openai"
                )

    def summarise(
        self,
        url:        str,
        depth:      int,
        title:      str,
        plain_text: str,
        meta_desc:  str = "",
    ) -> PageSummary:
        """Summarise a single page and return a PageSummary."""
        if not plain_text.strip():
            return PageSummary(
                url   = url, depth = depth, title = title,
                intent  = "Page could not be parsed (empty content).",
                summary = "",
                error   = "Empty plain_text",
            )

        if self.mode == "openai":
            return summarise_openai(
                url        = url,
                depth      = depth,
                title      = title,
                plain_text = plain_text,
                meta_desc  = meta_desc,
                client     = self._openai_client,
            )
        else:
            return summarise_local(
                url        = url,
                depth      = depth,
                title      = title,
                plain_text = plain_text,
                meta_desc  = meta_desc,
            )

    def extract_all_as_programs(self, pages) -> List["ProgramData"]:
        """
        Extract structured program data from a list of PageResult objects.
        Used when ``--mode program-catalog`` is active.
        Returns a list of ProgramData objects (one per page).
        """
        programs: List[ProgramData] = []
        for page in pages:
            if page.error and not page.raw_html:
                programs.append(ProgramData(
                    url   = page.url,
                    title = page.title or page.url,
                    error = page.error,
                ))
                continue
            pd = extract_program_data(
                url        = page.url,
                title      = page.title or page.url,
                raw_html   = page.raw_html,
                plain_text = page.plain_text,
            )
            programs.append(pd)
            logger.debug("Extracted program data: %s — %s", pd.program_name or pd.title, page.url)
        return programs

    def summarise_all(self, pages) -> List[PageSummary]:
        """
        Summarise a list of PageResult objects (from crawler.py).
        Skips pages that had crawl errors.
        """
        summaries: List[PageSummary] = []
        for page in pages:
            if page.error and not page.plain_text:
                # still record as a stub so the doc shows the failed URL
                summaries.append(PageSummary(
                    url     = page.url,
                    depth   = page.depth,
                    title   = page.title or page.url,
                    intent  = "Page could not be fetched.",
                    summary = "",
                    error   = page.error,
                ))
                continue

            ps = self.summarise(
                url        = page.url,
                depth      = page.depth,
                title      = page.title or page.url,
                plain_text = page.plain_text,
                meta_desc  = page.meta_desc,
            )
            summaries.append(ps)
            logger.debug("Summarised [depth=%d]: %s", page.depth, page.url)

        return summaries
