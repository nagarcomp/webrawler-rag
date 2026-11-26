"""convert_gl_offering.py
Reads output/rag_GLOffering.docx, applies Heading 1 style to each course heading,
and creates output/rag_GLOffering_QA.docx as a Q&A knowledge base.
"""
from __future__ import annotations
import re
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH

INPUT_PATH = "output/rag_GLOffering.docx"
OUTPUT_UPDATED = "output/rag_GLOffering_updated.docx"
OUTPUT_QA = "output/rag_GLOffering_QA.docx"

CLR_BRAND = RGBColor(0x1F, 0x39, 0x64)
CLR_ACCENT = RGBColor(0x2E, 0x74, 0xB5)
CLR_DARK = RGBColor(0x1A, 0x1A, 0x2E)
CLR_RULE = RGBColor(0xBF, 0xBF, 0xBF)


def _rgb_hex(rgb):
    return str(rgb).upper()


def _add_bottom_border(para, rgb=None):
    if rgb is None:
        rgb = CLR_RULE
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bot = OxmlElement("w:bottom")
    bot.set(qn("w:val"), "single")
    bot.set(qn("w:sz"), "6")
    bot.set(qn("w:space"), "1")
    bot.set(qn("w:color"), _rgb_hex(rgb))
    pBdr.append(bot)
    pPr.append(pBdr)


def is_course_heading(para):
    """Returns True if para is a course heading (bold, 15pt / 190500 EMUs, starts with number)."""
    txt = para.text.strip()
    if not re.match(r'^\d+\.', txt):
        return False
    for r in para.runs:
        if r.text.strip():
            return bool(r.bold) and r.font.size == Pt(15)
    return False


# ── Extract structured data per course ──────────────────────────────────────

def extract_courses(doc: Document) -> list:
    """Extract all course sections from the document."""
    body = doc.element.body
    para_map = {id(p._element): p for p in doc.paragraphs}
    table_map = {id(t._element): t for t in doc.tables}

    elements = []
    for child in body:
        tag = child.tag.split('}')[-1]
        if tag == 'p':
            p = para_map.get(id(child))
            if p:
                elements.append(('para', p))
        elif tag == 'tbl':
            t = table_map.get(id(child))
            if t:
                elements.append(('table', t))

    # Find course heading positions
    heading_positions = []
    for i, (etype, el) in enumerate(elements):
        if etype == 'para' and is_course_heading(el):
            heading_positions.append(i)

    courses = []
    for ci, start in enumerate(heading_positions):
        end = heading_positions[ci + 1] if ci + 1 < len(heading_positions) else len(elements)
        section_elements = elements[start:end]
        course = _parse_course_section(section_elements)
        courses.append(course)

    return courses


def _table_to_dict(table) -> dict:
    result = {}
    for row in table.rows:
        cells = row.cells
        if len(cells) >= 2:
            k = cells[0].text.strip()
            v = cells[1].text.strip()
            if k:
                result[k] = v
    return result


def _table_to_rows(table) -> list:
    rows = []
    for row in table.rows:
        rows.append([c.text.strip() for c in row.cells])
    return rows


def _parse_course_section(elements: list) -> dict:
    course = {
        'heading': '',
        'institution': '',
        'degree_type': '',
        'duration': '',
        'mode': '',
        'fee': '',
        'url': '',
        'overview': '',
        'highlights': [],
        'faculty': [],
        'curriculum': [],
        'projects': [],
        'outcomes': [],
        'tools': '',
        'eligibility': '',
        'registration': [],
        'batches': [],
        'contact': '',
        'faqs': [],
    }

    current_section = None

    for etype, el in elements:
        if etype == 'para':
            txt = el.text.strip()
            if not txt:
                continue

            bold, size = None, None
            for r in el.runs:
                if r.text.strip():
                    bold = r.bold
                    size = r.font.size
                    break

            # H1 course title
            if bold and size == Pt(15) and re.match(r'^\d+\.', txt):
                course['heading'] = txt
                current_section = None
                continue

            # H2 section header
            if bold and size == Pt(12):
                current_section = txt
                continue

            # FAQ Q line (bold, smaller)
            if current_section == 'Frequently Asked Questions':
                if txt.startswith('Q:'):
                    course['faqs'].append({'q': txt[2:].strip(), 'a': ''})
                elif bold and (size == Pt(9.5) or size == Pt(10)):
                    course['faqs'].append({'q': txt, 'a': ''})
                elif course['faqs']:
                    course['faqs'][-1]['a'] = (course['faqs'][-1]['a'] + ' ' + txt).strip()
                continue

            # Body text under current section
            if current_section == 'Program Overview':
                course['overview'] = (course['overview'] + ' ' + txt).strip()
            elif current_section == 'Program Highlights':
                if el.style.name == 'List Bullet' or not bold:
                    course['highlights'].append(txt)
            elif current_section == 'Hands-On Learning through Projects':
                if el.style.name == 'List Bullet' or not bold:
                    course['projects'].append(txt)
            elif current_section == 'Learning Outcomes':
                if el.style.name == 'List Bullet' or not bold:
                    course['outcomes'].append(txt)
            elif current_section == 'Tools & Technologies':
                course['tools'] = (course['tools'] + ' ' + txt).strip()
            elif current_section == 'Eligibility':
                course['eligibility'] = (course['eligibility'] + ' ' + txt).strip()
            elif current_section == 'Upcoming Batches':
                if el.style.name == 'List Bullet' or not bold:
                    course['batches'].append(txt)
            elif current_section == 'Contact Information':
                course['contact'] = (course['contact'] + ' ' + txt).strip()

        else:  # table
            rows = _table_to_rows(el)
            if not rows:
                continue
            header = rows[0]

            if header and header[0] == 'Institution / Provider':
                d = _table_to_dict(el)
                course['institution'] = d.get('Institution / Provider', '')
                course['degree_type'] = d.get('Degree / Certificate', '')
                course['duration'] = d.get('Duration', '')
                course['mode'] = d.get('Delivery Mode', '')
                if d.get('Fee'):
                    course['fee'] = d['Fee']
                course['url'] = d.get('URL', '')

            elif current_section == 'Faculty' and header and 'Name' in header[0]:
                for row in rows[1:]:
                    if row[0]:
                        course['faculty'].append({
                            'name': row[0],
                            'designation': row[1] if len(row) > 1 else '',
                            'research': row[2] if len(row) > 2 else ''
                        })

            elif current_section == 'Curriculum / Modules' and header and len(header) >= 2:
                col_offset = 1 if header[0] == '#' else 0
                for row in rows[1:]:
                    if len(row) > col_offset and row[col_offset]:
                        mod = row[col_offset]
                        desc = row[col_offset + 1] if len(row) > col_offset + 1 else ''
                        course['curriculum'].append({'module': mod, 'desc': desc})

            elif current_section == 'Fee Structure':
                d = _table_to_dict(el)
                if d.get('Total Fee'):
                    course['fee'] = d['Total Fee']

            elif current_section == 'Registration Process' and header and 'Step' in header[0]:
                for row in rows[1:]:
                    if len(row) >= 2 and row[0]:
                        course['registration'].append(f"{row[0]}: {row[1]}")

    return course


# ── Part 1: Update rag_GLOffering.docx with Heading 1 style ─────────────────

def update_headings(input_path: str, output_path: str):
    """Apply Word 'Heading 1' style to all course title paragraphs."""
    doc = Document(input_path)

    # Ensure Heading 1 style exists (it always does in a fresh docx)
    try:
        h1_style = doc.styles['Heading 1']
    except KeyError:
        from docx.enum.style import WD_STYLE_TYPE
        h1_style = doc.styles.add_style('Heading 1', WD_STYLE_TYPE.PARAGRAPH)

    count = 0
    for para in doc.paragraphs:
        if is_course_heading(para):
            para.style = h1_style
            # Reinforce visual formatting on the runs
            for run in para.runs:
                run.font.size = Pt(15)
                run.font.color.rgb = CLR_BRAND
                run.bold = True
            para.paragraph_format.space_before = Pt(14)
            para.paragraph_format.space_after = Pt(4)
            para.paragraph_format.keep_with_next = True
            _add_bottom_border(para, CLR_BRAND)
            count += 1

    doc.save(output_path)
    print(f"  {count} headings updated → {output_path}")


# ── Part 2: Build Q&A document ───────────────────────────────────────────────

def _qa_add_heading1(doc: Document, text: str):
    """Add a Heading 1 styled paragraph."""
    para = doc.add_heading(text, level=1)
    # Override colour on runs
    for run in para.runs:
        run.font.color.rgb = CLR_BRAND
    para.paragraph_format.space_before = Pt(16)
    para.paragraph_format.space_after = Pt(6)
    _add_bottom_border(para, CLR_BRAND)
    return para


def _qa_add_heading2(doc: Document, text: str):
    para = doc.add_heading(text, level=2)
    for run in para.runs:
        run.font.color.rgb = CLR_ACCENT
    return para


def _qa_add_qa(doc: Document, question: str, answer: str):
    """Add a Q&A pair."""
    q_para = doc.add_paragraph()
    q_para.paragraph_format.space_before = Pt(5)
    q_para.paragraph_format.space_after = Pt(2)
    q_para.paragraph_format.left_indent = Cm(0.3)
    qr = q_para.add_run(f"Q: {question}")
    qr.bold = True
    qr.font.size = Pt(10.5)
    qr.font.color.rgb = CLR_ACCENT

    ans = answer.strip() if answer else ''
    if ans:
        a_para = doc.add_paragraph()
        a_para.paragraph_format.space_before = Pt(1)
        a_para.paragraph_format.space_after = Pt(6)
        a_para.paragraph_format.left_indent = Cm(0.6)
        ar = a_para.add_run(f"A: {ans}")
        ar.font.size = Pt(10)
        ar.font.color.rgb = CLR_DARK


def _list_to_text(items: list) -> str:
    return '; '.join(str(x) for x in items if str(x).strip()) if items else ''


def _curriculum_to_text(curriculum: list) -> str:
    if not curriculum:
        return ''
    parts = []
    for i, m in enumerate(curriculum):
        s = f"{i + 1}. {m['module']}"
        if m.get('desc') and m['desc'].strip():
            s += f" – {m['desc'][:300]}"
        parts.append(s)
    return ' | '.join(parts)


def _faculty_to_text(faculty: list) -> str:
    if not faculty:
        return ''
    parts = []
    for f in faculty:
        s = f['name']
        if f.get('designation'):
            s += f" ({f['designation']})"
        parts.append(s)
    return ', '.join(parts)


def _add_separator(doc: Document):
    sep = doc.add_paragraph()
    sep.paragraph_format.space_before = Pt(4)
    sep.paragraph_format.space_after = Pt(12)
    _add_bottom_border(sep, CLR_RULE)


def build_qa_document(courses: list, output_path: str):
    """Create the full Q&A DOCX."""
    doc = Document()

    # Page margins
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    # Normal style
    normal = doc.styles['Normal']
    normal.font.name = 'Calibri'
    normal.font.size = Pt(10.5)

    # Title page
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(60)
    title_p.paragraph_format.space_after = Pt(10)
    tr = title_p.add_run("Great Learning – Course Catalog")
    tr.bold = True
    tr.font.size = Pt(28)
    tr.font.color.rgb = CLR_BRAND

    sub1 = doc.add_paragraph()
    sub1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub1.paragraph_format.space_after = Pt(2)
    sr1 = sub1.add_run("Q&A Knowledge Base for RAG Ingestion")
    sr1.font.size = Pt(16)
    sr1.font.color.rgb = CLR_ACCENT
    sr1.italic = True

    sub2 = doc.add_paragraph()
    sub2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub2.paragraph_format.space_after = Pt(20)
    sr2 = sub2.add_run(f"Total Programs: {len(courses)}")
    sr2.font.size = Pt(11)
    sr2.font.color.rgb = CLR_DARK

    _add_separator(doc)

    # Intro Q&A
    intro_pairs = [
        ("What is this document?",
         "This is a structured Question & Answer knowledge base derived from the Great Learning "
         "program catalog. It is optimised for RAG (Retrieval-Augmented Generation) ingestion, "
         "providing concise Q&A pairs about every course available on the Great Learning platform."),
        ("How many programs are covered in this document?",
         f"This document covers {len(courses)} programs across domains including AI, Machine Learning, "
         "Data Science, Business Administration, Healthcare AI, and more."),
        ("Which institutions partner with Great Learning to offer these programs?",
         "Great Learning partners with leading institutions such as IIT Bombay, McCombs School of "
         "Business at UT Austin, Johns Hopkins University, Deakin University, Walsh College, NUS "
         "Business School, London Business School, Microsoft, S. P. Jain Institute (SPJIMR), "
         "Northwestern University, and Amrita Vishwa Vidyapeetham among others."),
        ("What types of credentials can I earn through Great Learning programs?",
         "You can earn Post-Graduate Diplomas (ePGD), PG Programs, Certificate Programs, Master of "
         "Science (MS), Master of Applied AI, Doctor of Business Administration (DBA), Online BCA, "
         "MCA, BBA, MBA degrees, and Executive Certificates."),
    ]
    for q, a in intro_pairs:
        _qa_add_qa(doc, q, a)

    doc.add_page_break()

    # Per-course sections
    for course in courses:
        heading = course.get('heading', '').strip()
        if not heading:
            continue

        # Heading 1 for the course
        _qa_add_heading1(doc, heading)

        # Clean course name without leading number
        name = re.sub(r'^\d+\.\s*', '', heading).strip()

        # ── Basic Information ─────────────────────────────────────────
        if course.get('institution'):
            _qa_add_qa(doc,
                f"Which institution or provider offers the {name}?",
                course['institution'])

        if course.get('degree_type'):
            _qa_add_qa(doc,
                f"What type of degree or certificate does the {name} award?",
                course['degree_type'])

        if course.get('duration'):
            _qa_add_qa(doc,
                f"What is the duration of the {name}?",
                course['duration'])

        if course.get('mode'):
            _qa_add_qa(doc,
                f"What is the delivery mode or format of the {name}?",
                course['mode'])

        if course.get('url'):
            _qa_add_qa(doc,
                f"Where can I learn more or apply for the {name}?",
                course['url'])

        # ── Overview ──────────────────────────────────────────────────
        if course.get('overview'):
            _qa_add_qa(doc,
                f"What is the {name} about? Provide a program overview.",
                course['overview'])

        # ── Highlights ────────────────────────────────────────────────
        if course.get('highlights'):
            _qa_add_qa(doc,
                f"What are the key highlights and features of the {name}?",
                _list_to_text(course['highlights']))

        # ── Faculty ───────────────────────────────────────────────────
        if course.get('faculty'):
            _qa_add_qa(doc,
                f"Who are the faculty members or instructors for the {name}?",
                _faculty_to_text(course['faculty']))
            for f in course['faculty']:
                if f.get('research') and f['research'].strip():
                    _qa_add_qa(doc,
                        f"What are the research interests or expertise of {f['name']} who teaches in the {name}?",
                        f['research'])

        # ── Curriculum ────────────────────────────────────────────────
        if course.get('curriculum'):
            _qa_add_qa(doc,
                f"What is the curriculum or syllabus of the {name}?",
                _curriculum_to_text(course['curriculum']))
            for m in course['curriculum']:
                if m.get('desc') and m['desc'].strip():
                    _qa_add_qa(doc,
                        f"What topics are covered in the '{m['module']}' module of the {name}?",
                        m['desc'])

        # ── Projects ──────────────────────────────────────────────────
        if course.get('projects'):
            _qa_add_qa(doc,
                f"What hands-on projects or practical learning experiences are part of the {name}?",
                _list_to_text(course['projects']))

        # ── Learning Outcomes ────────────────────────────────────────
        if course.get('outcomes'):
            _qa_add_qa(doc,
                f"What skills or learning outcomes will I gain from the {name}?",
                _list_to_text(course['outcomes']))

        # ── Tools & Technologies ──────────────────────────────────────
        if course.get('tools') and course['tools'].strip():
            _qa_add_qa(doc,
                f"What tools, technologies, and programming languages are covered in the {name}?",
                course['tools'])

        # ── Fee ───────────────────────────────────────────────────────
        if course.get('fee') and course['fee'].strip():
            _qa_add_qa(doc,
                f"What is the program fee or cost for the {name}?",
                course['fee'])

        # ── Eligibility ───────────────────────────────────────────────
        if course.get('eligibility') and course['eligibility'].strip():
            _qa_add_qa(doc,
                f"What are the eligibility criteria or prerequisites to enroll in the {name}?",
                course['eligibility'])

        # ── Registration ──────────────────────────────────────────────
        if course.get('registration'):
            _qa_add_qa(doc,
                f"What is the registration or admission process for the {name}?",
                ' | '.join(course['registration']))

        # ── Upcoming Batches ──────────────────────────────────────────
        if course.get('batches'):
            _qa_add_qa(doc,
                f"When does the next batch for the {name} start?",
                _list_to_text(course['batches']))

        # ── Contact ───────────────────────────────────────────────────
        if course.get('contact') and course['contact'].strip():
            _qa_add_qa(doc,
                f"How can I contact or get more information about the {name}?",
                course['contact'])

        # ── FAQs from source document ─────────────────────────────────
        if course.get('faqs'):
            _qa_add_heading2(doc, "Frequently Asked Questions")
            for faq in course['faqs']:
                q = faq.get('q', '').strip()
                a = faq.get('a', '').strip()
                if q:
                    _qa_add_qa(doc, q, a if a else '')

        _add_separator(doc)

    doc.save(output_path)
    print(f"  Q&A document saved → {output_path}")


# ── Main ─────────────────────────────────────────────────────────────────────

if __name__ == '__main__':
    print("=" * 60)
    print("GL Offering Converter")
    print("=" * 60)

    print("\nStep 1: Extracting course data from source document...")
    source_doc = Document(INPUT_PATH)
    courses = extract_courses(source_doc)
    print(f"  Found {len(courses)} courses:")
    for i, c in enumerate(courses):
        h = c.get('heading', '(no heading)')
        print(f"    [{i+1:>2}] {h[:90]}")

    print("\nStep 2: Updating course headings to 'Heading 1' style...")
    update_headings(INPUT_PATH, OUTPUT_UPDATED)

    print("\nStep 3: Building Q&A knowledge base document...")
    build_qa_document(courses, OUTPUT_QA)

    print("\n" + "=" * 60)
    print("DONE")
    print(f"  Updated DOCX : {OUTPUT_UPDATED}")
    print(f"  Q&A DOCX     : {OUTPUT_QA}")
    print("=" * 60)
