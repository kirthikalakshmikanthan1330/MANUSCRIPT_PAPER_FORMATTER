"""
formatter.py — Research Paper Formatter
Each publisher has a dedicated writer function.
Uses direct XML manipulation to guarantee column layout.
"""
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from templates import get_template_path

# ─────────────────────────────────────────────────
# XML / PAGE SETUP HELPERS
# ─────────────────────────────────────────────────

def remove_all_body_content(doc):
    """Remove every paragraph and table from body, keep sectPr intact."""
    body = doc.element.body
    to_remove = []
    for child in body:
        tag = child.tag.split('}')[-1] if '}' in child.tag else child.tag
        if tag in ('p', 'tbl'):
            to_remove.append(child)
    for child in to_remove:
        body.remove(child)


def set_columns(doc, num_cols, space_twips=360):
    """Set column layout directly in XML."""
    for sec in doc.sections:
        sectPr = sec._sectPr
        for old in sectPr.findall(qn('w:cols')):
            sectPr.remove(old)
        cols = OxmlElement('w:cols')
        cols.set(qn('w:num'), str(num_cols))
        if num_cols > 1:
            cols.set(qn('w:space'), str(space_twips))
            cols.set(qn('w:equalWidth'), '1')
        sectPr.append(cols)


def set_margins(doc, top, right, bottom, left):
    for sec in doc.sections:
        sec.top_margin    = Inches(top)
        sec.bottom_margin = Inches(bottom)
        sec.left_margin   = Inches(left)
        sec.right_margin  = Inches(right)


def get_style(doc, name):
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles['Normal']


# ─────────────────────────────────────────────────
# CORE PARAGRAPH BUILDER
# ─────────────────────────────────────────────────

def add_para(doc, text, style='Normal',
             font='Times New Roman', size=10,
             bold=False, italic=False,
             align=WD_ALIGN_PARAGRAPH.LEFT,
             before=0, after=4, spacing=None,
             keep_next=False):
    p   = doc.add_paragraph()
    p.style = get_style(doc, style)
    pf  = p.paragraph_format
    pf.alignment    = align
    pf.space_before = Pt(before)
    pf.space_after  = Pt(after)
    if spacing:
        pf.line_spacing = spacing
    if keep_next:
        pf.keep_with_next = True
    run = p.add_run(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.bold      = bold
    run.italic    = italic
    return p


def add_inline_para(doc, prefix, prefix_bold, prefix_italic,
                    body_text, style='Normal',
                    font='Times New Roman', size=10,
                    align=WD_ALIGN_PARAGRAPH.LEFT,
                    before=0, after=4):
    """Add a paragraph with a styled prefix run followed by body text run."""
    p   = doc.add_paragraph()
    p.style = get_style(doc, style)
    p.paragraph_format.alignment    = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after  = Pt(after)
    r1 = p.add_run(prefix)
    r1.font.name = font; r1.font.size = Pt(size)
    r1.bold = prefix_bold; r1.italic = prefix_italic
    r2 = p.add_run(body_text)
    r2.font.name = font; r2.font.size = Pt(size)
    return p


# ─────────────────────────────────────────────────
# IEEE WRITER
# ─────────────────────────────────────────────────

def write_ieee(doc, sections):
    FN = 'Times New Roman'
    set_margins(doc, top=0.75, right=0.625, bottom=1.0, left=0.625)
    set_columns(doc, 2, space_twips=360)

    for s in sections:
        text    = s.get('text','').strip()
        sec     = s.get('section','body')
        is_pure = s.get('is_pure_heading', False)
        if not text: continue

        if sec == 'title':
            add_para(doc, text, 'paper title', FN, 24,
                     bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                     before=0, after=10)

        elif sec == 'abstract':
            add_inline_para(doc, 'Abstract\u2014', True, True,
                            '' if is_pure else text,
                            'Abstract', FN, 9,
                            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                            before=8, after=4)

        elif sec == 'references':
            add_para(doc, 'REFERENCES', 'Heading 1', FN, 10,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'references', FN, 8,
                         align=WD_ALIGN_PARAGRAPH.LEFT,
                         before=0, after=2)

        elif sec in {'introduction','related work','methodology',
                     'results','discussion','conclusion','acknowledgement'}:
            add_para(doc, sec.upper(), 'Heading 1', FN, 10,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Body Text', FN, 10,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=0)

        elif sec == 'heading':
            add_para(doc, text.upper(), 'Heading 2', FN, 10,
                     bold=True, italic=True,
                     before=4, after=2, keep_next=True)

        else:
            add_para(doc, text, 'Body Text', FN, 10,
                     align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                     before=0, after=0)


# ─────────────────────────────────────────────────
# ACM WRITER
# ─────────────────────────────────────────────────

def write_acm(doc, sections):
    FN = 'Times New Roman'
    set_margins(doc, top=0.75, right=0.625, bottom=1.0, left=0.625)
    set_columns(doc, 2, space_twips=360)

    for s in sections:
        text    = s.get('text','').strip()
        sec     = s.get('section','body')
        is_pure = s.get('is_pure_heading', False)
        if not text: continue

        if sec == 'title':
            add_para(doc, text, 'Title_document', FN, 14,
                     bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
                     before=0, after=8)

        elif sec == 'abstract':
            add_para(doc, 'ABSTRACT', 'AbsHead', FN, 9,
                     bold=True, before=8, after=2, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Abstract', FN, 9,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=4)

        elif sec == 'references':
            add_para(doc, 'REFERENCES', 'ReferenceHead', FN, 9,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Bib_entry', FN, 8,
                         before=0, after=2)

        elif sec == 'acknowledgement':
            add_para(doc, 'ACKNOWLEDGMENTS', 'AckHead', FN, 9,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'AckPara', FN, 9,
                         before=0, after=4)

        elif sec in {'introduction','related work','methodology',
                     'results','discussion','conclusion'}:
            add_para(doc, sec.capitalize(), 'Head1', FN, 10,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Para', FN, 9,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=4)

        elif sec == 'heading':
            add_para(doc, text, 'Head2', FN, 10,
                     bold=True, before=6, after=2, keep_next=True)

        else:
            add_para(doc, text, 'Para', FN, 9,
                     align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                     before=0, after=4)


# ─────────────────────────────────────────────────
# SPRINGER WRITER
# ─────────────────────────────────────────────────

def write_springer(doc, sections):
    FN = 'Times New Roman'
    set_margins(doc, top=1.0, right=1.0, bottom=1.0, left=1.0)
    set_columns(doc, 1)

    for s in sections:
        text    = s.get('text','').strip()
        sec     = s.get('section','body')
        is_pure = s.get('is_pure_heading', False)
        if not text: continue

        if sec == 'title':
            add_para(doc, text, 'Normal', FN, 14,
                     bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
                     before=0, after=12)

        elif sec == 'abstract':
            # Springer: "Abstract." bold dot then body text inline
            add_inline_para(doc, 'Abstract. ', True, False,
                            '' if is_pure else text,
                            'Normal', FN, 10,
                            align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                            before=12, after=8)

        elif sec == 'references':
            add_para(doc, 'References', 'Heading 1', FN, 12,
                     bold=True, before=12, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 10,
                         before=0, after=4)

        elif sec in {'introduction','related work','methodology',
                     'results','discussion','conclusion','acknowledgement'}:
            add_para(doc, sec.capitalize(), 'Heading 1', FN, 12,
                     bold=True, before=12, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 10,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=6)

        elif sec == 'heading':
            add_para(doc, text, 'Heading 2', FN, 10,
                     bold=True, italic=True,
                     before=8, after=2, keep_next=True)

        else:
            add_para(doc, text, 'Normal', FN, 10,
                     align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                     before=0, after=6)


# ─────────────────────────────────────────────────
# ELSEVIER WRITER
# ─────────────────────────────────────────────────

def write_elsevier(doc, sections):
    FN = 'Times New Roman'
    set_margins(doc, top=0.75, right=0.75, bottom=0.75, left=0.75)
    set_columns(doc, 2, space_twips=360)

    for s in sections:
        text    = s.get('text','').strip()
        sec     = s.get('section','body')
        is_pure = s.get('is_pure_heading', False)
        if not text: continue

        if sec == 'title':
            add_para(doc, text, 'Normal', FN, 17,
                     bold=True, align=WD_ALIGN_PARAGRAPH.LEFT,
                     before=0, after=8)

        elif sec == 'abstract':
            add_para(doc, 'Abstract', 'Normal', FN, 9,
                     bold=True, before=8, after=2, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 9,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=4)

        elif sec == 'references':
            add_para(doc, 'References', 'Normal', FN, 10,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 8,
                         before=0, after=2)

        elif sec in {'introduction','related work','methodology',
                     'results','discussion','conclusion','acknowledgement'}:
            add_para(doc, sec.capitalize(), 'Normal', FN, 10,
                     bold=True, before=10, after=4, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 9,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=4)

        elif sec == 'heading':
            add_para(doc, text, 'Normal', FN, 9,
                     italic=True, before=6, after=2, keep_next=True)

        else:
            # Detect affiliation (short, italic 8pt) vs body (9pt)
            if len(text) < 100 and not text.endswith('.'):
                add_para(doc, text, 'Normal', FN, 8,
                         italic=True, before=0, after=2)
            else:
                add_para(doc, text, 'Normal', FN, 9,
                         align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         before=0, after=4)


# ─────────────────────────────────────────────────
# APA WRITER
# ─────────────────────────────────────────────────

def write_apa(doc, sections):
    FN = 'Times New Roman'
    DS = Pt(24)  # double spacing = 24pt
    set_margins(doc, top=1.0, right=1.0, bottom=1.0, left=1.0)
    set_columns(doc, 1)

    for s in sections:
        text    = s.get('text','').strip()
        sec     = s.get('section','body')
        is_pure = s.get('is_pure_heading', False)
        if not text: continue

        if sec == 'title':
            add_para(doc, text, 'Normal', FN, 12,
                     bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                     before=72, after=0, spacing=DS)

        elif sec == 'abstract':
            add_para(doc, 'Abstract', 'Normal', FN, 12,
                     bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                     before=24, after=0, spacing=DS)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 12,
                         align=WD_ALIGN_PARAGRAPH.LEFT,
                         before=0, after=0, spacing=DS)

        elif sec == 'references':
            add_para(doc, 'References', 'Normal', FN, 12,
                     bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                     before=24, after=0, spacing=DS)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 12,
                         align=WD_ALIGN_PARAGRAPH.LEFT,
                         before=0, after=0, spacing=DS)

        elif sec in {'introduction','related work','methodology',
                     'results','discussion','conclusion','acknowledgement'}:
            add_para(doc, sec.capitalize(), 'Normal', FN, 12,
                     bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                     before=24, after=0, spacing=DS, keep_next=True)
            if not is_pure:
                add_para(doc, text, 'Normal', FN, 12,
                         align=WD_ALIGN_PARAGRAPH.LEFT,
                         before=0, after=0, spacing=DS)

        elif sec == 'heading':
            add_para(doc, text, 'Normal', FN, 12,
                     bold=True, italic=True,
                     align=WD_ALIGN_PARAGRAPH.LEFT,
                     before=0, after=0, spacing=DS, keep_next=True)

        else:
            add_para(doc, text, 'Normal', FN, 12,
                     align=WD_ALIGN_PARAGRAPH.LEFT,
                     before=0, after=0, spacing=DS)


# ─────────────────────────────────────────────────
# DISPATCH
# ─────────────────────────────────────────────────

WRITERS = {
    'IEEE':     write_ieee,
    'ACM':      write_acm,
    'Springer': write_springer,
    'Elsevier': write_elsevier,
    'APA':      write_apa,
}


def format_document(sections, template_name, publication_type):
    template_path = get_template_path(template_name, publication_type)

    if template_path:
        doc = Document(template_path)
        remove_all_body_content(doc)
    else:
        doc = Document()

    writer = WRITERS.get(template_name, write_ieee)
    writer(doc, sections)
    return doc
