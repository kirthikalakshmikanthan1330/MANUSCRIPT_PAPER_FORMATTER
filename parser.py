from docx import Document
from utils import clean_text

def parse_docx(filepath):
    doc = Document(filepath)
    paragraphs = []
    for para in doc.paragraphs:
        text = clean_text(para.text)
        if not text:
            continue
        is_bold   = False
        font_size = None
        font_name = None
        if para.runs:
            is_bold   = para.runs[0].bold or False
            font_size = para.runs[0].font.size
            font_name = para.runs[0].font.name
        style_name = "Normal"
        if para.style and para.style.name:
            style_name = para.style.name
        paragraphs.append({
            "text":      text,
            "style":     style_name,
            "is_bold":   is_bold,
            "font_size": font_size,
            "font_name": font_name,
        })
    return paragraphs
