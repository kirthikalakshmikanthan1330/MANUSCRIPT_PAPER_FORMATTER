import re

def clean_text(text):
    if not text:
        return ""
    text = text.strip()
    text = re.sub(r'\s+', ' ', text)
    return text

def remove_extra_spaces(text):
    return ' '.join(text.split())

def is_heading(paragraph):
    style = ""
    if paragraph.style and paragraph.style.name:
        style = paragraph.style.name.lower()
    return 'heading' in style

def format_reference(text):
    return clean_text(text)
