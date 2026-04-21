import os

TEMPLATE_FILES = {
    ("IEEE",     "Conference"): "templates/ieee_conference.docx",
    ("IEEE",     "Journal"):    "templates/ieee_journal.docx",
    ("ACM",      "Conference"): "templates/acm.docx",
    ("ACM",      "Journal"):    "templates/acm.docx",
    ("Springer", "Conference"): "templates/springer.docx",
    ("Springer", "Journal"):    "templates/springer.docx",
    ("Elsevier", "Conference"): "templates/elsevier.docx",
    ("Elsevier", "Journal"):    "templates/elsevier.docx",
    ("APA",      "Conference"): "templates/apa.docx",
    ("APA",      "Journal"):    "templates/apa.docx",
}

def get_template_path(format_name, pub_type):
    path = TEMPLATE_FILES.get((format_name, pub_type))
    if path and os.path.exists(path):
        return path
    return None
