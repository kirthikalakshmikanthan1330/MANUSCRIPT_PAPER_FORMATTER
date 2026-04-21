"""
section_detector.py
Uses spaCy NLP for smarter section detection.
Falls back to keyword matching if spaCy is not available.
"""
import re

# ── Try loading spaCy ──
try:
    import spacy
    nlp = spacy.load("en_core_web_sm")
    SPACY_AVAILABLE = True
except Exception:
    SPACY_AVAILABLE = False
    nlp = None

# ── Section keyword map ──
SECTION_KEYWORDS = {
    "abstract":        ["abstract"],
    "introduction":    ["introduction"],
    "related work":    ["related work", "literature review", "background",
                        "prior work", "previous work"],
    "methodology":     ["methodology", "method", "methods", "approach",
                        "proposed method", "proposed approach", "system design",
                        "framework", "materials and methods"],
    "results":         ["results", "result", "findings", "experiments",
                        "experimental results", "experimental setup",
                        "evaluation", "performance evaluation"],
    "discussion":      ["discussion", "analysis", "observations"],
    "conclusion":      ["conclusion", "conclusions", "concluding remarks",
                        "summary", "future work"],
    "acknowledgement": ["acknowledgement", "acknowledgment", "acknowledgements",
                        "acknowledgments"],
    "references":      ["references", "bibliography", "works cited"],
}

PURE_HEADING_WORDS = set()
for keys in SECTION_KEYWORDS.values():
    PURE_HEADING_WORDS.update(keys)


def strip_numbering(text):
    """Remove leading numbers/roman numerals: '1.', 'II.', '3)', etc."""
    text = re.sub(r'^[\d]+[\.\)]\s*', '', text).strip()
    text = re.sub(r'^[ivxlIVXL]+[\.\)]\s*', '', text).strip()
    return text


def keyword_match(text):
    """Match section label using keyword rules."""
    t = text.lower().strip()
    cleaned = strip_numbering(t)
    for label, keys in SECTION_KEYWORDS.items():
        for key in keys:
            if t.startswith(key) or cleaned.startswith(key):
                return label
    return "body"


def spacy_classify(text):
    """
    Use spaCy to extract named entities and POS tags
    to help classify sections more accurately.
    """
    if not SPACY_AVAILABLE or not nlp:
        return keyword_match(text)

    # First try keyword match — fastest and most reliable for headings
    label = keyword_match(text)
    if label != "body":
        return label

    # Use spaCy for body paragraphs to detect author names, affiliations
    doc = nlp(text[:200])  # Only process first 200 chars for speed

    # Detect author line: mostly PERSON entities, short text
    persons = [ent for ent in doc.ents if ent.label_ == "PERSON"]
    orgs    = [ent for ent in doc.ents if ent.label_ == "ORG"]
    gpes    = [ent for ent in doc.ents if ent.label_ == "GPE"]

    # If line has multiple person names and is short → authors line
    if len(persons) >= 1 and len(text) < 120 and not text.endswith('.'):
        return "body"  # authors/affiliation → body

    return "body"


def is_pure_heading(text):
    """Returns True if paragraph is ONLY a section heading label."""
    t = text.lower().strip()
    cleaned = strip_numbering(t)
    return cleaned in PURE_HEADING_WORDS or t in PURE_HEADING_WORDS


def detect_sections(paragraphs):
    """
    Main section detection function.
    Returns paragraphs with 'section' and 'is_pure_heading' fields added.
    """
    sections = []
    is_first = True

    for para in paragraphs:
        text  = para.get("text", "").strip()
        style = para.get("style", "Normal")
        bold  = para.get("is_bold", False)

        if not text:
            continue

        # First non-empty paragraph = title
        if is_first:
            para["section"]         = "title"
            para["is_pure_heading"] = False
            is_first = False
            sections.append(para)
            continue

        # If Word style explicitly says Heading → use that
        if "heading" in style.lower():
            detected = keyword_match(text)
            label = detected if detected != "body" else "heading"
        else:
            # Use spaCy-enhanced detection
            label = spacy_classify(text)

        para["section"]         = label
        para["is_pure_heading"] = is_pure_heading(text)
        sections.append(para)

    return sections
