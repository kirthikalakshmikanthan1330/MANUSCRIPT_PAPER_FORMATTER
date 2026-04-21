import streamlit as st
import os
from parser import parse_docx
from section_detector import detect_sections, SPACY_AVAILABLE
from formatter import format_document
from docx import Document as DocxReader

st.set_page_config(page_title="Research Paper Formatter", layout="centered")
st.title("Research Paper Formatter")

#if SPACY_AVAILABLE:
 #   st.success("spaCy NLP engine loaded — enhanced section detection active")
#else:
 #   st.warning("spaCy not found — using keyword matching. Run: pip install spacy && python -m spacy download en_core_web_sm")

st.markdown("Upload your manuscript and get it formatted instantly.")

# ── Upload ──
uploaded_file = st.file_uploader("Upload your DOCX file", type=["docx"])

# ── Format selection ──
pub_format = st.selectbox("Select Publication Format",
                          ["IEEE", "ACM", "Springer", "Elsevier", "APA"])

pub_type_options = {
    "IEEE":     ["Conference", "Journal"],
    "ACM":      ["Conference", "Journal"],
    "Springer": ["Conference", "Journal"],
    "Elsevier": ["Journal"],
    "APA":      ["Conference", "Journal"],
}
available = pub_type_options[pub_format]

if len(available) == 1:
    st.info(f"{pub_format} supports {available[0]} only — auto selected.")
    pub_type = available[0]
else:
    pub_type = st.selectbox("Select Publication Type", available)

# ── Template status ──
tmap = {
    ("IEEE","Conference"):  "templates/ieee_conference.docx",
    ("IEEE","Journal"):     "templates/ieee_journal.docx",
    ("ACM","Conference"):   "templates/acm.docx",
    ("ACM","Journal"):      "templates/acm.docx",
    ("Springer","Conference"): "templates/springer.docx",
    ("Springer","Journal"):    "templates/springer.docx",
    ("Elsevier","Conference"): "templates/elsevier.docx",
    ("Elsevier","Journal"):    "templates/elsevier.docx",
    ("APA","Conference"):   "templates/apa.docx",
    ("APA","Journal"):      "templates/apa.docx",
}
tpath = tmap.get((pub_format, pub_type),"")
#if tpath and os.path.exists(tpath):
 #   st.success(f"Template ready: `{tpath}`")
#else:
 #   st.error(f"Template missing: `{tpath}` — place the template file there.")

st.divider()

if uploaded_file and st.button("Format Paper"):
    os.makedirs("input_docs",  exist_ok=True)
    os.makedirs("output_docs", exist_ok=True)

    inp = os.path.join("input_docs", uploaded_file.name)
    with open(inp,"wb") as f:
        f.write(uploaded_file.getbuffer())

    try:
        with st.spinner("Step 1 — Parsing DOCX..."):
            paragraphs = parse_docx(inp)

        with st.spinner("Step 2 — Detecting sections with NLP..."):
            sections = detect_sections(paragraphs)

        # Show detection summary
        summary = {}
        for s in sections:
            lbl = s.get("section","body")
            summary[lbl] = summary.get(lbl,0)+1
        with st.expander("Section Detection Results"):
            for lbl,cnt in summary.items():
                st.write(f"**{lbl.capitalize()}**: {cnt} paragraph(s)")

        with st.spinner("Step 3 — Applying template formatting..."):
            formatted = format_document(sections, pub_format, pub_type)

        outname = f"formatted_{pub_format.lower()}_{pub_type.lower()}_{uploaded_file.name}"
        outpath = os.path.join("output_docs", outname)
        formatted.save(outpath)

        st.success(f"Done! Format: {pub_format} — {pub_type}")

        # ── Preview ──
        st.subheader("Preview")
        prev = DocxReader(outpath)
        for para in prev.paragraphs:
            txt = para.text.strip()
            if not txt: continue
            bold  = any(r.bold for r in para.runs if r.bold)
            fsize = next((r.font.size.pt for r in para.runs if r.font.size), None)
            if fsize and fsize >= 13 and bold:
                st.markdown(f"<h2 style='font-family:serif;text-align:center'>{txt}</h2>",
                            unsafe_allow_html=True)
            elif bold:
                st.markdown(f"<p style='font-family:serif;font-weight:bold;margin:4px 0'>{txt}</p>",
                            unsafe_allow_html=True)
            else:
                st.markdown(f"<p style='font-family:serif;margin:2px 0'>{txt}</p>",
                            unsafe_allow_html=True)

        st.divider()

        # ── Download ──
        with open(outpath,"rb") as f:
            st.download_button(
                "⬇ Download Formatted Paper (DOCX)",
                f, outname,
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
        st.info("Open in Microsoft Word to see full layout — columns, margins, fonts.")

    except Exception as e:
        st.error(f"Error: {e}")
        st.exception(e)

elif not uploaded_file:
    st.warning("Please upload a DOCX file to begin.")
