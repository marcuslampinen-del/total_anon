import streamlit as st
import spacy
import re
import io
import zipfile
from docx import Document
import fitz  # PyMuPDF

# Ladda NLP-modellen
@st.cache_resource
def load_nlp():
    return spacy.load("en_core_web_sm")

nlp = load_nlp()

class Anonymizer:
    def __init__(self):
        if 'name_map' not in st.session_state:
            st.session_state.name_map = {}
            st.session_state.p_count = 0

    def get_placeholder(self, name):
        name = name.strip()
        if name not in st.session_state.name_map:
            st.session_state.p_count += 1
            st.session_state.name_map[name] = f"[PERSON_{st.session_state.p_count}]"
        return st.session_state.name_map[name]

    def clean_text(self, text):
        if not text or len(text.strip()) < 2: return text
        # E-post, telefon och personnummer
        text = re.sub(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', "[EMAIL]", text)
        text = re.sub(r'\b(\+46|0)[\d\s-]{7,12}\b', "[PHONE]", text)
        text = re.sub(r'\b\d{6,8}[- ]?\d{4}\b', "[PERSONAL_ID]", text)
        
        doc = nlp(text)
        offset = 0
        for ent in sorted(doc.ents, key=lambda x: x.start_char):
            if ent.label_ in ["PERSON"]:
                repl = self.get_placeholder(ent.text)
                start = ent.start_char + offset
                end = ent.end_char + offset
                text = text[:start] + repl + text[end:]
                offset += len(repl) - len(ent.text)
            elif ent.label_ in ["GPE", "LOC", "FAC"]:
                repl = "[ADDRESS]"
                start = ent.start_char + offset
                end = ent.end_char + offset
                text = text[:start] + repl + text[end:]
                offset += len(repl) - len(ent.text)
        return text

def process_docx(file_bytes, anon):
    doc = Document(io.BytesIO(file_bytes))
    for p in doc.paragraphs:
        for run in p.runs:
            run.text = anon.clean_text(run.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.text = anon.clean_text(run.text)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

def process_pdf(file_bytes, anon):
    doc = fitz.open(stream=file_bytes, filetype="pdf")
    for page in doc:
        text = page.get_text()
        sp_doc = nlp(text)
        for ent in sp_doc.ents:
            if ent.label_ in ["PERSON", "GPE"]:
                label = anon.get_placeholder(ent.text) if ent.label_ == "PERSON" else "[ADDRESS]"
                for inst in page.search_for(ent.text):
                    page.add_redaction_annot(inst, label, fill=(1,1,1))
        page.apply_redactions()
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

st.set_page_config(page_title="TotalAnon", page_icon="🔒")
st.title("🔒 TotalAnon - Dokumentanonymisering")
st.write("Ladda upp PDF eller DOCX för att anonymisera namn, e-post och telefonnummer.")

files = st.file_uploader("Välj filer", type=['docx', 'pdf'], accept_multiple_files=True)

if files and st.button("Anonymisera alla dokument"):
    anon = Anonymizer()
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w") as zf:
        for f in files:
            content = f.read()
            if f.name.endswith('.docx'):
                res = process_docx(content, anon)
            else:
                res = process_pdf(content, anon)
            zf.writestr(f"anon_{f.name}", res)
    
    st.success("Bearbetning klar!")
    st.download_button("Ladda ner alla (.zip)", zip_buf.getvalue(), "anonymiserat.zip")
