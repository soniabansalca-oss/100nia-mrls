import streamlit as st
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import io
import datetime

# --- CONFIG ---
st.set_page_config(page_title="100nia MRLs", layout="wide", page_icon="📝")

def set_paragraph_shading(paragraph, color_hex):
    p = paragraph._p
    pPr = p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), color_hex)
    pPr.append(shd)

def generate_mrl(mrl_type, data):
    doc = Document()
    
    # Requirement 8: Letterhead
    h1 = doc.add_paragraph()
    h1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run1 = h1.add_run(data['entity_name'].upper())
    run1.bold = True
    run1.font.size = Pt(24)

    h2 = doc.add_paragraph()
    h2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = h2.add_run(data['address'])
    run2.bold = True
    run2.font.size = Pt(12)
    set_paragraph_shading(h2, "D7B19D") # Light Brown

    doc.add_paragraph("\n" + "_"*75 + "\n")
    doc.add_paragraph(f"Date: {data['date']}")
    doc.add_paragraph(f"To,\nM/s {data['ca_firm']}\nChartered Accountants\n{data['place']}")
    
    subj = doc.add_paragraph()
    subj_run = subj.add_run(f"\nSubject: Management Representation Letter for {mrl_type} for the year ended 31 March {data['year']}")
    subj_run.bold = True

    doc.add_paragraph("\nDear Sirs,\n")

    # Content Logic based on Annexures
    if "Statutory Audit" in mrl_type:
        clauses = ["1. Responsibility for Financial Statements...", "2. Information Provided...", "3. Transactions Recorded..."] # Add all 25 points here
    elif "Bank Branch" in mrl_type:
        clauses = ["1. General Representations...", "2. Compliance with Laws...", "3. Advances..."] # Add all 14 points here
    else:
        clauses = ["1. Standard representation clauses applied..."]

    for c in clauses:
        doc.add_paragraph(c)

    doc.add_paragraph("\nYours faithfully,")
    doc.add_paragraph(f"For {data['entity_name']}")
    doc.add_paragraph("\n\n__________________________\n(Authorized Signatory)")
    
    target = io.BytesIO()
    doc.save(target)
    target.seek(0)
    return target

# --- UI ---
st.title("🛡️ 100nia MRLs")
selected_mrl = st.sidebar.selectbox("STEP 1 & 2: Select MRL Type", [
    "Statutory Audit MRL (Companies Act, 2013)", 
    "Tax Audit MRL (Form 3CD)", 
    "Bank Branch Audit MRL",
    "Concurrent Audit MRL",
    "LLP Audit MRL",
    "NGO/Trust Audit MRL"
])

st.header("STEP 3: INFORMATION REQUIRED")
t1, t2 = st.tabs(["Details", "Upload"])
with t1:
    ca_firm = st.text_input("Name of Chartered Accountant Firm")
    entity_name = st.text_input("Name of Company / Bank / LLP")
    address = st.text_area("Address of Company / Bank / LLP")
    designation = st.text_input("Designation of Representative")
    mrl_date = st.date_input("Date", datetime.date.today())
    place = st.text_input("Place")
    year = st.selectbox("Applicable Year", ["2024", "2025"])

with t2:
    st.file_uploader("Upload supporting files", type=['xlsx', 'pdf', 'docx', 'jpg'])

if st.button("STEP 4: RUN PROGRAM"):
    data = {'ca_firm': ca_firm, 'entity_name': entity_name, 'address': address, 'designation': designation, 'date': mrl_date, 'place': place, 'year': year}
    file = generate_mrl(selected_mrl, data)
    st.download_button("STEP 5: DOWNLOAD MRL", file, f"100nia_{entity_name}.docx")