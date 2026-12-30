import io
import re
import zipfile
from datetime import date, datetime
from pathlib import Path

import pandas as pd
import streamlit as st
from docx import Document

st.set_page_config(page_title="Mahavira Offer Letter Generator", page_icon="📄", layout="wide")

st.title("Mahavira Finlease Limited")
st.subheader("Bulk Offer Letter Generator")
st.caption("Generate individual appointment letters from an Excel candidate sheet and your Word template.")

st.info(
    "This app automates the offer-letter workflow in the supplied notebook. "
    "It is a document-generation application, not a machine-learning prediction model."
)

def clean_text(value):
    if pd.isna(value):
        return ""
    if isinstance(value, (pd.Timestamp, datetime, date)):
        return value.strftime("%d %B %Y")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()

def replace_in_paragraph(paragraph, replacements):
    # Rebuild paragraph text only if a placeholder is present. This avoids
    # missing placeholders split across Word runs, while retaining paragraph style.
    original = paragraph.text
    updated = original
    for key, value in replacements.items():
        updated = updated.replace(key, value)
    if updated != original:
        paragraph.text = updated

def replace_in_table(table, replacements):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_in_paragraph(paragraph, replacements)
            for nested in cell.tables:
                replace_in_table(nested, replacements)

def replace_document_placeholders(doc, replacements):
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, replacements)
    for table in doc.tables:
        replace_in_table(table, replacements)
    for section in doc.sections:
        for container in (section.header, section.footer):
            for paragraph in container.paragraphs:
                replace_in_paragraph(paragraph, replacements)
            for table in container.tables:
                replace_in_table(table, replacements)

def salary_breakdown(monthly_salary):
    basic = monthly_salary * 0.50
    da = monthly_salary * 0.15
    hra = monthly_salary * 0.15
    employer_pf = (monthly_salary * 0.65) * 0.12
    special = monthly_salary - (basic + da + hra + employer_pf)
    return [
        ("Basic", basic),
        ("DA", da),
        ("House Rent Allowance (HRA)", hra),
        ("EPFO Employer", employer_pf),
        ("Special Allowance", special),
        ("Performance Bonus", 0),
        ("TOTAL GROSS SALARY", monthly_salary),
    ]

def make_offer(template_bytes, row):
    doc = Document(io.BytesIO(template_bytes))
    monthly = pd.to_numeric(row.get("Salary"), errors="coerce")
    monthly = 0 if pd.isna(monthly) else float(monthly)
    replacements = {
        "{{name}}": clean_text(row.get("Name")),
        "{{Reporting}}": clean_text(row.get("Reporting")),
        "{{position}}": clean_text(row.get("Position")),
        "{{salary}}": f"{monthly * 12:,.0f}",
        "{{joining_date}}": clean_text(row.get("Joining_Date")),
    }
    replace_document_placeholders(doc, replacements)

    doc.add_heading("Annexure – A (Salary Structure)", level=3)
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Component"
    table.rows[0].cells[1].text = "Amount (INR)"
    for component, amount in salary_breakdown(monthly):
        cells = table.add_row().cells
        cells[0].text = component
        cells[1].text = f"{amount:,.0f}"
    stream = io.BytesIO()
    doc.save(stream)
    stream.seek(0)
    return stream.getvalue()

def safe_filename(name):
    name = re.sub(r"[^A-Za-z0-9._-]+", "_", str(name).strip())
    return name.strip("._") or "Candidate"

with st.sidebar:
    st.header("Upload source files")
    excel_file = st.file_uploader("Candidate Excel file (.xlsx)", type=["xlsx"])
    template_file = st.file_uploader("Offer letter template (.docx)", type=["docx"])
    st.markdown("---")
    st.caption("Expected Excel columns: Name, Position, Reporting, Salary, Joining_Date.")

if excel_file is None or template_file is None:
    st.markdown("### Getting started")
    st.write("Upload the candidate Excel sheet and the appointment-letter Word template to begin.")
    st.write("The app will create one Word document per candidate and package all documents into a ZIP file.")
    st.stop()

try:
    candidates = pd.read_excel(excel_file)
except Exception as exc:
    st.error(f"Could not read the Excel file: {exc}")
    st.stop()

required = ["Name", "Position", "Reporting", "Salary", "Joining_Date"]
missing = [column for column in required if column not in candidates.columns]
if missing:
    st.error("Missing required Excel columns: " + ", ".join(missing))
    st.stop()

candidates = candidates.dropna(how="all").copy()
candidates["Name"] = candidates["Name"].fillna("").astype(str).str.strip()
candidates = candidates[candidates["Name"] != ""]

st.success(f"Loaded {len(candidates)} candidate record(s).")
with st.expander("Preview candidate data", expanded=True):
    preview_cols = [c for c in ["Name", "Position", "Reporting", "Salary", "Joining_Date"] if c in candidates.columns]
    st.dataframe(candidates[preview_cols], use_container_width=True, hide_index=True)

selected_names = st.multiselect(
    "Choose candidates (leave empty to generate letters for everyone)",
    options=candidates["Name"].tolist(),
    default=[],
)
if selected_names:
    selected = candidates[candidates["Name"].isin(selected_names)]
else:
    selected = candidates

if st.button("Generate offer letters", type="primary", use_container_width=True):
    if template_file is None:
        st.error("Please upload the Word template.")
    else:
        template_bytes = template_file.getvalue()
        zip_buffer = io.BytesIO()
        generated = []
        errors = []
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as archive:
            for index, row in selected.iterrows():
                try:
                    name = clean_text(row.get("Name"))
                    docx_bytes = make_offer(template_bytes, row)
                    filename = f"Offer_{safe_filename(name)}.docx"
                    archive.writestr(filename, docx_bytes)
                    generated.append(filename)
                except Exception as exc:
                    errors.append(f"{clean_text(row.get('Name'))}: {exc}")
        zip_buffer.seek(0)
        if generated:
            st.session_state["offer_zip"] = zip_buffer.getvalue()
            st.session_state["offer_count"] = len(generated)
            st.session_state["offer_names"] = generated
        if errors:
            st.error("Some letters could not be generated:\n\n" + "\n".join(errors))

if "offer_zip" in st.session_state:
    st.success(f"Generated {st.session_state['offer_count']} offer letter(s).")
    st.download_button(
        "Download all offer letters (ZIP)",
        data=st.session_state["offer_zip"],
        file_name="Mahavira_Offer_Letters.zip",
        mime="application/zip",
        type="primary",
        use_container_width=True,
    )
    with st.expander("Generated files"):
        for filename in st.session_state["offer_names"]:
            st.write("• " + filename)

st.caption("Files are processed in this Streamlit session. Avoid uploading real candidate data to a public demo unless access and data handling are appropriately restricted.")
