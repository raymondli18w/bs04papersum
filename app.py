import streamlit as st
import pandas as pd
import pdfplumber
import re
from io import BytesIO
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle
from reportlab.lib import colors


# -----------------------
# Parse PDF
# -----------------------
def extract_lines_from_pdf(uploaded_file):
    text = ""
    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            text += "\n" + page.extract_text()

    return text


# -----------------------
# Extract Document Number
# -----------------------
def extract_document_number(text):
    # looks for formats like S00345157 / S0034 / PKL / BOL #
    patterns = [
        r"S\d{5,}",         # S00345157
        r"BOL\s*\d+",       # BOL #
        r"PKL\s*\d+"        # PKL #
    ]

    for p in patterns:
        match = re.search(p, text, re.IGNORECASE)
        if match:
            return match.group()

    return "UNKNOWN"


# -----------------------
# Extract Item Lines
# -----------------------
def extract_items(text):
    """
    We expect lines like:
    LNC:COSL-MP-50 EA 1 CTN Q
    """

    item_pattern = r"(LNC:[A-Za-z0-9\-]+).*?(\d+)\s*EA.*?(\d+)\s*CTN"
    matches = re.findall(item_pattern, text, re.DOTALL)

    rows = []
    for item, ea, ctn in matches:
        rows.append({
            "Item": item.strip(),
            "EA": int(ea),
            "CTN": int(ctn)
        })

    return pd.DataFrame(rows)


# -----------------------
# Generate Excel File
# -----------------------
def generate_excel(df, doc_number):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:

        df.to_excel(writer, index=False, sheet_name="Summary")

        ws = writer.sheets["Summary"]
        ws["A1"] = f"Document #: {doc_number}"
        ws["A1"].font = ws["A1"].font.copy(bold=True)

        # Add total row
        total_ea = df["EA"].sum()
        total_ctn = df["CTN"].sum()
        ws.append(["TOTAL", total_ea, total_ctn])

    output.seek(0)
    return output


# -----------------------
# Generate PDF File
# -----------------------
def generate_pdf(df, doc_number):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer)

    data = [["Item", "EA", "CTN"]]
    for _, row in df.iterrows():
        data.append([row["Item"], row["EA"], row["CTN"]])

    data.append(["TOTAL", df["EA"].sum(), df["CTN"].sum()])

    table = Table(data)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0,0), (-1,0), colors.lightgrey),
        ("GRID", (0,0), (-1,-1), 1, colors.black),
        ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
    ]))

    elements = [
        Table([[f"Document #: {doc_number}"]]),
        table
    ]

    doc.build(elements)
    buffer.seek(0)
    return buffer


# -----------------------
# Streamlit UI
# -----------------------
st.title("📦 Warehouse PDF → Excel + Summary PDF Tool")

uploaded_file = st.file_uploader("Upload Packing List PDF", type=["pdf"])

if uploaded_file:
    st.success("PDF uploaded successfully!")

    text = extract_lines_from_pdf(uploaded_file)
    doc_number = extract_document_number(text)

    st.info(f"**Detected Document #: {doc_number}**")

    df = extract_items(text)

    if df.empty:
        st.error("⚠ No item lines detected. The format may be different.")
    else:
        st.subheader("Extracted & Summed Items")
        pivot = df.groupby("Item", as_index=False).sum()
        st.dataframe(pivot)

        excel_file = generate_excel(pivot, doc_number)
        pdf_file = generate_pdf(pivot, doc_number)

        st.download_button(
            "📥 Download Excel Summary",
            excel_file,
            file_name=f"{doc_number}_summary.xlsx"
        )

        st.download_button(
            "📥 Download PDF Summary",
            pdf_file,
            file_name=f"{doc_number}_summary.pdf"
        )

        st.success("Done! Files generated with totals and document number.")


