import streamlit as st
import pandas as pd
import re
from io import BytesIO
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
import pdfplumber

# -----------------------
# Extract raw text
# -----------------------
def extract_text_from_pdf(uploaded_file):
    text = ""
    with pdfplumber.open(uploaded_file) as pdf:
        for page in pdf.pages:
            t = page.extract_text(layout=True) or ""
            text += "\n" + t
    return text

# -----------------------
# Extract Document ID
# -----------------------
def extract_document_number(text):
    match = re.search(r"S\d{5,}", text)
    return match.group() if match else "UNKNOWN"

# -----------------------
# Parse items with line-pairing logic
# -----------------------
def extract_items_from_text(text):
    lines = [line.strip() for line in text.split("\n") if line.strip()]
    records = []
    i = 0

    # Skip until we see "Client Order Information" or column headers
    while i < len(lines):
        if "Client Order Information" in lines[i] or "P.O." in lines[i] or "Qty" in lines[i]:
            break
        i += 1

    # Process lines starting from data section
    while i < len(lines):
        line = lines[i]
        lower = line.lower()

        # Stop at totals or freight info
        if any(kw in lower for kw in [
            "total pieces", "grs wgt", "carrier", "freight", "inspection",
            "seal", "trailer", "leaking", "smell", "stain", "corrosion"
        ]):
            break

        # Skip if clearly not a data line
        if len(line.split()) < 3:
            i += 1
            continue

        # Try to find LNC item in current or next line
        item_code = None
        po = "NO_PO"
        ea = ctn = None

        # Check current line for LNC
        item_match = re.search(r"(LNC:[A-Za-z0-9\-]+)", line)
        if item_match:
            item_code = item_match.group(1).strip()
            data_line = line
            i += 1
        else:
            # Check next line
            if i + 1 < len(lines):
                next_line = lines[i + 1]
                item_match2 = re.search(r"(LNC:[A-Za-z0-9\-]+)", next_line)
                if item_match2:
                    item_code = item_match2.group(1).strip()
                    # Combine both lines
                    data_line = line + " " + next_line
                    i += 2
                else:
                    i += 1
                    continue
            else:
                i += 1
                continue

        # Now parse PO, EA, CTN from data_line
        # PO: RG[O0] + alphanum or BA + alphanum
        po_match = re.search(r"\b(RG[O0][A-Z0-9]{6,10}|BA[A-Z0-9]{6,10})\b", data_line)
        if po_match:
            po = po_match.group(1)

        # Normalize CIN → CTN
        data_norm = re.sub(r"\bCIN\b", "CTN", data_line, flags=re.IGNORECASE)

        # EA
        ea_match = re.search(r"(\d+)\s*[Ee][Aa]", data_norm)
        if ea_match:
            ea = int(ea_match.group(1))

        # CTN
        ctn_match = re.search(r"(\d+)\s*[Cc][Tt][Nn]", data_norm)
        if ctn_match:
            ctn = int(ctn_match.group(1))

        if ea is not None and ctn is not None:
            records.append({
                "Item": item_code,
                "PO": po,
                "EA": ea,
                "CTN": ctn
            })
        else:
            # Try alternative: "Qty Unit" format like "4 EA"
            qty_match = re.search(r"(\d+)\s+[Ee][Aa]", data_norm)
            ctn_match2 = re.search(r"(\d+)\s+[Cc][Tt][Nn]", data_norm)
            if qty_match and ctn_match2:
                records.append({
                    "Item": item_code,
                    "PO": po,
                    "EA": int(qty_match.group(1)),
                    "CTN": int(ctn_match2.group(1))
                })

        i += 1

    return pd.DataFrame(records)

# -----------------------
# Generate Excel
# -----------------------
def generate_excel(df_item, df_po, doc_ids):
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_item.to_excel(writer, index=False, sheet_name="By Item")
        if not df_po.empty:
            df_po.to_excel(writer, index=False, sheet_name="By PO")

        for sheet in writer.sheets.values():
            sheet["A1"] = f"Documents: {', '.join(sorted(set(doc_ids)))}"
            sheet["A1"].font = sheet["A1"].font.copy(bold=True)
            total_ea = df_item["EA"].sum()
            total_ctn = df_item["CTN"].sum()
            sheet.append(["TOTAL", total_ea, total_ctn])
    output.seek(0)
    return output

# -----------------------
# Generate PDF
# -----------------------
def generate_pdf(df_item, df_po, doc_ids):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, topMargin=30, bottomMargin=30)
    styles = getSampleStyleSheet()
    flowables = []

    flowables.append(Paragraph(f"Documents: {', '.join(sorted(set(doc_ids)))}", styles["Heading2"]))
    flowables.append(Spacer(1, 12))

    # By Item
    data1 = [["Item", "EA", "CTN"]]
    for _, r in df_item.iterrows():
        data1.append([r["Item"], r["EA"], r["CTN"]])
    data1.append(["<b>TOTAL</b>", f"<b>{df_item['EA'].sum()}</b>", f"<b>{df_item['CTN'].sum()}</b>"])
    t1 = Table(data1)
    t1.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.lightgrey), ("GRID", (0,0), (-1,-1), 1, colors.black), ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"), ("ALIGN", (0,0), (-1,-1), "CENTER")]))
    flowables.extend([Paragraph("Summary by Item", styles["Heading3"]), t1])

    # By PO
    if not df_po.empty:
        flowables.append(Spacer(1, 20))
        data2 = [["PO #", "EA", "CTN"]]
        for _, r in df_po.iterrows():
            data2.append([r["PO"], r["EA"], r["CTN"]])
        data2.append(["<b>TOTAL</b>", f"<b>{df_po['EA'].sum()}</b>", f"<b>{df_po['CTN'].sum()}</b>"])
        t2 = Table(data2)
        t2.setStyle(TableStyle([("BACKGROUND", (0,0), (-1,0), colors.lightgrey), ("GRID", (0,0), (-1,-1), 1, colors.black), ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"), ("ALIGN", (0,0), (-1,-1), "CENTER")]))
        flowables.extend([Paragraph("Summary by PO", styles["Heading3"]), t2])

    doc.build(flowables)
    buffer.seek(0)
    return buffer

# -----------------------
# Streamlit UI
# -----------------------
st.set_page_config(page_title="📦 Leon's Pick List Merger", layout="wide")
st.markdown("""
    <style>
    @media (max-width: 768px) {
        .stButton>button { width: 100% !important; margin-top: 8px; }
        .stDataFrame { font-size: 13px; }
    }
    </style>
""", unsafe_allow_html=True)

st.title("📦 Leon's Warehouse Pick List Merger")
uploaded_files = st.file_uploader("Upload Packing List PDF(s)", type=["pdf"], accept_multiple_files=True)

if uploaded_files:
    all_dfs = []
    doc_ids = []

    for f in uploaded_files:
        text = extract_text_from_pdf(f)
        doc_id = extract_document_number(text)
        doc_ids.append(doc_id)
        df = extract_items_from_text(text)
        if not df.empty:
            all_dfs.append(df)
        else:
            st.warning(f"⚠ No items found in {f.name}")

    if all_dfs:
        combined = pd.concat(all_dfs, ignore_index=True)
        pivot_item = combined.groupby("Item", as_index=False).sum()
        reliable = combined[combined["PO"] != "NO_PO"]
        pivot_po = reliable.groupby("PO", as_index=False).sum() if not reliable.empty else pd.DataFrame()

        st.divider()
        st.subheader("✅ Summary by Item")
        st.dataframe(pivot_item, use_container_width=True)

        if not pivot_po.empty:
            st.subheader("📋 Summary by PO")
            st.dataframe(pivot_po, use_container_width=True)

        total_ea = pivot_item["EA"].sum()
        total_ctn = pivot_item["CTN"].sum()
        st.markdown(f"### 📊 Total to Pick: **{total_ea} EA** | **{total_ctn} CTN**")

        excel_file = generate_excel(pivot_item, pivot_po, doc_ids)
        pdf_file = generate_pdf(pivot_item, pivot_po, doc_ids)

        col1, col2 = st.columns(2)
        with col1:
            st.download_button("📥 Excel Summary", excel_file, "Leon_PickList.xlsx")
        with col2:
            st.download_button("📥 PDF Summary", pdf_file, "Leon_PickList.pdf")

        st.success("✅ Done!")
    else:
        st.error("❌ No valid data found.")
else:
    st.info("👆 Upload your packing list PDFs.")