from decimal import Decimal, ROUND_DOWN
import io
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt
import streamlit as st

st.set_page_config(
    page_title="Batch Creation Calculator", page_icon="💊", layout="centered"
)
st.title("💊 Batch Creation Calculation Sheet")


# Helper function to truncate to 3 decimal places without rounding
def truncate_3_decimals(val):
  return float(Decimal(str(val)).quantize(Decimal("0.001"), rounding=ROUND_DOWN))


# Helper functions for Word formatting
def set_cell_background(cell, fill_hex):
  shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
  cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table, color="000000", sz="4", val="single"):
  tblPr = table._tbl.tblPr
  borders = parse_xml(f"""
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
            <w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>
        </w:tblBorders>
    """)
  tblPr.append(borders)


def generate_word_doc(data):
  doc = Document()
  for section in doc.sections:
    section.top_margin = Inches(0.4)
    section.bottom_margin = Inches(0.4)
    section.left_margin = Inches(0.5)
    section.right_margin = Inches(0.5)

  # Header Title
  p1 = doc.add_paragraph()
  p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
  p1.paragraph_format.space_after = Pt(2)
  r1 = p1.add_run("QUALITY ASSURANCE DEPARTMENT")
  r1.bold = True
  r1.font.size = Pt(12)

  p2 = doc.add_paragraph()
  p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
  p2.paragraph_format.space_after = Pt(4)
  r2 = p2.add_run("BATCH PROCESSING AND CONTROL RECORD REQUISITION NOTE")
  r2.bold = True
  r2.font.size = Pt(11)

  # SOP Header Table
  t_sop = doc.add_table(rows=2, cols=2)
  t_sop.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_sop)
  t_sop.cell(0, 0).text = f"Ref. SOP No.: {data['sop_no']}"
  t_sop.cell(0, 1).text = f"Format No.: {data['format_no']}"
  t_sop.cell(1, 0).text = f"Effective Date: {data['eff_date']}"
  t_sop.cell(1, 1).text = "Page: 1 of 1"
  for row in t_sop.rows:
    for cell in row.cells:
      for p in cell.paragraphs:
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        for r in p.runs:
          r.bold = True
          r.font.size = Pt(9.5)

  p_date = doc.add_paragraph()
  p_date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
  p_date.paragraph_format.space_before = Pt(4)
  p_date.paragraph_format.space_after = Pt(4)
  r_date = p_date.add_run(f"DATE: {data['doc_date']}")
  r_date.bold = True
  r_date.font.size = Pt(9.5)

  # Product Details Table
  t_prod = doc.add_table(rows=6, cols=4)
  t_prod.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_prod)
  prod_rows = [
      ("NAME OF PRODUCT", data["product_name"], "", ""),
      ("GENERIC NAME", data["generic_name"], "", ""),
      ("BATCH NUMBER", data["batch_no"], "SHELF LIFE*", data["shelf_life"]),
      ("STRENGTH IN mg", data["strength_display"], "MFG. DATE", data["mfg_date"]),
      (
          "BATCH SIZE in Kg",
          f"{data['total_kg']:.3f}",
          "EXP. DATE",
          data["exp_date"],
      ),
      ("THEORETICAL VIALS", f"{data['vials']:,}", "MFG. LIC NO.", data["mfg_lic"]),
  ]
  for i, (l1, v1, l2, v2) in enumerate(prod_rows):
    t_prod.cell(i, 0).text = l1
    t_prod.cell(i, 1).text = str(v1)
    if i in (0, 1):
      t_prod.cell(i, 1).merge(t_prod.cell(i, 3))
    else:
      t_prod.cell(i, 2).text = l2
      t_prod.cell(i, 3).text = str(v2)
    for c_idx in range(4):
      for p in t_prod.cell(i, c_idx).paragraphs:
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        for r in p.runs:
          r.font.size = Pt(9)
          if c_idx in (0, 2):
            r.bold = True

  p_rm_hdr = doc.add_paragraph()
  p_rm_hdr.paragraph_format.space_before = Pt(6)
  p_rm_hdr.paragraph_format.space_after = Pt(2)
  r_rm_hdr = p_rm_hdr.add_run("DETAILS OF RAW MATERIAL")
  r_rm_hdr.bold = True
  r_rm_hdr.font.size = Pt(9.5)

  # Raw Material Details Table
  is_blended = data["is_blended"]
  cols = 3 if is_blended else 2
  t_rm = doc.add_table(rows=9, cols=cols)
  t_rm.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_rm)

  rm_labels = [
      "Name",
      "Manufacturer Name",
      "SAP Batch Number",
      "MFG. DATE",
      "EXP. DATE",
      "POTENCY IN mcg/mg (As is basis)",
      "QTY. OF RAW MATERIAL REQUIRED PER VIAL\n= (STRENGTH X 1000) / POTENCY*",
      "QUANTITY TAKEN in Kg",
      "FILL WEIGHT IN mg",
  ]
  rm_api1 = [
      data["api1_name"],
      data["api1_mfg"],
      data["api1_sap"],
      data["api1_mfg_date"],
      data["api1_exp_date"],
      f"{data['api1_potency']:.1f}",
      f"= ({data['api1_strength']:.0f} × 1000) / {data['api1_potency']:.1f}\n= {data['api1_fill']:.3f}",
      f"{data['api1_kg']:.3f}",
      f"{data['api1_fill']:.3f}",
  ]
  for i in range(9):
    t_rm.cell(i, 0).text = rm_labels[i]
    t_rm.cell(i, 1).text = rm_api1[i]
    if is_blended:
      rm_api2 = [
          data["api2_name"],
          data["api2_mfg"],
          data["api2_sap"],
          data["api2_mfg_date"],
          data["api2_exp_date"],
          f"{data['api2_potency']:.1f}",
          f"= ({data['api2_strength']:.0f} × 1000) / {data['api2_potency']:.1f}\n= {data['api2_fill']:.3f}",
          f"{data['api2_kg']:.3f}",
          f"{data['api2_fill']:.3f}",
      ]
      t_rm.cell(i, 2).text = rm_api2[i]
    for c_idx in range(cols):
      for p in t_rm.cell(i, c_idx).paragraphs:
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        for r in p.runs:
          r.font.size = Pt(9)
          if c_idx == 0:
            r.bold = True

  doc.add_paragraph().paragraph_format.space_after = Pt(2)

  # Calculation & Range Table
  t_calc = doc.add_table(rows=1, cols=2)
  t_calc.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_calc)

  left_cell = t_calc.cell(0, 0)
  if data["is_blended"]:
    calc_kg = data["total_kg"]
    calc_fill = data["target_fill"]
  else:
    calc_kg = data["api1_kg"]
    calc_fill = data["api1_fill"]

  left_text = (
      "CALCULATION FOR THEORETICAL VIALS\n\n"
      "   BATCH SIZE X 1000 X 1000\n"
      "= ----------------------------------\n"
      "           FILL WEIGHT\n\n"
      f"   {calc_kg:.3f} X 1000 X 1000\n"
      "= ----------------------------------\n"
      f"          {calc_fill:.3f}\n\n"
      f"= {data['vials']:,} Vials"
  )
  left_cell.text = left_text

  right_cell = t_calc.cell(0, 1)
  right_text = (
      f"RANGE = ± {data['range_pct']:.1f} % of theoretical fill weight\n\n"
      f"MIN. WEIGHT  :  {data['min_fill']:.3f} mg\n\n"
      f"FILL WEIGHT  :  {data['target_fill']:.3f} mg\n\n"
      f"MAX. WEIGHT  :  {data['max_fill']:.3f} mg"
  )
  right_cell.text = right_text

  for cell in (left_cell, right_cell):
    for p in cell.paragraphs:
      p.paragraph_format.space_after = Pt(2)
      for r in p.runs:
        r.font.size = Pt(9.5)

  # Notes
  p_note = doc.add_paragraph()
  p_note.paragraph_format.space_before = Pt(4)
  p_note.paragraph_format.space_after = Pt(6)
  rn = p_note.add_run(
      "* In case of short expiry of active raw material, the product expiry date"
      " will be the expiry date of active raw material.\n"
      "Note: For blended product Theoretical vials is decided (calculated) based"
      " on quantity of main Active Pharmaceutical Ingredient of Product."
  )
  rn.font.size = Pt(8)

  # Calculation Signatures Table
  t_sig1 = doc.add_table(rows=2, cols=3)
  t_sig1.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_sig1)
  headers1 = [
      "CALCULATION DONE BY\n(PRODUCTION)",
      "CHECKED BY\n(PRODUCTION)",
      "CHECKED & APPROVED BY\n(QUALITY ASSURANCE)",
  ]
  for i, h in enumerate(headers1):
    t_sig1.cell(0, i).text = h
    t_sig1.cell(1, i).text = "\n\nDate: ____________"
    for row_idx in (0, 1):
      for p in t_sig1.cell(row_idx, i).paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        for r in p.runs:
          r.font.size = Pt(8.5)
          if row_idx == 0:
            r.bold = True

  doc.add_paragraph().paragraph_format.space_after = Pt(2)

  # Master Approval Footer Table
  t_sig2 = doc.add_table(rows=3, cols=4)
  t_sig2.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_sig2)
  t_sig2.cell(0, 0).text = ""
  t_sig2.cell(0, 1).text = "Prepared By"
  t_sig2.cell(0, 2).text = "Reviewed By"
  t_sig2.cell(0, 3).text = "Approved By"
  t_sig2.cell(1, 0).text = "Signature"
  t_sig2.cell(2, 0).text = "Date"
  for r_idx in range(3):
    for c_idx in range(4):
      for p in t_sig2.cell(r_idx, c_idx).paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(4)
        for r in p.runs:
          r.font.size = Pt(8.5)
          if r_idx == 0 or c_idx == 0:
            r.bold = True

  p_foot = doc.add_paragraph()
  p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
  p_foot.paragraph_format.space_before = Pt(4)
  rf = p_foot.add_run(
      "ARISTO Laboratories Private Limited. Survey No. 375/3, Kunbar Falia,"
      " Dabhel, Daman, U.T."
  )
  rf.bold = True
  rf.font.size = Pt(8.5)

  buf = io.BytesIO()
  doc.save(buf)
  buf.seek(0)
  return buf


# Mode selector
product_type = st.radio(
    "Select Product Type:",
    [
        "Single Product (Monocef 1 g)",
        "Blended Product (Ceftriaxone 1000 mg + Sulbactam 500 mg)",
    ],
    horizontal=True,
)
st.markdown("---")

if product_type == "Single Product (Monocef 1 g)":
  st.subheader("Monocef 1 g (Ceftriaxone for Injection IP 1 g)")
  col1, col2 = st.columns(2)
  with col1:
    potency_mcg_mg = st.number_input(
        "Potency in mcg/mg (As is basis)",
        min_value=0.1,
        value=832.0,
        step=0.1,
        format="%.1f",
    )
    strength_mg = st.number_input(
        "Strength in mg (Label Claim)", min_value=1.0, value=1000.0, step=10.0
    )
  with col2:
    batch_size_kg = st.number_input(
        "Quantity Taken in Kg",
        min_value=0.001,
        value=149.962,
        step=0.001,
        format="%.3f",
    )
    range_percent = st.number_input(
        "Fill Weight Range (± %)",
        min_value=0.0,
        value=2.0,
        step=0.1,
        format="%.1f",
    )

  fill_weight_mg = round((strength_mg * 1000) / potency_mcg_mg, 3)
  exact_vials = (batch_size_kg * 1000 * 1000) / fill_weight_mg
  theoretical_vials = round(exact_vials)

  # Truncate to 3 decimal places without rounding for Min & Max fill weight range
  min_weight_mg = truncate_3_decimals(
      fill_weight_mg * (1 - (range_percent / 100))
  )
  max_weight_mg = truncate_3_decimals(
      fill_weight_mg * (1 + (range_percent / 100))
  )

  st.markdown("---")
  st.subheader("Calculation Results")
  res1, res2 = st.columns(2)
  with res1:
    st.metric("Fill Weight per Vial", f"{fill_weight_mg:.3f} mg")
    st.metric("Min. Fill Weight", f"{min_weight_mg:.3f} mg")
  with res2:
    st.metric("Theoretical Vials (Rounded)", f"{theoretical_vials:,} Vials")
    st.metric("Max. Fill Weight", f"{max_weight_mg:.3f} mg")
  st.caption(f"Exact unrounded vials: {exact_vials:,.2f}")

  with st.expander("📄 Header & Raw Material Details for Word Sheet"):
    h1, h2 = st.columns(2)
    with h1:
      doc_date = st.text_input("Document Date", "28.11.2026")
      batch_no = st.text_input("Batch Number", "DCL260137")
      mfg_date = st.text_input("Product Mfg Date", "NOV. 2026")
      exp_date = st.text_input("Product Exp Date", "FEB. 2029")
      shelf_life = st.text_input("Shelf Life", "28 Months")
    with h2:
      api1_name = st.text_input("Raw Material Name", "Ceftriaxone Sod. Sterile IP")
      api1_mfg = st.text_input("Manufacturer Name", "Aurobindo Pharma Limited")
      api1_sap = st.text_input("SAP Batch Number", "0000512840")
      api1_mfg_date = st.text_input("RM Mfg Date", "01.03.2026")
      api1_exp_date = st.text_input("RM Exp Date", "28.02.2029")

  word_data = {
      "is_blended": False,
      "sop_no": "A/DL/QA/027",
      "format_no": "F/A/DL/QA/027/01-09",
      "eff_date": "25.09.2026",
      "doc_date": doc_date,
      "product_name": "Monocef 1 g",
      "generic_name": "Ceftriaxone for Injection IP 1 g",
      "batch_no": batch_no,
      "shelf_life": shelf_life,
      "strength_display": f"{strength_mg:.0f}",
      "mfg_date": mfg_date,
      "exp_date": exp_date,
      "mfg_lic": "DD/L/826",
      "total_kg": batch_size_kg,
      "vials": theoretical_vials,
      "api1_name": api1_name,
      "api1_mfg": api1_mfg,
      "api1_sap": api1_sap,
      "api1_mfg_date": api1_mfg_date,
      "api1_exp_date": api1_exp_date,
      "api1_potency": potency_mcg_mg,
      "api1_strength": strength_mg,
      "api1_kg": batch_size_kg,
      "api1_fill": fill_weight_mg,
      "range_pct": range_percent,
      "min_fill": min_weight_mg,
      "target_fill": fill_weight_mg,
      "max_fill": max_weight_mg,
  }
  doc_buf = generate_word_doc(word_data)
  st.download_button(
      label="📥 Download Word Sheet (.docx)",
      data=doc_buf,
      file_name=f"Batch_Calculation_{batch_no}.docx",
      mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  )

else:
  st.subheader("Ceftriaxone 1000 mg + Sulbactam 500 mg (Blended 2:1)")
  col1, col2 = st.columns(2)
  with col1:
    st.markdown("**1. Ceftriaxone Sodium (Main API)**")
    ceft_potency = st.number_input(
        "Ceftriaxone Potency (mcg/mg)",
        min_value=0.1,
        value=832.0,
        step=0.1,
        format="%.1f",
    )
    ceft_kg = st.number_input(
        "Ceftriaxone Qty Taken (Kg)",
        min_value=0.001,
        value=149.962,
        step=0.001,
        format="%.3f",
    )
    ceft_strength = st.number_input(
        "Ceftriaxone Label Claim (mg)", min_value=1.0, value=1000.0, step=10.0
    )
  with col2:
    st.markdown("**2. Sulbactam Sodium (Second API)**")
    sulb_potency = st.number_input(
        "Sulbactam Potency (mcg/mg)",
        min_value=0.1,
        value=910.0,
        step=0.1,
        format="%.1f",
    )
    sulb_strength = st.number_input(
        "Sulbactam Label Claim (mg)", min_value=1.0, value=500.0, step=10.0
    )
    range_percent = st.number_input(
        "Final Fill Weight Range (± %)",
        min_value=0.0,
        value=2.0,
        step=0.1,
        format="%.1f",
    )

  ceft_fill_mg = round((ceft_strength * 1000) / ceft_potency, 3)
  exact_vials = (ceft_kg * 1000 * 1000) / ceft_fill_mg
  total_vials = round(exact_vials)
  sulb_fill_mg = round((sulb_strength * 1000) / sulb_potency, 3)
  sulb_kg = round((total_vials * sulb_fill_mg) / (1000 * 1000), 3)
  total_weight_kg = round(ceft_kg + sulb_kg, 3)
  final_fill_mg = round((total_weight_kg * 1000 * 1000) / total_vials, 3)

  # Truncate to 3 decimal places without rounding for Min & Max fill weight range
  min_fill_mg = truncate_3_decimals(final_fill_mg * (1 - (range_percent / 100)))
  max_fill_mg = truncate_3_decimals(final_fill_mg * (1 + (range_percent / 100)))

  st.markdown("---")
  st.subheader("Step-by-Step Calculation Results")
  r1, r2, r3 = st.columns(3)
  with r1:
    st.metric("Ceftriaxone Fill Wt", f"{ceft_fill_mg:.3f} mg")
    st.metric("Sulbactam Fill Wt", f"{sulb_fill_mg:.3f} mg")
  with r2:
    st.metric("Theoretical Vials", f"{total_vials:,} Vials")
    st.metric("Sulbactam Qty Req.", f"{sulb_kg:.3f} Kg")
  with r3:
    st.metric("Total Blend Weight", f"{total_weight_kg:.3f} Kg")
    st.metric("Final Fill Weight / Vial", f"{final_fill_mg:.3f} mg")

  st.markdown("---")
  st.subheader(f"Final Fill Weight Range (± {range_percent}%)")
  rng1, rng2, rng3 = st.columns(3)
  rng1.metric("Min. Fill Weight", f"{min_fill_mg:.3f} mg")
  rng2.metric("Target Fill Weight", f"{final_fill_mg:.3f} mg")
  rng3.metric("Max. Fill Weight", f"{max_fill_mg:.3f} mg")

  with st.expander("📄 Header & Raw Material Details for Word Sheet"):
    h1, h2 = st.columns(2)
    with h1:
      doc_date = st.text_input("Document Date", "28.11.2026")
      batch_no = st.text_input("Batch Number", "DCL260137")
      mfg_date = st.text_input("Product Mfg Date", "NOV. 2026")
      exp_date = st.text_input("Product Exp Date", "FEB. 2029")
      shelf_life = st.text_input("Shelf Life", "28 Months")
      api1_name = st.text_input("API 1 Name", "Ceftriaxone Sod. Sterile IP")
      api1_mfg = st.text_input("API 1 Manufacturer", "Aurobindo Pharma Limited")
      api1_sap = st.text_input("API 1 SAP Batch", "0000512840")
      api1_mfg_date = st.text_input("API 1 Mfg Date", "01.03.2026")
      api1_exp_date = st.text_input("API 1 Exp Date", "28.02.2029")
    with h2:
      api2_name = st.text_input("API 2 Name", "Sulbactam Sod. Sterile IP")
      api2_mfg = st.text_input("API 2 Manufacturer", "")
      api2_sap = st.text_input("API 2 SAP Batch", "")
      api2_mfg_date = st.text_input("API 2 Mfg Date", "")
      api2_exp_date = st.text_input("API 2 Exp Date", "")

  word_data = {
      "is_blended": True,
      "sop_no": "A/DL/QA/027",
      "format_no": "F/A/DL/QA/027/01-09",
      "eff_date": "25.09.2026",
      "doc_date": doc_date,
      "product_name": "Ceftriaxone + Sulbactam 1.5 g",
      "generic_name": "Ceftriaxone & Sulbactam for Injection IP 1.5 g",
      "batch_no": batch_no,
      "shelf_life": shelf_life,
      "strength_display": f"{ceft_strength:.0f} + {sulb_strength:.0f}",
      "mfg_date": mfg_date,
      "exp_date": exp_date,
      "mfg_lic": "DD/L/826",
      "total_kg": total_weight_kg,
      "vials": total_vials,
      "api1_name": api1_name,
      "api1_mfg": api1_mfg,
      "api1_sap": api1_sap,
      "api1_mfg_date": api1_mfg_date,
      "api1_exp_date": api1_exp_date,
      "api1_potency": ceft_potency,
      "api1_strength": ceft_strength,
      "api1_kg": ceft_kg,
      "api1_fill": ceft_fill_mg,
      "api2_name": api2_name,
      "api2_mfg": api2_mfg,
      "api2_sap": api2_sap,
      "api2_mfg_date": api2_mfg_date,
      "api2_exp_date": api2_exp_date,
      "api2_potency": sulb_potency,
      "api2_strength": sulb_strength,
      "api2_kg": sulb_kg,
      "api2_fill": sulb_fill_mg,
      "range_pct": range_percent,
      "min_fill": min_fill_mg,
      "target_fill": final_fill_mg,
      "max_fill": max_fill_mg,
  }
  doc_buf = generate_word_doc(word_data)
  st.download_button(
      label="📥 Download Word Sheet (.docx)",
      data=doc_buf,
      file_name=f"Batch_Calculation_Blended_{batch_no}.docx",
      mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  )
