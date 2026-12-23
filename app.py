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
    page_title="Batch Creation Calculator", page_icon="💊", layout="wide"
)
st.title("💊 Batch Creation Calculation Sheet")


# Helper: Truncate to 3 decimal places without rounding (for Min/Max Range)
def truncate_3_decimals(val):
  return float(Decimal(str(val)).quantize(Decimal("0.001"), rounding=ROUND_DOWN))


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


def add_sop_header(doc, data, page_text="Page: 1 of 1"):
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

  t_sop = doc.add_table(rows=2, cols=2)
  t_sop.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_sop)
  t_sop.cell(0, 0).text = f"Ref. SOP No.: {data['sop_no']}"
  t_sop.cell(0, 1).text = f"Format No.: {data['format_no']}"
  t_sop.cell(1, 0).text = f"Effective Date: {data['eff_date']}"
  t_sop.cell(1, 1).text = page_text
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


def add_product_table(doc, data):
  t_prod = doc.add_table(rows=6, cols=4)
  t_prod.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_prod)
  prod_rows = [
      ("NAME OF PRODUCT", data["product_name"], "", ""),
      ("GENERIC NAME", data["generic_name"], "", ""),
      ("BATCH NUMBER", data["batch_no"], "SHELF LIFE*", data["shelf_life"]),
      (
          "STRENGTH IN mg",
          data["strength_display"],
          "MFG. DATE",
          data["mfg_date"],
      ),
      (
          "BATCH SIZE in Kg",
          f"{data['total_kg']:.3f}",
          "EXP. DATE",
          data["exp_date"],
      ),
      (
          "THEORETICAL VIALS",
          f"{data['vials']:,}",
          "MFG. LIC NO.",
          data["mfg_lic"],
      ),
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


def add_rm_table(doc, rm_list):
  p_rm_hdr = doc.add_paragraph()
  p_rm_hdr.paragraph_format.space_before = Pt(6)
  p_rm_hdr.paragraph_format.space_after = Pt(2)
  r_rm_hdr = p_rm_hdr.add_run("DETAILS OF RAW MATERIAL")
  r_rm_hdr.bold = True
  r_rm_hdr.font.size = Pt(9.5)

  cols = 1 + len(rm_list)
  t_rm = doc.add_table(rows=9, cols=cols)
  t_rm.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_rm)

  # Smaller font when 4 RM columns are side-by-side on 1 page
  font_sz = 7.5 if len(rm_list) == 4 else 8.5

  rm_labels = [
      "Name",
      "Manufacturer Name",
      "SAP Batch Number",
      "MFG. DATE",
      "EXP. DATE",
      "POTENCY IN mcg/mg\n(As is basis)",
      "QTY. OF RAW MATERIAL\nREQUIRED PER VIAL\n= (STRENGTH X 1000) / POTENCY*",
      "QUANTITY TAKEN in Kg",
      "FILL WEIGHT IN mg",
  ]
  for i in range(9):
    t_rm.cell(i, 0).text = rm_labels[i]
    for c_idx, rm in enumerate(rm_list, start=1):
      vals = [
          rm["name"],
          rm["mfg"],
          rm["sap"],
          rm["mfg_date"],
          rm["exp_date"],
          f"{rm['potency']:.1f}",
          f"= ({rm['strength']:.0f} × 1000) / {rm['potency']:.1f}\n= {rm['fill']:.3f}",
          f"{rm['kg']:.3f}",
          f"{rm['fill']:.3f}",
      ]
      t_rm.cell(i, c_idx).text = vals[i]
    for c_idx in range(cols):
      for p in t_rm.cell(i, c_idx).paragraphs:
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        for r in p.runs:
          r.font.size = Pt(font_sz)
          if c_idx == 0:
            r.bold = True


def add_calc_and_footer(doc, data):
  doc.add_paragraph().paragraph_format.space_after = Pt(2)
  t_calc = doc.add_table(rows=1, cols=2)
  t_calc.alignment = WD_TABLE_ALIGNMENT.CENTER
  set_table_borders(t_calc)

  left_cell = t_calc.cell(0, 0)
  right_cell = t_calc.cell(0, 1)

  left_cell.text = (
      "CALCULATION FOR THEORETICAL VIALS\n\n"
      "   BATCH SIZE X 1000 X 1000\n"
      "= ----------------------------------\n"
      "           FILL WEIGHT\n\n"
      f"   {data['total_kg']:.3f} X 1000 X 1000\n"
      "= ----------------------------------\n"
      f"          {data['target_fill']:.3f}\n\n"
      f"= {data['vials']:,} Vials"
  )
  right_cell.text = (
      f"RANGE = ± {data['range_pct']:.1f} % of theoretical fill weight\n\n"
      f"MIN. WEIGHT  :  {data['min_fill']:.3f} mg\n\n"
      f"FILL WEIGHT  :  {data['target_fill']:.3f} mg\n\n"
      f"MAX. WEIGHT  :  {data['max_fill']:.3f} mg"
  )

  for cell in (left_cell, right_cell):
    for p in cell.paragraphs:
      p.paragraph_format.space_after = Pt(2)
      for r in p.runs:
        r.font.size = Pt(9.5)

  p_note = doc.add_paragraph()
  p_note.paragraph_format.space_before = Pt(4)
  p_note.paragraph_format.space_after = Pt(4)
  rn = p_note.add_run(
      "* In case of short expiry of active raw material, the product expiry date"
      " will be the expiry date of active raw material.\n"
      "Note: For blended product Theoretical vials is decided (calculated) based"
      " on quantity of main Active Pharmaceutical Ingredient of Product."
  )
  rn.font.size = Pt(8)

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
    t_sig1.cell(1, i).text = "\nDate: ____________"
    for row_idx in (0, 1):
      for p in t_sig1.cell(row_idx, i).paragraphs:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(2)
        for r in p.runs:
          r.font.size = Pt(8.5)
          if row_idx == 0:
            r.bold = True

  doc.add_paragraph().paragraph_format.space_after = Pt(2)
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
        p.paragraph_format.space_after = Pt(3)
        for r in p.runs:
          r.font.size = Pt(8.5)
          if r_idx == 0 or c_idx == 0:
            r.bold = True

  p_foot = doc.add_paragraph()
  p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
  p_foot.paragraph_format.space_before = Pt(3)
  rf = p_foot.add_run(
      "ARISTO Laboratories Private Limited. Survey No. 375/3, Kunbar Falia,"
      " Dabhel, Daman, U.T."
  )
  rf.bold = True
  rf.font.size = Pt(8.5)


def generate_word_doc(data, rm_list):
  doc = Document()
  for section in doc.sections:
    section.top_margin = Inches(0.35)
    section.bottom_margin = Inches(0.35)
    section.left_margin = Inches(0.4)
    section.right_margin = Inches(0.4)

  # Single-page layout for all cases (including Case 4 with 4 RM columns)
  add_sop_header(doc, data, "Page: 1 of 1")
  add_product_table(doc, data)
  add_rm_table(doc, rm_list)
  add_calc_and_footer(doc, data)

  buf = io.BytesIO()
  doc.save(buf)
  buf.seek(0)
  return buf


# ============================================================
# MAIN MODE SELECTION
# ============================================================
product_mode = st.radio(
    "Select Product Type:",
    [
        "Single Product (Monocef 1 g)",
        "Blended Product (Ceftriaxone 1000 mg + Sulbactam 500 mg)",
    ],
    horizontal=True,
)
st.markdown("---")

if product_mode == "Single Product (Monocef 1 g)":
  st.subheader("Monocef 1 g (Ceftriaxone for Injection IP 1 g)")
  col1, col2 = st.columns(2)
  with col1:
    potency = st.number_input(
        "Potency (mcg/mg)", min_value=0.1, value=832.0, step=0.1, format="%.1f"
    )
    strength = st.number_input(
        "Strength (mg)", min_value=1.0, value=1000.0, step=10.0
    )
  with col2:
    kg_taken = st.number_input(
        "Quantity Taken (Kg)",
        min_value=0.001,
        value=149.962,
        step=0.001,
        format="%.3f",
    )
    range_pct = st.number_input(
        "Fill Weight Range (± %)",
        min_value=0.0,
        value=2.0,
        step=0.1,
        format="%.1f",
    )

  fill_mg = round((strength * 1000) / potency, 3)
  vials = round((kg_taken * 1_000_000) / fill_mg)
  min_fill = truncate_3_decimals(fill_mg * (1 - range_pct / 100))
  max_fill = truncate_3_decimals(fill_mg * (1 + range_pct / 100))

  c1, c2, c3, c4 = st.columns(4)
  c1.metric("Fill Weight / Vial", f"{fill_mg:.3f} mg")
  c2.metric("Theoretical Vials", f"{vials:,} Vials")
  c3.metric("Min. Fill Wt (Truncated)", f"{min_fill:.3f} mg")
  c4.metric("Max. Fill Wt (Truncated)", f"{max_fill:.3f} mg")

  with st.expander("📄 Header & Raw Material Details for Word Sheet"):
    h1, h2 = st.columns(2)
    with h1:
      doc_date = st.text_input("Document Date", "28.11.2026")
      batch_no = st.text_input("Batch Number", "DCL260137")
      mfg_date = st.text_input("Product Mfg Date", "NOV. 2026")
      exp_date = st.text_input("Product Exp Date", "FEB. 2029")
      shelf_life = st.text_input("Shelf Life", "28 Months")
      mfg_lic = st.text_input("Mfg. Lic No.", "DD/L/826")
    with h2:
      rm1_name = st.text_input("RM Name", "Ceftriaxone Sod. Sterile IP")
      rm1_mfg = st.text_input("Manufacturer", "Aurobindo Pharma Limited")
      rm1_sap = st.text_input("SAP Batch No.", "0000512840")
      rm1_mdate = st.text_input("RM Mfg Date", "01.03.2026")
      rm1_edate = st.text_input("RM Exp Date", "28.02.2029")

  rm_list = [{
      "name": rm1_name,
      "mfg": rm1_mfg,
      "sap": rm1_sap,
      "mfg_date": rm1_mdate,
      "exp_date": rm1_edate,
      "potency": potency,
      "strength": strength,
      "kg": kg_taken,
      "fill": fill_mg,
  }]
  word_data = {
      "sop_no": "A/DL/QA/027",
      "format_no": "F/A/DL/QA/027/01-09",
      "eff_date": "25.09.2026",
      "doc_date": doc_date,
      "product_name": "Monocef 1 g",
      "generic_name": "Ceftriaxone for Injection IP 1 g",
      "batch_no": batch_no,
      "shelf_life": shelf_life,
      "strength_display": f"{strength:.0f}",
      "mfg_date": mfg_date,
      "exp_date": exp_date,
      "mfg_lic": mfg_lic,
      "total_kg": kg_taken,
      "vials": vials,
      "range_pct": range_pct,
      "min_fill": min_fill,
      "target_fill": fill_mg,
      "max_fill": max_fill,
  }
  doc_buf = generate_word_doc(word_data, rm_list)
  st.download_button(
      "📥 Download Word Sheet (.docx)",
      doc_buf,
      f"Batch_Calculation_{batch_no}.docx",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  )

else:
  st.subheader("Monocef-SB 1.5 g (Ceftriaxone 1000 mg + Sulbactam 500 mg)")
  case_sel = st.selectbox(
      "Select Blended Batch Case:",
      [
          "CASE 1: Single Ceftriaxone + Single Sulbactam",
          "CASE 2: Single Ceftriaxone + Double Sulbactam",
          "CASE 3: Double Ceftriaxone + Single Sulbactam",
          "CASE 4: Double Ceftriaxone + Double Sulbactam",
      ],
  )
  double_ceft = case_sel.startswith("CASE 3") or case_sel.startswith("CASE 4")
  double_sulb = case_sel.startswith("CASE 2") or case_sel.startswith("CASE 4")

  st.markdown("---")
  col_c, col_s = st.columns(2)

  # ---- CEFTRIAXONE INPUTS ----
  with col_c:
    st.markdown("### 1. Ceftriaxone Sodium (Main API — 1000 mg)")
    c_strength = st.number_input(
        "Ceftriaxone Strength (mg)", value=1000.0, step=10.0
    )
    c1_pot = st.number_input(
        "Ceftriaxone Lot 1 Potency (mcg/mg)",
        value=841.1 if double_ceft else 846.0,
        step=0.1,
        format="%.1f",
    )
    c1_kg = st.number_input(
        "Ceftriaxone Lot 1 Qty (Kg)",
        value=39.972 if double_ceft else 69.986,
        step=0.001,
        format="%.3f",
    )
    c1_fill = round((c_strength * 1000) / c1_pot, 3)
    c1_vials = round((c1_kg * 1_000_000) / c1_fill)

    if double_ceft:
      st.markdown("**Ceftriaxone Lot 2**")
      c2_pot = st.number_input(
          "Ceftriaxone Lot 2 Potency (mcg/mg)",
          value=838.4,
          step=0.1,
          format="%.1f",
      )
      c2_kg = st.number_input(
          "Ceftriaxone Lot 2 Qty (Kg)", value=29.984, step=0.001, format="%.3f"
      )
      c2_fill = round((c_strength * 1000) / c2_pot, 3)
      c2_vials = round((c2_kg * 1_000_000) / c2_fill)
      total_vials = c1_vials + c2_vials
      total_ceft_kg = round(c1_kg + c2_kg, 3)
    else:
      total_vials = c1_vials
      total_ceft_kg = c1_kg

  # ---- SULBACTAM INPUTS ----
  with col_s:
    st.markdown("### 2. Sulbactam Sodium (Second API — 500 mg)")
    s_strength = st.number_input(
        "Sulbactam Strength (mg)", value=500.0, step=10.0
    )
    range_pct = st.number_input(
        "Final Fill Weight Range (± %)",
        min_value=0.0,
        value=2.0,
        step=0.1,
        format="%.1f",
    )

    if double_sulb:
      st.markdown("**Sulbactam Lot 1 (Fixed Partial Qty)**")
      s1_pot = st.number_input(
          "Sulbactam Lot 1 Potency (mcg/mg)",
          value=891.6 if double_ceft else 893.4,
          step=0.1,
          format="%.1f",
      )
      s1_kg = st.number_input(
          "Sulbactam Lot 1 Qty Taken (Kg)",
          value=24.319 if double_ceft else 14.451,
          step=0.001,
          format="%.3f",
      )
      s1_fill = round((s_strength * 1000) / s1_pot, 3)
      s1_vials = round((s1_kg * 1_000_000) / s1_fill)
      rem_vials = total_vials - s1_vials

      st.markdown("**Sulbactam Lot 2 (Balance Qty Calculated)**")
      s2_pot = st.number_input(
          "Sulbactam Lot 2 Potency (mcg/mg)",
          value=890.1 if double_ceft else 893.2,
          step=0.1,
          format="%.1f",
      )
      s2_fill = round((s_strength * 1000) / s2_pot, 3)
      s2_kg = round((rem_vials * s2_fill) / 1_000_000, 3)
      total_sulb_kg = round(s1_kg + s2_kg, 3)
    else:
      s1_pot = st.number_input(
          "Sulbactam Potency (mcg/mg)", value=893.4, step=0.1, format="%.1f"
      )
      s1_fill = round((s_strength * 1000) / s1_pot, 3)
      s1_kg = round((total_vials * s1_fill) / 1_000_000, 3)
      s1_vials = total_vials
      rem_vials = 0
      total_sulb_kg = s1_kg

  # ---- FINAL COMBINED CALCULATIONS ----
  total_kg = round(total_ceft_kg + total_sulb_kg, 3)
  final_fill_mg = round((total_kg * 1_000_000) / total_vials, 3)
  min_fill = truncate_3_decimals(final_fill_mg * (1 - range_pct / 100))
  max_fill = truncate_3_decimals(final_fill_mg * (1 + range_pct / 100))

  st.markdown("---")
  st.subheader("Step-by-Step Calculation Results")
  r1, r2, r3, r4 = st.columns(4)
  r1.metric(
      "Ceft. Lot 1", f"{c1_fill:.3f} mg", f"{c1_vials:,} vials ({c1_kg:.3f} kg)"
  )
  if double_ceft:
    r2.metric(
        "Ceft. Lot 2",
        f"{c2_fill:.3f} mg",
        f"{c2_vials:,} vials ({c2_kg:.3f} kg)",
    )
  else:
    r2.metric("Total Vials", f"{total_vials:,} Vials")
  r3.metric(
      "Sulb. Lot 1", f"{s1_fill:.3f} mg", f"{s1_vials:,} vials ({s1_kg:.3f} kg)"
  )
  if double_sulb:
    r4.metric(
        "Sulb. Lot 2 (Balance)",
        f"{s2_fill:.3f} mg",
        f"{rem_vials:,} vials ({s2_kg:.3f} kg)",
    )
  else:
    r4.metric("Total Sulb. Qty", f"{total_sulb_kg:.3f} Kg")

  f1, f2, f3, f4, f5 = st.columns(5)
  f1.metric("Total Theoretical Vials", f"{total_vials:,}")
  f2.metric("Total Batch Size", f"{total_kg:.3f} Kg")
  f3.metric("Final Fill Weight", f"{final_fill_mg:.3f} mg")
  f4.metric(f"Min. Wt (−{range_pct}%)", f"{min_fill:.3f} mg")
  f5.metric(f"Max. Wt (+{range_pct}%)", f"{max_fill:.3f} mg")

  if double_sulb and rem_vials < 0:
    st.error(
        f"⚠️ Sulbactam Lot 1 covers {s1_vials:,} vials, which exceeds Total"
        f" Ceftriaxone vials ({total_vials:,}). Reduce Sulbactam Lot 1 Qty."
    )

  # ---- WORD EXPORT DETAILS (ALL 4 RAW MATERIALS SEPARATELY) ----
  with st.expander("📄 Header & Raw Material Details for Word Sheet"):
    st.markdown("**Document & Product Header**")
    h1, h2, h3 = st.columns(3)
    with h1:
      doc_date = st.text_input("Document Date", "02.12.2026")
      batch_no = st.text_input("Batch Number", "DLM260523")
    with h2:
      mfg_date = st.text_input("Product Mfg Date", "DEC. 2026")
      exp_date = st.text_input("Product Exp Date", "NOV. 2028")
    with h3:
      shelf_life = st.text_input("Shelf Life", "24 Months")
      mfg_lic = st.text_input("Mfg. Lic No.", "DD/217")

    st.markdown("---")
    st.markdown("**Raw Material Details (For Word Sheet Table)**")

    rm_cols = st.columns(2 + int(double_ceft) + int(double_sulb))
    col_idx = 0

    with rm_cols[col_idx]:
      st.markdown("**RM 1: Ceftriaxone Lot 1**")
      c1_name = st.text_input(
          "Name (Ceft 1)", "Ceftriaxone Sod. Sterile IP", key="c1_name"
      )
      c1_mfg = st.text_input(
          "Manufacturer (Ceft 1)", "Aurobindo Pharma Limited", key="c1_mfg"
      )
      c1_sap = st.text_input(
          "SAP Lot No. (Ceft 1)", "0000525098", key="c1_sap"
      )
      c1_mdate = st.text_input(
          "Mfg Date (Ceft 1)", "01.06.2026", key="c1_mdate"
      )
      c1_edate = st.text_input(
          "Exp Date (Ceft 1)", "31.05.2029", key="c1_edate"
      )
    col_idx += 1

    if double_ceft:
      with rm_cols[col_idx]:
        st.markdown("**RM 2: Ceftriaxone Lot 2**")
        c2_name = st.text_input(
            "Name (Ceft 2)", "Ceftriaxone Sod. Sterile IP", key="c2_name"
        )
        c2_mfg = st.text_input(
            "Manufacturer (Ceft 2)", "Aurobindo Pharma Limited", key="c2_mfg"
        )
        c2_sap = st.text_input(
            "SAP Lot No. (Ceft 2)", "0000525100", key="c2_sap"
        )
        c2_mdate = st.text_input(
            "Mfg Date (Ceft 2)", "01.06.2026", key="c2_mdate"
        )
        c2_edate = st.text_input(
            "Exp Date (Ceft 2)", "31.05.2029", key="c2_edate"
        )
      col_idx += 1

    with rm_cols[col_idx]:
      st.markdown("**RM: Sulbactam Lot 1**")
      s1_name = st.text_input(
          "Name (Sulb 1)", "Sulbactam Sod. Sterile IP", key="s1_name"
      )
      s1_mfg = st.text_input(
          "Manufacturer (Sulb 1)",
          "Vartika Chemicals and Pharmaceuticals",
          key="s1_mfg",
      )
      s1_sap = st.text_input(
          "SAP Lot No. (Sulb 1)", "0000549146", key="s1_sap"
      )
      s1_mdate = st.text_input(
          "Mfg Date (Sulb 1)", "01.10.2026", key="s1_mdate"
      )
      s1_edate = st.text_input(
          "Exp Date (Sulb 1)", "30.09.2029", key="s1_edate"
      )
    col_idx += 1

    if double_sulb:
      with rm_cols[col_idx]:
        st.markdown("**RM: Sulbactam Lot 2**")
        s2_name = st.text_input(
            "Name (Sulb 2)", "Sulbactam Sod. Sterile IP", key="s2_name"
        )
        s2_mfg = st.text_input(
            "Manufacturer (Sulb 2)",
            "Vartika Chemicals and Pharmaceuticals",
            key="s2_mfg",
        )
        s2_sap = st.text_input(
            "SAP Lot No. (Sulb 2)", "0000549147", key="s2_sap"
        )
        s2_mdate = st.text_input(
            "Mfg Date (Sulb 2)", "01.10.2026", key="s2_mdate"
        )
        s2_edate = st.text_input(
            "Exp Date (Sulb 2)", "30.09.2029", key="s2_edate"
        )

  rm_list = [{
      "name": c1_name,
      "mfg": c1_mfg,
      "sap": c1_sap,
      "mfg_date": c1_mdate,
      "exp_date": c1_edate,
      "potency": c1_pot,
      "strength": c_strength,
      "kg": c1_kg,
      "fill": c1_fill,
  }]
  if double_ceft:
    rm_list.append({
        "name": c2_name,
        "mfg": c2_mfg,
        "sap": c2_sap,
        "mfg_date": c2_mdate,
        "exp_date": c2_edate,
        "potency": c2_pot,
        "strength": c_strength,
        "kg": c2_kg,
        "fill": c2_fill,
    })
  rm_list.append({
      "name": s1_name,
      "mfg": s1_mfg,
      "sap": s1_sap,
      "mfg_date": s1_mdate,
      "exp_date": s1_edate,
      "potency": s1_pot,
      "strength": s_strength,
      "kg": s1_kg,
      "fill": s1_fill,
  })
  if double_sulb:
    rm_list.append({
        "name": s2_name,
        "mfg": s2_mfg,
        "sap": s2_sap,
        "mfg_date": s2_mdate,
        "exp_date": s2_edate,
        "potency": s2_pot,
        "strength": s_strength,
        "kg": s2_kg,
        "fill": s2_fill,
    })

  word_data = {
      "sop_no": "A/DL/QA/027",
      "format_no": "F/A/DL/QA/027/01-09",
      "eff_date": "25.09.2026",
      "doc_date": doc_date,
      "product_name": "Monocef-SB 1.5 g",
      "generic_name": "Ceftriaxone and Sulbactam for Injection IP",
      "batch_no": batch_no,
      "shelf_life": shelf_life,
      "strength_display": f"{c_strength + s_strength:.0f}",
      "mfg_date": mfg_date,
      "exp_date": exp_date,
      "mfg_lic": mfg_lic,
      "total_kg": total_kg,
      "vials": total_vials,
      "range_pct": range_pct,
      "min_fill": min_fill,
      "target_fill": final_fill_mg,
      "max_fill": max_fill,
  }
  doc_buf = generate_word_doc(word_data, rm_list)
  st.download_button(
      "📥 Download Word Sheet (.docx)",
      doc_buf,
      f"Batch_Calculation_{batch_no}.docx",
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  )
