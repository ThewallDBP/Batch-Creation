import streamlit as st

st.set_page_config(
    page_title="Batch Creation Calculator", page_icon="💊", layout="centered"
)

st.title("💊 Batch Creation Calculation Sheet")

# Mode selector: Single API vs Blended Product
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

  # Single API Calculations
  fill_weight_mg = round((strength_mg * 1000) / potency_mcg_mg, 3)
  exact_vials = (batch_size_kg * 1000 * 1000) / fill_weight_mg
  theoretical_vials = round(exact_vials)

  min_weight_mg = round(fill_weight_mg * (1 - (range_percent / 100)), 3)
  max_weight_mg = round(fill_weight_mg * (1 + (range_percent / 100)), 3)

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

  # Step 1: Ceftriaxone Fill Weight & Theoretical Vials
  ceft_fill_mg = round((ceft_strength * 1000) / ceft_potency, 3)
  exact_vials = (ceft_kg * 1000 * 1000) / ceft_fill_mg
  total_vials = round(exact_vials)

  # Step 2: Sulbactam Fill Weight & Required Kg
  sulb_fill_mg = round((sulb_strength * 1000) / sulb_potency, 3)
  sulb_kg = round((total_vials * sulb_fill_mg) / (1000 * 1000), 3)

  # Step 3: Total Blend Weight & Final Combined Fill Weight
  total_weight_kg = round(ceft_kg + sulb_kg, 3)
  final_fill_mg = round((total_weight_kg * 1000 * 1000) / total_vials, 3)

  # Step 4: Min & Max Range
  min_fill_mg = round(final_fill_mg * (1 - (range_percent / 100)), 3)
  max_fill_mg = round(final_fill_mg * (1 + (range_percent / 100)), 3)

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

  st.caption(
      f"Exact unrounded vials from Ceftriaxone: {exact_vials:,.2f} | Sum of"
      f" individual rounded fill weights: {ceft_fill_mg + sulb_fill_mg:.3f} mg"
  )
