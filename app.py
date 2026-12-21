# SRS-MONOCEF1g — Batch Creation Calculation Sheet

A Streamlit web application that automates batch creation calculations for sterile injectable formulations (**Single API** and **2:1 Blended Products**) based on raw material potency and batch quantity.

## Supported Formulations
1. **Single Product:** Monocef 1 g (Ceftriaxone for Injection IP 1 g)
2. **Blended Product (2:1 Ratio):** Ceftriaxone 1000 mg + Sulbactam 500 mg

---

## Calculation & Rounding Rules

### 1. Single Product (Ceftriaxone 1000 mg)
* **Fill Weight per Vial (mg):** `(Strength in mg × 1000) / Potency (mcg/mg)` — rounded to **3 decimal places**.
* **Theoretical Vials:** `(Batch Size in Kg × 1,000,000) / Fill Weight (mg)` — rounded to the nearest **natural number**.
* **Min & Max Fill Weight (mg):** `Fill Weight ± Range %` (default `± 2.0%`) — rounded to **3 decimal places**.

### 2. Blended Product (Ceftriaxone 1000 mg + Sulbactam 500 mg)
* **Ceftriaxone Fill Weight (mg):** `(1000 × 1000) / Ceftriaxone Potency` — rounded to **3 decimal places**.
* **Theoretical Vials:** `(Ceftriaxone Kg × 1,000,000) / Ceftriaxone Fill Weight` — rounded to the nearest **natural number**.
* **Sulbactam Fill Weight (mg):** `(500 × 1000) / Sulbactam Potency` — rounded to **3 decimal places**.
* **Sulbactam Qty Required (Kg):** `(Theoretical Vials × Sulbactam Fill Weight) / 1,000,000` — rounded to **3 decimal places**.
* **Total Blend Weight (Kg):** `Ceftriaxone Kg + Sulbactam Kg` — rounded to **3 decimal places**.
* **Final Combined Fill Weight (mg):** `(Total Blend Weight Kg × 1,000,000) / Theoretical Vials` — rounded to **3 decimal places**.
* **Min & Max Fill Weight (mg):** `Final Fill Weight ± Range %` — rounded to **3 decimal places**.

---

## Live Web App
Access the deployed app directly via Streamlit Cloud (replace with your live URL if needed):
* `https://srs-monocef1g-vnqofpq52ahqs2gueq3xwa.streamlit.app`

## Run Locally
1. Install dependencies:
   ```bash
   pip install -r requirements.txt
