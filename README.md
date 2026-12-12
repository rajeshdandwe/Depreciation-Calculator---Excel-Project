# Depreciation Calculator Project: Straight Line Method (SLM) vs. Diminishing Balance Method (DBM)

An Excel financial modeling project built to calculate, schedule, and compare asset depreciation over a 10-year useful life using both the **Straight Line Method (SLM)** and the **Diminishing Balance Method (DBM)**.

---

## Project Overview

This workbook evaluates how an asset depreciates over **10 years** from an initial total asset price of **500,000** down to a scrap/salvage value of **50,000**. It compares a constant annual write-off under SLM against an accelerated write-off under DBM, including year-by-year depreciation amounts, remaining book values, and annual differences.

### Key Inputs & Assumptions

| Parameter | Value | Notes |
| :--- | :---: | :--- |
| **Base Asset Cost** | 450,000 | Initial asset purchase cost |
| **Additional Asset Cost** | 50,000 | Additional capitalization cost |
| **Total Asset Price** | 500,000 | Sum of base cost and additional cost |
| **Scrap Value** | 50,000 | Estimated salvage value at the end of Year 10 |
| **Estimated Life Span** | 10 years | Useful life period modeled in the schedule |

---

## Summary of Results

* **Straight Line Method (SLM):**
  * **Annual Depreciation:** 45,000 per year (using `SLN`)
  * **Annual Depreciation Rate:** 9.00%
  * **Total Depreciation (10 Years):** 450,000
  * **Ending Book Value (Year 10):** 50,000
* **Diminishing Balance Method (DBM):**
  * **Annual Depreciation Rate:** ~20.57% (`1 - (Scrap / Cost)^(1 / Life)`)
  * **Year 1 Depreciation:** 102,835.88 (Ending Book Value: 397,164.12)
  * **Year 10 Depreciation:** 12,946.27 (Ending Book Value: 50,000.00)
* **SLM vs. DBM Comparison Insight:**
  * DBM writes off more value than SLM in **Years 1–4** (peaking at a **+57,835.88** difference in Year 1), then writes off less than SLM from **Years 5–10** (reaching **−32,053.73** in Year 10), while both methods converge at the **50,000** scrap value at the end of Year 10.

---

## Year-by-Year Comparison Schedule (Years 1–10)

| Year | DBM Depreciation | DBM Book Value | SLM Depreciation | SLM Book Value | Difference (DBM − SLM) |
| :---: | :---: | :---: | :---: | :---: | :---: |
| **1** | 102,835.88 | 397,164.12 | 45,000.00 | 455,000.00 | +57,835.88 |
| **2** | 81,685.45 | 315,478.67 | 45,000.00 | 410,000.00 | +36,685.45 |
| **3** | 64,885.06 | 250,593.62 | 45,000.00 | 365,000.00 | +19,885.06 |
| **4** | 51,540.03 | 199,053.59 | 45,000.00 | 320,000.00 | +6,540.03 |
| **5** | 40,939.70 | 158,113.88 | 45,000.00 | 275,000.00 | −4,060.30 |
| **6** | 32,519.56 | 125,594.32 | 45,000.00 | 230,000.00 | −12,480.44 |
| **7** | 25,831.21 | 99,763.12 | 45,000.00 | 185,000.00 | −19,168.79 |
| **8** | 20,518.46 | 79,244.66 | 45,000.00 | 140,000.00 | −24,481.54 |
| **9** | 16,298.39 | 62,946.27 | 45,000.00 | 95,000.00 | −28,701.61 |
| **10** | 12,946.27 | 50,000.00 | 45,000.00 | 50,000.00 | −32,053.73 |

---

## Excel Formulas & Workbook Structure

* **Straight Line Annual Depreciation:** `=IF(D8="", "", SLN($D$8,$D$9,$D$10))`
* **Straight Line Depreciation %:** `=IFERROR(D11/D8,"")`
* **Diminishing Balance Rate:** `=IF(D20="","",1-(D21/D20)^(1/D22))`
* **Side-by-Side Comparison Columns:**
  * **SLM Depreciation:** `=$D$11`
  * **SLM Book Value:** `=$D$8-$D$11*B26`
  * **Difference (DBM − SLM):** `=C26-E26` *(or `=C26-$D$11`)*
* **Error Handling:** Uses `IF` and `IFERROR` functions to keep calculated cells clean when inputs are blank.
* **Visualization:** Line chart comparing book values over time titled **"Book Value: SLM vs Diminishing Balance"**.

---

## Repository Contents

* `Project-1(Depreciation-Calculator-Excel).xlsx` — Excel workbook containing inputs, SLM & DBM calculations, year-by-year schedule, side-by-side comparison, and book value chart.
* Project Report — Written summary explaining methodology, formulas, comparison table, and visual results.

---

* **Author:** Rajesh Dandwe
