# excel-automation-showcase

Portfolio showcase of **13 commercial Excel tools** I designed and listed on digital marketplaces (Gumroad & Shopee), paired with **1 free Lite Excel template** and **open Python (`openpyxl`) automation scripts**.

> Paid commercial Excel workbooks are **not** distributed in this repository.

---

## 1. What It Is

- **Catalog of 13 commercial Excel products** spanning personal finance, productivity, content planning, and Taiwan retail investing.
- **1 free Lite template** (`samples/lite_budget_tracker.xlsx`) generated reproducibly via Python.
- **2 reusable automation utilities** for merging worksheets and cleaning messy Excel exports.

### Catalog Snapshot (Screenshots Placeholder)

| # | Product Name | Focus Area |
| --- | --- | --- |
| 01 | 旅遊行程預算表 | Travel budget & daily itinerary tracking |
| 05 | Threads 內容行事曆 | Content planning & publishing cadence |
| 10 | 目標複利試算 | Compound-growth goal calculator |
| 12 | 財報一頁通 | One-page financial statement dashboard |
| 13 | 台股抽籤試算 | Taiwan stock IPO subscription tracker |
| ... | *(Add remaining titles & screenshots under `assets/`)* | — |

## 2. What I Built

- Designed all 13 Excel templates with dynamic formulas, summaries, and consistent visual layouts.
- Wrote Python (`openpyxl`) scripts for programmatic template generation, multi-sheet merging, and data cleaning.

## 3. Tech Stack

- **Microsoft Excel** (dynamic formulas, `SUMIF`, structured summary sheets)
- **Python 3.10+** & **`openpyxl`**

## 4. How to Run

```bash
pip install -r requirements.txt

# Generate the free Lite template
python scripts/generate_lite_template.py

# Merge all tabs of a workbook
python scripts/merge_worksheets.py --input path/to/raw.xlsx --output merged.xlsx

# Clean whitespace, numeric strings, and duplicate rows
python scripts/clean_dirty_data.py --input path/to/dirty.xlsx --output cleaned.xlsx
```

*Add product showcase screenshots under `assets/` and link your Gumroad storefront here.*
