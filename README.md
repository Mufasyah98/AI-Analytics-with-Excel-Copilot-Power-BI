# AI-Powered Data Analytics & Interactive Reporting with Excel, Microsoft Copilot & Power BI

Complete training materials for a 2-day (14-hour) hands-on course for non-technical business users. One realistic case study runs through every module, so the Excel answers from Day 1 can be reconciled with the Power BI model built on Day 2.

| | |
|---|---|
| **Duration** | 2 days · 14 hours |
| **Level** | Beginner to intermediate business users |
| **Language** | English |
| **Trainer** | Fakhrul Syahmi – Data Analytics & Data Science Consultant · Certified Trainer · AI & Automation Specialist |
| **Case study** | Nexa Office Supplies Sdn Bhd (NOS) – fictional company, synthetic data |

---

## Repository contents

```
AI_Analytics_Excel_Copilot_PowerBI/
├── 01_Manual/
│   ├── AI_Analytics_Excel_Copilot_PowerBI_Participant_Manual.docx   # editable source (111 pages)
│   └── AI_Analytics_Excel_Copilot_PowerBI_Participant_Manual.pdf    # participant version
├── 02_Excel_Workbooks/
│   ├── 01_NOS_Excel_Training_Dataset.xlsx    # case-study data incl. deliberate data-quality issues
│   ├── 02_NOS_Excel_Exercise_Workbook.xlsx   # one sheet per exercise (M1–M5)
│   └── 03_NOS_Excel_Answer_Workbook.xlsx     # completed solutions
├── 03_PowerBI/
│   ├── NOS_Sales_Analytics_Completed.pbix    # finished report: 4 pages, 20 measures, 7 relationships
│   ├── PBIP_Project/                         # same report as a Power BI Project (TMDL + PBIR, Git-friendly)
│   └── PowerBI_Training_Dataset/
│       ├── NOS_Sales_2024.xlsx               # raw ERP export (title rows, duplicates, nulls…)
│       ├── NOS_Sales_2025.xlsx
│       └── NOS_Master_Data.xlsx              # Products, Customers, Salespersons, Regions, Targets
├── 04_Copilot_Prompt_Library/
│   └── NOS_Copilot_Prompt_Library.xlsx       # 12 Excel + 12 Power BI prompts with validation
└── 05_Slides/
    ├── AI_Analytics_Excel_Copilot_PowerBI_Slides.pptx   # 84 slides with speaker notes
    └── AI_Analytics_Excel_Copilot_PowerBI_Slides.pdf
```

## Course outline

| Day | Module | Topics |
|---|---|---|
| 1 | **M1** Excel for Modern Data Work | Excel Tables, structured references, calculated columns, Total Row |
| 1 | **M2** Data Cleaning and Preparation | Data-quality dimensions, Remove Duplicates, TRIM / CLEAN / PROPER, DATE, VALUE, control totals |
| 1 | **M3** Core Excel Functions | VLOOKUP, XLOOKUP, IF, IFS, SUMIFS, COUNTIFS, UNIQUE, SORT, FILTER |
| 1 | **M4** PivotTables and Management Reporting | Show Values As, grouping, slicers, timeline, PivotChart |
| 1 | **M5** Copilot with Excel | Copilot offerings, prompt structure, validation, prompt log |
| 2 | **M6** Introduction to Power BI | Ecosystem, report vs dashboard, Desktop tour, Get data |
| 2 | **M7** Power Query | Profiling, Append, Merge, Split, custom/conditional columns, M code, parameters |
| 2 | **M8** Data Modelling and DAX | Star schema, relationships, calendar table, measures, CALCULATE, time intelligence, DAX query view |
| 2 | **M9** Interactive Dashboards and Reports | Visual selection, slicers, drill-down, drill-through, interactions, design |
| 2 | **M10** Copilot with Power BI and Wrap-up | Capabilities, prerequisites, prompts, validation, assessment |

Every module in the manual follows the same 14 parts: introduction, objectives, concepts, business relevance, terminology, step-by-step instructions, screenshots, worked examples, guided exercise, independent practice, expected results, troubleshooting, best practices and key takeaways.

**End-to-end workflow:** Excel → Power Query → Data Model → DAX → Report → Copilot → Insights

## Getting started

### Requirements

- **Microsoft Excel for Microsoft 365** (Windows recommended) – dynamic arrays (FILTER, SORT, UNIQUE) and XLOOKUP are required.
- **Power BI Desktop** – screenshots use version 2.160 (December 2026). Free download from the Microsoft Store.
- **Optional – Copilot in Excel:** a Microsoft 365 Copilot licence.
- **Optional – Copilot in Power BI:** a workspace on paid **Fabric F2+** or **Power BI Premium P1+** capacity, with the Copilot tenant settings enabled by your administrator. A Pro or PPU licence alone is not enough.

### Open the Power BI report

The `.pbix` reads its source files through a **DataFolder** parameter that still points to the author's machine. After cloning:

1. Open `03_PowerBI/NOS_Sales_Analytics_Completed.pbix` in Power BI Desktop.
2. Go to **Home › Transform data › Edit parameters**.
3. Set **DataFolder** to the full path of your local `03_PowerBI/PowerBI_Training_Dataset` folder (no trailing backslash).
4. Click **OK › Apply changes**.

To work with the Power BI Project instead, open `03_PowerBI/PBIP_Project/NOS_Sales_Analytics.pbip` and change the same parameter.

## The case study

Nexa Office Supplies Sdn Bhd is a fictional Malaysian office-supplies distributor:

- 5 regions, 10 salespersons, 20 products in 4 categories, 50 customers in 4 segments
- 2,402 clean order lines from January 2024 to December 2025, 3 sales channels
- Monthly sales targets per region for 2024 and 2025

The raw files deliberately contain real-world problems: extra and non-breaking spaces, inconsistent capitals, region spelling variants, dates and prices stored as text, missing keys, incomplete orders, duplicate rows, ERP title rows and combined fields.

### Reference results (2025)

Use these to check your own work. Excel (M3/M4) and Power BI (M8/M9) must give the same numbers.

| Measure | Value |
|---|---|
| Total sales | RM 3,993,084.60 (+2.1% vs 2024) |
| Gross profit / margin | RM 1,219,061.90 / 30.53% |
| Orders / active customers | 1,229 / 50 |
| Sales target / achievement | RM 4,193,000 / 95.2% |
| Regions below target | Central 92.5%, East Malaysia 72.7% |

## Testing and known limitations

| Item | Status |
|---|---|
| Excel exercises (M1–M4) | All formulas and PivotTables built and recalculated in Excel; results match the manual |
| Power Query and DAX | Refreshed in Power BI Desktop; 2,402 rows, merge 2,402 of 2,402; DAX query results match Excel |
| Copilot in Excel | Prompts 1, 2 and 4 run live; others validated against formulas only. Output can differ between runs |
| Copilot in Power BI | **Not demonstrated** – no Copilot-capable (F2+/P1+) workspace was available. Capabilities are described from Microsoft documentation; prompt answers were verified in the model |
| Power BI Service, dashboards, Mobile | Explained from Microsoft documentation; not captured |

Copilot features and licensing change frequently. The facts in the manual were checked against Microsoft Learn in December 2026, and links are listed in the manual's References section.

## Data and screenshots

All company, customer and people names are fictional, and all data is synthetic. Screenshots were captured from Excel and Power BI Desktop using this dataset, with account details masked. No external images are used.

## Copyright and contact

© 2026 Mufasyah Consultant. All rights reserved. These materials were prepared for training delivered through IPA Training Sdn Bhd. Contact the author before reusing or redistributing them.

**Fakhrul Syahmi** · mufasyahcons@gmail.com
