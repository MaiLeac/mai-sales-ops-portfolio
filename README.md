# Lê Thị Thanh Mai — Business Operations, Data & AI Systems Portfolio

Live website: https://maileac.github.io/mai-sales-ops-portfolio/

> **Agent & Repo Rules:** See [AGENTS.md](AGENTS.md) for workspace paths, asset rules, and verification checks.

## Architecture & Narrative Structure

Dual-Tone Editorial Narrative built for recruiters across **Business / Sales Operations, Data & Finance Analysis, QA / Testing, and AI-Assisted Workflows**:

1. **Signature Hero** — Editorial positioning at the intersection of operations, data, and B2B systems, paired with a live ECharts exception-separation signal computed from `OPS_DATA`.
2. **01 · Professional Experience (`js/experience.js`)** — Interactive timeline & 6-part casebook covering verified roles:
   - **Xometry** (`12/2024 – 04/2026`, Full-time · Remote): Order Processing & System Support (Salesforce CRM, ERP, direct SAP exposure, SLA tickets, PO discrepancy resolution, English B2B communication).
   - **Cennos / Wayfair** (`05/2021 – 11/2024`, Full-time · Remote): Product Data Operations (SKU QA, Wayfair Partner Home uploads, large Excel datasets, cleaning, splitting/merging, XLOOKUP & Pivot Tables).
   - **Sisan** (`02/2022 – 07/2025`, Part-time / Flexible · Hybrid, Hanoi): Supplementary Operations Coordinator experience (contractor/maintenance scheduling, expense & service voucher tracking).
   - **Học viện Tài chính** (`2018 – 2022`): Bachelor of Accounting foundation.
3. **02 · Selected Case Studies** — Clearly separates anonymized experience-backed workflows (Xometry & Cennos), real personal QA project (**Flow Scout Core**: 10 patterns `PAT-01..PAT-10`, JSON bug schema, TypeScript/Playwright `bug-hunter`, 5/5 uTest Academy Approved test cases), and an independent synthetic simulation with benchmarked run counts.
4. **03 · Excel Lab & Data Quality Inspector (`js/excel-lab.js`)** — 3 linked sheets (`Đối_soát_PO`, editable `SKU_Master`, dynamic `Pivot_Tổng_hợp`), clickable `fx` formula bar, Vietnamese accent-insensitive search, CSV export, and a live DQA Inspector panel.
5. **04 · Operational Intelligence (`js/pipeline.js`, `js/dashboard.js`)** — 5-step Exception Control Pipeline (`Tiếp nhận thô → Auto-correct → Auto-match → Exception Hold → Báo cáo phân tách`) and live-synced ECharts Dashboard with click-to-drill-down.
6. **05 · Skills, CV PDF & Contact** — Evidence-based skills matrix, downloadable CV PDF (`assets/CV_Le_Thi_Thanh_Mai_Sales_Support.pdf`), downloadable sample `.xlsx` (`templates/01_Sales_KPI_Performance_Workbook.xlsx`), Zalo & email contact.

## Operational & Data Honesty Rules

- **Auto-correct vs. Exception Hold:** Only deterministic formatting fixes (`TRIM`, case normalization) and exact duplicate PO removals run automatically. Records missing `ETA_Date`, missing `Owner`, or carrying price/SKU discrepancies remain explicitly in **`Exception Hold`** (`Chờ xác minh`) until manually verified — missing operational dates or owners are never fabricated.
- **No Fabricated Achievements:** Synthetic datasets (`js/data.js`, `templates/`) are clearly labeled as demonstration data and contain zero confidential employer data or invented performance percentages.

## Open-Source Libraries & Attribution

- **[Apache ECharts 5.5.1](https://echarts.apache.org/)** — Apache-2.0 License
- **[GSAP 3.12.5 & ScrollTrigger](https://gsap.com/)** — Standard GSAP License
- **[Be Vietnam Pro & JetBrains Mono](https://fonts.google.com/)** — SIL Open Font License 1.1
