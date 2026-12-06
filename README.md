# Lê Thị Thanh Mai — Sales Operations & Data Portfolio

Live site: https://maileac.github.io/mai-sales-ops-portfolio/

An interactive, static-deployable Sales Admin / Data Operations portfolio: two real case studies first, then an Excel + pipeline + dashboard demo that shows the same skills in motion.

## Sections

1. **Hero (`index.html`, `js/main.js`)** — Swiss Editorial light interface, Be Vietnam Pro / JetBrains Mono, one data chart computed live from `OPS_DATA` (not hardcoded), GSAP entrance choreography (respects `prefers-reduced-motion`).
2. **Kinh nghiệm thực tế / Case Studies (`index.html`)** — Two real jobs (Xometry, Cennos), each with context → problem → how it was actually handled → tools used, written only from verified CV facts, zero invented metrics. Sisan is listed as supporting experience, not a third case study.
3. **Luồng xử lý 5 bước (`js/pipeline.js`)** — 5-stage executable pipeline (Raw → Clean → Dedupe/Suggest → Reconcile → Report) run on the real sample dataset, with stage diffs and a Play Walkthrough mode. A blank ETA/owner the pipeline suggests is tagged **"cần xác nhận thủ công"** and never silently counted as resolved — the clean/pending/error split is always three real buckets, not a 100% claim.
4. **Excel Lab (`js/excel-lab.js`, `js/data.js`)** — 3 linked interactive sheets (`PO_Order_Reconciliation`, editable `SKU_Master`, dynamic `Pivot_Summary`): clickable cells with a live formula bar (`XLOOKUP`, variance calc, `COUNTIF` duplicate gate), Trim/Dedupe/Suggest-missing/Clean-all/Reset, search, status filter, live-editable quote prices, CSV export.
5. **Dashboard (`js/dashboard.js`)** — Apache ECharts, synced live with Excel Lab, Q4 2025 synthetic baseline comparison, channel/status filters, click-to-drill-down, computed insights.
6. **Contact** — Zalo, email, phone, LinkedIn, GitHub.

## Synthetic Data Notice

All records in the Excel Lab, Pipeline, Dashboard and the downloadable sample workbook (`templates/01_Sales_KPI_Performance_Workbook.xlsx`) are clearly labeled synthetic demonstration data — zero confidential employer data. The other three workbooks in `templates/` were built as Excel-skill exercises alongside this project; they are kept in the repo as supporting drafts but are **not linked from the live page** so they can't be mistaken for an actual past job function. Verified work history (Xometry, Cennos, Sisan) lives only in the Case Studies section and the CV, and is never mixed with the synthetic dataset above.

## Open-Source Libraries & Attribution

- **[Apache ECharts 5.5.1](https://echarts.apache.org/)** — Apache-2.0 License (interactive charts and drill-down visualizations)
- **[GSAP 3.12.5 & ScrollTrigger](https://gsap.com/)** — Standard GSAP License (scroll reveals, counters, and motion choreography)
- **Google Fonts** (`Be Vietnam Pro`, `JetBrains Mono`) — SIL Open Font License 1.1
