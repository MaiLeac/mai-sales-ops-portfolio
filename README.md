# Lê Thị Thanh Mai — Interactive Sales Operations & Data Portfolio

Live site: https://maileac.github.io/mai-sales-ops-portfolio/

An interactive, static-deployable data operations portfolio demonstrating practical Excel formulas, data cleaning, PO-vs-quote reconciliation, and operational analytics directly in the browser.

## Interactive Modules

1. **Hero: Data in Motion (`index.html`, `js/main.js`)**
   - Editorial dark data-product interface with animated Apache ECharts integrity telemetry, GSAP entrance choreography, subtle parallax backdrop, and animated counters (respecting `prefers-reduced-motion`).
2. **Excel Lab (`js/excel-lab.js`, `js/data.js`)**
   - 3 linked interactive sheets (`PO_Order_Reconciliation`, editable `SKU_Master`, dynamic `Pivot_Summary`).
   - Clickable spreadsheet cells with live Excel formula bar (`fx`) and precedent cell highlighting (`XLOOKUP`, variance calculations, `COUNTIF` duplicate gates).
   - Working actions: Trim & Normalize, Remove Duplicates, Resolve Missing Fields, Clean Full Dataset, Reset Raw, column sorting, search, status filtering, live editable Quote Prices in `SKU_Master`, and CSV export.
3. **Data Transformation Story (`js/pipeline.js`)**
   - 5-stage executable pipeline (`Raw Data → Cleaning → Validation → Reconciliation → Reporting`) with stage diffs, record-level before/after transformations, and Play Walkthrough mode.
4. **Operations Intelligence Dashboard (`js/dashboard.js`)**
   - Powered by Apache ECharts and synced live with Excel Lab changes.
   - Features Q4 2025 synthetic baseline comparison, channel/status filters, click-to-drill-down from chart bars into the order register, and computed analytical insights.
5. **Verified Professional Experience & Contact**
   - Strictly factual employment history for Xometry, Cennos / Wayfair, Sisan (verified operations coordination scope only), and Academy of Finance.

## Synthetic Data Notice

All records in the Excel Lab, Data Transformation Pipeline, Operations Intelligence Dashboard, and downloadable sample workbooks (`templates/`) use clearly labeled synthetic demonstration data. They contain zero confidential employer data and are strictly separated from verified work history.

## Open-Source Libraries & Attribution

- **[Apache ECharts 5.5.1](https://echarts.apache.org/)** — Apache-2.0 License (interactive charts and drill-down visualizations)
- **[GSAP 3.12.5 & ScrollTrigger](https://gsap.com/)** — Standard GSAP License (scroll reveals, counters, and motion choreography)
- **Google Fonts** (`Space Grotesk`, `Inter`, `JetBrains Mono`) — SIL Open Font License 1.1
