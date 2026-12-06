/**
 * Interactive Excel Lab Engine
 * ----------------------------
 * Real working spreadsheet experience with:
 * - Selectable cells + live Excel formula bar (fx) + precedent highlighting
 * - 3 linked sheets: PO_Order_Reconciliation, SKU_Master, Pivot_Summary
 * - Real cleaning actions: Trim/Normalize, Remove Duplicates, Resolve Missing, Raw vs Clean toggle
 * - Live XLOOKUP matching against editable SKU_Master prices + discrepancy detection
 * - Live sorting, search, status filtering, validation summary, and CSV export
 */

window.initExcelLab = function initExcelLab(onDatasetChange) {
  const {
    SKU_MASTER,
    RAW_ORDERS,
    titleCaseAccount,
    normalizeChannel,
    normalizeSku,
    cloneOrders,
    cloneMaster,
    evaluateRow,
  } = window.OPS_DATA;

  const state = {
    activeSheet: 'orders', // 'orders' | 'master' | 'pivot'
    orders: cloneOrders(RAW_ORDERS),
    master: cloneMaster(SKU_MASTER),
    flags: {
      trimmed: false,
      deduped: false,
      filledMissing: false,
      reconciledLookup: true,
    },
    fixedCells: new Set(), // "rowId:colKey"
    selected: { rowIdx: 2, colIdx: 7 }, // Default selected: Variance formula cell on first discrepancy row
    search: '',
    statusFilter: 'ALL',
    sortKey: 'po',
    sortDir: 'asc',
    pivotRowDim: 'region',
    pivotMetric: 'value',
    lastLog: 'Loaded 20 synthetic raw PO rows with seeded operational defects. Click any cell to inspect its Excel formula.',
  };

  const ORDER_COLS = [
    { letter: 'A', key: 'po',         label: 'PO_Number',   num: false },
    { letter: 'B', key: 'account',    label: 'Account',     num: false },
    { letter: 'C', key: 'channel',    label: 'Channel',     num: false },
    { letter: 'D', key: 'sku',        label: 'SKU_Code',    num: false },
    { letter: 'E', key: 'qty',        label: 'Qty',         num: true  },
    { letter: 'F', key: 'poPrice',    label: 'PO_Price',    num: true  },
    { letter: 'G', key: 'quotePrice', label: 'Quote_XLOOKUP', num: true, formula: true },
    { letter: 'H', key: 'variance',   label: 'Variance_$',  num: true, formula: true },
    { letter: 'I', key: 'etaDate',    label: 'ETA_Date',    num: false },
    { letter: 'J', key: 'owner',      label: 'Owner',       num: false },
    { letter: 'K', key: 'status',     label: 'Validation',  num: false, formula: true },
  ];

  const els = {
    gridWrap: document.getElementById('excelGridWrap'),
    cellRef: document.getElementById('formulaCellRef'),
    formulaText: document.getElementById('formulaText'),
    formulaHint: document.getElementById('formulaHint'),
    valPills: document.getElementById('excelValPills'),
    changelog: document.getElementById('excelChangelog'),
    sheetMeta: document.getElementById('excelSheetMeta'),
    searchInput: document.getElementById('labSearch'),
    statusSelect: document.getElementById('labStatusFilter'),
    btnTrim: document.getElementById('btnLabTrim'),
    btnDedup: document.getElementById('btnLabDedup'),
    btnFill: document.getElementById('btnLabFill'),
    btnCleanAll: document.getElementById('btnLabCleanAll'),
    btnReset: document.getElementById('btnLabReset'),
    btnExport: document.getElementById('btnLabExport'),
    sheetTabs: document.querySelectorAll('.sheet-tab'),
  };

  function getMasterMap() {
    const map = new Map();
    state.master.forEach(item => map.set(item.sku, item));
    return map;
  }

  function getEvaluatedRows() {
    const masterMap = getMasterMap();
    return state.orders.map(row => evaluateRow(row, state.orders, masterMap));
  }

  function getFilteredSortedRows(evaluated) {
    const q = state.search.trim().toLowerCase();
    let list = evaluated.filter(r => {
      if (state.statusFilter !== 'ALL' && r.status !== state.statusFilter) return false;
      if (!q) return true;
      return (
        r.po.toLowerCase().includes(q) ||
        r.account.toLowerCase().includes(q) ||
        r.sku.toLowerCase().includes(q) ||
        r.channel.toLowerCase().includes(q) ||
        r.region.toLowerCase().includes(q) ||
        r.issues.join(' ').toLowerCase().includes(q)
      );
    });

    const dir = state.sortDir === 'asc' ? 1 : -1;
    list.sort((a, b) => {
      const av = a[state.sortKey];
      const bv = b[state.sortKey];
      if (av === null || av === undefined) return 1;
      if (bv === null || bv === undefined) return -1;
      if (typeof av === 'number' && typeof bv === 'number') return (av - bv) * dir;
      return String(av).localeCompare(String(bv)) * dir;
    });
    return list;
  }

  function getFormulaDetails(row, rowNum, col) {
    const ref = `${col.letter}${rowNum}`;
    if (col.key === 'quotePrice') {
      return {
        ref,
        formula: `=XLOOKUP(D${rowNum}, SKU_Master!$A$2:$A$11, SKU_Master!$D$2:$D$11, "#SKU_NOT_FOUND")`,
        hint: 'Matches SKU against SKU_Master sheet',
        precedents: ['sku'],
      };
    }
    if (col.key === 'variance') {
      return {
        ref,
        formula: `=IF(ISNUMBER(G${rowNum}), ROUND((F${rowNum}-G${rowNum})*E${rowNum}, 2), "SKU_ERR")`,
        hint: 'Computes PO vs Quote total discrepancy',
        precedents: ['qty', 'poPrice', 'quotePrice'],
      };
    }
    if (col.key === 'status') {
      return {
        ref,
        formula: `=IF(COUNTIF($A$2:$A$${state.orders.length + 1},A${rowNum})>1,"DUPLICATE_PO",IF(ISNA(G${rowNum}),"SKU_ERR",IF(H${rowNum}<>0,"PRICE_DIFF",IF(OR(I${rowNum}="",J${rowNum}=""),"MISSING_FIELD","CLEAN"))))`,
        hint: 'Nested validation gate for ERP release',
        precedents: ['po', 'quotePrice', 'variance', 'etaDate', 'owner'],
      };
    }
    const rawVal = row[col.key];
    return {
      ref,
      formula: rawVal === '' || rawVal === null || rawVal === undefined ? '(blank)' : String(rawVal),
      hint: col.key === 'sku' ? 'Key column referenced by XLOOKUP' : 'Raw / cleaned input cell',
      precedents: [],
    };
  }

  function renderValidationSummary(evaluated) {
    const total = evaluated.length;
    const clean = evaluated.filter(r => r.status === 'CLEAN').length;
    const dups = evaluated.filter(r => r.isDuplicate).length;
    const missing = evaluated.filter(r => r.isMissing).length;
    const priceDiff = evaluated.filter(r => r.isPriceDiff).length;
    const skuMissing = evaluated.filter(r => r.isSkuMissing).length;
    const formatNoise = evaluated.filter(r => r.hasWhitespace).length;

    els.valPills.innerHTML = [
      `<span class="val-pill ok">Clean: ${clean}/${total}</span>`,
      `<span class="val-pill ${dups ? 'err' : 'ok'}">Duplicates: ${dups}</span>`,
      `<span class="val-pill ${priceDiff ? 'err' : 'ok'}">Price Diff: ${priceDiff}</span>`,
      `<span class="val-pill ${skuMissing ? 'err' : 'ok'}">Unmapped SKU: ${skuMissing}</span>`,
      `<span class="val-pill ${missing ? 'warn' : 'ok'}">Missing Fields: ${missing}</span>`,
      `<span class="val-pill ${formatNoise ? 'warn' : 'ok'}">Format Noise: ${formatNoise}</span>`,
    ].join('');

    els.changelog.textContent = state.lastLog;

    // Update toolbar active states
    els.btnTrim.classList.toggle('applied', state.flags.trimmed);
    els.btnDedup.classList.toggle('applied', state.flags.deduped);
    els.btnFill.classList.toggle('applied', state.flags.filledMissing);
  }

  function formatCurrency(val) {
    if (val === null || val === undefined) return '#N/A';
    const sign = val < 0 ? '-' : '';
    return `${sign}$${Math.abs(val).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  }

  function renderOrdersSheet(evaluated) {
    const rows = getFilteredSortedRows(evaluated);
    if (state.selected.rowIdx >= rows.length) state.selected.rowIdx = Math.max(0, rows.length - 1);

    const activeRow = rows[state.selected.rowIdx];
    const activeCol = ORDER_COLS[state.selected.colIdx] || ORDER_COLS[0];
    let precedentCols = [];

    if (activeRow) {
      const fd = getFormulaDetails(activeRow, state.selected.rowIdx + 2, activeCol);
      els.cellRef.textContent = fd.ref;
      els.formulaText.textContent = fd.formula;
      els.formulaHint.textContent = fd.hint;
      precedentCols = fd.precedents;
    } else {
      els.cellRef.textContent = 'A1';
      els.formulaText.textContent = 'No rows match current filter';
      els.formulaHint.textContent = 'Clear search or status filter';
    }

    const headCells = ORDER_COLS.map(c => {
      const sortArrow = state.sortKey === c.key ? (state.sortDir === 'asc' ? ' ▲' : ' ▼') : '';
      return `
        <th>
          <span class="col-letter">${c.letter}</span>
          <button type="button" class="th-btn" data-sort="${c.key}">
            <span>${c.label}</span>
            <span class="mono">${sortArrow}</span>
          </button>
        </th>`;
    }).join('');

    const bodyRows = rows.map((row, rIdx) => {
      const rowNum = rIdx + 2;
      const isSelectedRow = rIdx === state.selected.rowIdx;
      const tds = ORDER_COLS.map((col, cIdx) => {
        const classes = [];
        if (col.num) classes.push('num');
        if (isSelectedRow && cIdx === state.selected.colIdx) classes.push('cell-selected');
        else if (isSelectedRow && precedentCols.includes(col.key)) classes.push('cell-precedent');

        const cellFixKey = `${row.id}:${col.key}`;
        if (state.fixedCells.has(cellFixKey)) classes.push('cell-fixed');

        // Semantic defect highlighting
        if (col.key === 'po' && row.isDuplicate) classes.push('cell-error');
        if ((col.key === 'sku' || col.key === 'account' || col.key === 'channel') && row.hasWhitespace) classes.push('cell-warn');
        if (col.key === 'sku' && row.isSkuMissing) classes.push('cell-error');
        if (col.key === 'quotePrice' && row.isSkuMissing) classes.push('cell-error');
        if (col.key === 'variance' && row.isPriceDiff) classes.push('cell-error');
        if ((col.key === 'etaDate' || col.key === 'owner') && !row[col.key]) classes.push('cell-warn');

        let display = '';
        if (col.key === 'poPrice' || col.key === 'quotePrice') {
          display = formatCurrency(row[col.key]);
        } else if (col.key === 'variance') {
          if (row.variance === null) display = 'SKU_ERR';
          else if (Math.abs(row.variance) < 0.01) display = '$0.00';
          else display = `${row.variance > 0 ? '+' : ''}${formatCurrency(row.variance)}`;
        } else if (col.key === 'status') {
          const badgeCls = row.status === 'CLEAN' ? 'clean' : (row.status === 'WARNING' ? 'warn' : 'err');
          const label = row.issues.length ? row.issues[0] : 'CLEAN';
          display = `<span class="status-chip ${badgeCls}">${label}</span>`;
        } else if (col.key === 'etaDate' || col.key === 'owner') {
          display = row[col.key] ? row[col.key] : '<span style="color:#fbbf24;font-family:var(--font-mono)">[MISSING]</span>';
        } else {
          display = String(row[col.key]).replace(/ /g, ch => ch);
        }

        return `<td class="${classes.join(' ')}" data-r="${rIdx}" data-c="${cIdx}">${display}</td>`;
      }).join('');

      return `<tr class="${row.isDuplicate ? 'row-dup' : ''}">
        <td class="row-num">${rowNum}</td>
        ${tds}
      </tr>`;
    }).join('') || `<tr><td colspan="${ORDER_COLS.length + 1}" style="text-align:center;padding:24px;color:var(--ink-3)">No rows match your filter criteria.</td></tr>`;

    els.gridWrap.innerHTML = `
      <table class="sheet-table" aria-label="PO Order Reconciliation Spreadsheet">
        <thead>
          <tr>
            <th style="width:40px"><span class="col-letter">#</span><div style="padding:8px 0;text-align:center">1</div></th>
            ${headCells}
          </tr>
        </thead>
        <tbody>${bodyRows}</tbody>
      </table>
    `;

    els.sheetMeta.textContent = `Showing ${rows.length} of ${evaluated.length} rows · Synthetic Demo Dataset`;

    // Bind cell click + column sort
    els.gridWrap.querySelectorAll('td[data-r]').forEach(td => {
      td.addEventListener('click', () => {
        state.selected = { rowIdx: Number(td.dataset.r), colIdx: Number(td.dataset.c) };
        render();
      });
    });

    els.gridWrap.querySelectorAll('button[data-sort]').forEach(btn => {
      btn.addEventListener('click', () => {
        const key = btn.dataset.sort;
        if (state.sortKey === key) state.sortDir = state.sortDir === 'asc' ? 'desc' : 'asc';
        else { state.sortKey = key; state.sortDir = 'asc'; }
        render();
      });
    });
  }

  function renderMasterSheet() {
    els.cellRef.textContent = 'SKU_Master';
    els.formulaText.textContent = 'Reference Dataset B — Edit any Quote_Price below to watch PO_Order_Reconciliation & Pivot recalculate live';
    els.formulaHint.textContent = '10 active SKUs';

    const rowsHtml = state.master.map((item, idx) => `
      <tr>
        <td class="row-num">${idx + 2}</td>
        <td class="mono" style="color:var(--cyan)">${item.sku}</td>
        <td>${item.name}</td>
        <td>${item.category}</td>
        <td class="num">
          <input
            type="number"
            step="0.5"
            min="1"
            class="inline-price-input"
            aria-label="Quote price for ${item.sku}"
            data-sku="${item.sku}"
            value="${item.quotePrice.toFixed(2)}"
          />
        </td>
        <td class="num">${item.stdLeadDays} days</td>
        <td><span class="status-chip clean">${item.status}</span></td>
      </tr>
    `).join('');

    els.gridWrap.innerHTML = `
      <table class="sheet-table" style="min-width:720px" aria-label="SKU Master Reference Catalog">
        <thead>
          <tr>
            <th style="width:40px"><span class="col-letter">#</span><div style="padding:8px 0;text-align:center">1</div></th>
            <th><span class="col-letter">A</span><div class="th-btn">SKU_Code</div></th>
            <th><span class="col-letter">B</span><div class="th-btn">Part_Description</div></th>
            <th><span class="col-letter">C</span><div class="th-btn">Manufacturing_Category</div></th>
            <th><span class="col-letter">D</span><div class="th-btn">Quote_Price ($) [Editable]</div></th>
            <th><span class="col-letter">E</span><div class="th-btn">Std_Lead_Time</div></th>
            <th><span class="col-letter">F</span><div class="th-btn">Catalog_Status</div></th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    `;

    els.sheetMeta.textContent = `Reference Table B · ${state.master.length} SKUs (Live XLOOKUP target)`;

    els.gridWrap.querySelectorAll('.inline-price-input').forEach(input => {
      input.addEventListener('change', () => {
        const val = parseFloat(input.value);
        if (!Number.isFinite(val) || val <= 0) return;
        const target = state.master.find(m => m.sku === input.dataset.sku);
        if (target) {
          const old = target.quotePrice;
          target.quotePrice = val;
          state.lastLog = `Updated ${target.sku} quote price: $${old.toFixed(2)} -> $${val.toFixed(2)}. XLOOKUP variances recalculated.`;
          render();
        }
      });
    });
  }

  function renderPivotSheet(evaluated) {
    const dim = state.pivotRowDim;
    const metric = state.pivotMetric;

    els.cellRef.textContent = 'PIVOT';
    els.formulaText.textContent = `=PIVOTBY(PO_Orders[${dim.toUpperCase()}], "${metric.toUpperCase()}", SUM/COUNT)`;
    els.formulaHint.textContent = 'Live Pivot aggregation from active dataset';

    const groups = new Map();
    evaluated.forEach(r => {
      const key = r[dim] || '(Blank)';
      if (!groups.has(key)) {
        groups.set(key, { key, orders: 0, value: 0, absVar: 0, issues: 0, clean: 0 });
      }
      const g = groups.get(key);
      g.orders += 1;
      g.value += r.poTotal;
      g.absVar += r.variance ? Math.abs(r.variance) : 0;
      if (r.status === 'CLEAN') g.clean += 1;
      else g.issues += 1;
    });

    const list = Array.from(groups.values()).sort((a, b) => b[metric] - a[metric]);
    const maxMetric = Math.max(...list.map(x => x[metric]), 1);
    const grand = list.reduce((acc, x) => ({
      orders: acc.orders + x.orders,
      value: acc.value + x.value,
      absVar: acc.absVar + x.absVar,
      issues: acc.issues + x.issues,
      clean: acc.clean + x.clean,
    }), { orders: 0, value: 0, absVar: 0, issues: 0, clean: 0 });

    const rowsHtml = list.map(g => {
      const pct = Math.round((g[metric] / maxMetric) * 100);
      const cleanPct = ((g.clean / g.orders) * 100).toFixed(0);
      return `
        <tr>
          <td style="font-weight:600;color:var(--ink-0)">${g.key}</td>
          <td class="num">${g.orders}</td>
          <td class="num">${formatCurrency(g.value)}</td>
          <td class="num" style="color:${g.absVar > 0 ? '#fb7185' : '#34d399'}">${formatCurrency(g.absVar)}</td>
          <td class="num">${g.issues}</td>
          <td class="num">${cleanPct}%</td>
          <td>
            <div class="pivot-bar-track"><div class="pivot-bar-fill" style="width:${pct}%"></div></div>
          </td>
        </tr>
      `;
    }).join('');

    els.gridWrap.innerHTML = `
      <div class="pivot-panel">
        <div class="pivot-controls">
          <label class="pivot-group">
            <span>Rows (Group By):</span>
            <select id="pivotDimSelect" class="lab-select">
              <option value="region" ${dim === 'region' ? 'selected' : ''}>Region</option>
              <option value="channel" ${dim === 'channel' ? 'selected' : ''}>Channel</option>
              <option value="category" ${dim === 'category' ? 'selected' : ''}>SKU Category (XLOOKUP)</option>
              <option value="owner" ${dim === 'owner' ? 'selected' : ''}>Ops Owner</option>
              <option value="status" ${dim === 'status' ? 'selected' : ''}>Validation Status</option>
            </select>
          </label>
          <label class="pivot-group">
            <span>Sort &amp; Bar Metric:</span>
            <select id="pivotMetricSelect" class="lab-select">
              <option value="value" ${metric === 'value' ? 'selected' : ''}>Total PO Value ($)</option>
              <option value="orders" ${metric === 'orders' ? 'selected' : ''}>Order Count</option>
              <option value="absVar" ${metric === 'absVar' ? 'selected' : ''}>Abs Price Variance ($)</option>
              <option value="issues" ${metric === 'issues' ? 'selected' : ''}>Flagged Issues</option>
            </select>
          </label>
        </div>
        <div class="pipe-table-wrap">
          <table class="mini-table" aria-label="Dynamic Pivot Summary">
            <thead>
              <tr>
                <th>Row Label (${dim})</th>
                <th style="text-align:right">Orders</th>
                <th style="text-align:right">Sum PO Value</th>
                <th style="text-align:right">Abs Price Variance</th>
                <th style="text-align:right">Issues</th>
                <th style="text-align:right">Clean %</th>
                <th>Distribution</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              <tr style="background:rgba(16,185,129,0.08);font-weight:700">
                <td style="color:var(--ink-0)">Grand Total</td>
                <td class="num">${grand.orders}</td>
                <td class="num">${formatCurrency(grand.value)}</td>
                <td class="num">${formatCurrency(grand.absVar)}</td>
                <td class="num">${grand.issues}</td>
                <td class="num">${((grand.clean / Math.max(grand.orders, 1)) * 100).toFixed(0)}%</td>
                <td class="mono" style="color:var(--emerald)">100%</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    `;

    els.sheetMeta.textContent = `Pivot Table · ${list.length} groups aggregated from ${evaluated.length} rows`;

    document.getElementById('pivotDimSelect').addEventListener('change', e => {
      state.pivotRowDim = e.target.value;
      render();
    });
    document.getElementById('pivotMetricSelect').addEventListener('change', e => {
      state.pivotMetric = e.target.value;
      render();
    });
  }

  function render() {
    const evaluated = getEvaluatedRows();
    renderValidationSummary(evaluated);

    els.sheetTabs.forEach(tab => {
      const isAct = tab.dataset.sheet === state.activeSheet;
      tab.classList.toggle('active', isAct);
      tab.setAttribute('aria-selected', String(isAct));
    });

    if (state.activeSheet === 'orders') renderOrdersSheet(evaluated);
    else if (state.activeSheet === 'master') renderMasterSheet();
    else renderPivotSheet(evaluated);

    if (typeof onDatasetChange === 'function') {
      onDatasetChange(evaluated);
    }
  }

  // --- Cleaning & Action Handlers ---
  function applyTrimNormalize() {
    let changes = 0;
    state.orders.forEach(r => {
      const nAcc = titleCaseAccount(r.account);
      const nCh = normalizeChannel(r.channel);
      const nSku = normalizeSku(r.sku);
      if (nAcc !== r.account) { r.account = nAcc; state.fixedCells.add(`${r.id}:account`); changes++; }
      if (nCh !== r.channel) { r.channel = nCh; state.fixedCells.add(`${r.id}:channel`); changes++; }
      if (nSku !== r.sku) { r.sku = nSku; state.fixedCells.add(`${r.id}:sku`); changes++; }
    });
    state.flags.trimmed = true;
    state.lastLog = changes > 0
      ? `Trim & Normalize applied: standardized ${changes} cells (Account casing, Channel labels, SKU codes).`
      : 'All text fields are already normalized.';
    render();
  }

  function applyRemoveDuplicates() {
    const seen = new Set();
    const before = state.orders.length;
    state.orders = state.orders.filter(r => {
      if (seen.has(r.po)) return false;
      seen.add(r.po);
      return true;
    });
    const removed = before - state.orders.length;
    state.flags.deduped = true;
    state.lastLog = removed > 0
      ? `Removed ${removed} duplicate PO rows (PO-2603, PO-2611). Dataset: ${before} -> ${state.orders.length} unique POs.`
      : 'Zero duplicate PO records detected.';
    render();
  }

  function applyFillMissing() {
    const masterMap = getMasterMap();
    let patches = 0;
    state.orders.forEach(r => {
      if (!r.etaDate) {
        const m = masterMap.get(normalizeSku(r.sku));
        const lead = m ? m.stdLeadDays : 7;
        r.etaDate = `${r.period}-${String(Math.min(28, 12 + lead)).padStart(2, '0')}`;
        state.fixedCells.add(`${r.id}:etaDate`);
        patches++;
      }
      if (!r.owner) {
        r.owner = 'Ops-Queue';
        state.fixedCells.add(`${r.id}:owner`);
        patches++;
      }
    });
    state.flags.filledMissing = true;
    state.lastLog = patches > 0
      ? `Patched ${patches} missing required fields using catalog lead-time rules and fallback Ops-Queue owner.`
      : 'No blank required fields remaining.';
    render();
  }

  function applyCleanAll() {
    applyTrimNormalize();
    applyRemoveDuplicates();
    applyFillMissing();
    state.lastLog = 'Applied full cleaning pass (Trim + Deduplicate + Fill Missing). Remaining red flags are real PO-vs-Quote & SKU discrepancies requiring ops follow-up.';
    render();
  }

  function resetAll() {
    state.orders = cloneOrders(RAW_ORDERS);
    state.master = cloneMaster(SKU_MASTER);
    state.flags = { trimmed: false, deduped: false, filledMissing: false, reconciledLookup: true };
    state.fixedCells.clear();
    state.search = '';
    state.statusFilter = 'ALL';
    els.searchInput.value = '';
    els.statusSelect.value = 'ALL';
    state.lastLog = 'Reset to untouched Raw Synthetic Dataset (20 rows, all defects restored).';
    render();
  }

  function exportCsv() {
    const evaluated = getEvaluatedRows();
    const headers = ['PO_Number', 'Period', 'Account', 'Channel', 'Region', 'SKU_Code', 'Qty', 'PO_Price', 'Quote_Price', 'Variance', 'ETA_Date', 'Owner', 'Validation_Status'];
    const lines = [headers.join(',')];
    evaluated.forEach(r => {
      const vals = [
        r.po, r.period, `"${r.account}"`, r.channel, r.region, r.sku, r.qty,
        r.poPrice.toFixed(2),
        r.quotePrice !== null ? r.quotePrice.toFixed(2) : '#N/A',
        r.variance !== null ? r.variance.toFixed(2) : 'SKU_ERR',
        r.etaDate || '',
        r.owner || '',
        r.issues.length ? r.issues.join('|') : 'CLEAN',
      ];
      lines.push(vals.join(','));
    });
    const blob = new Blob([lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'mai_ops_lab_reconciled_demo.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    state.lastLog = `Exported ${evaluated.length} rows to mai_ops_lab_reconciled_demo.csv.`;
    els.changelog.textContent = state.lastLog;
  }

  // Wire listeners
  els.btnTrim.addEventListener('click', applyTrimNormalize);
  els.btnDedup.addEventListener('click', applyRemoveDuplicates);
  els.btnFill.addEventListener('click', applyFillMissing);
  els.btnCleanAll.addEventListener('click', applyCleanAll);
  els.btnReset.addEventListener('click', resetAll);
  els.btnExport.addEventListener('click', exportCsv);

  els.searchInput.addEventListener('input', e => {
    state.search = e.target.value;
    render();
  });

  els.statusSelect.addEventListener('change', e => {
    state.statusFilter = e.target.value;
    render();
  });

  els.sheetTabs.forEach(tab => {
    tab.addEventListener('click', () => {
      state.activeSheet = tab.dataset.sheet;
      render();
    });
  });

  render();
  return { getEvaluatedRows };
};
