/**
 * Excel Lab Tương tác (Tiếng Việt — Sales Admin / Sales Operations)
 * -----------------------------------------------------------------
 * 3 sheet liên kết trực tiếp trên dữ liệu giả lập:
 * - PO_Order_Reconciliation (XLOOKUP, chênh lệch giá, kiểm tra trùng & thiếu trường)
 * - SKU_Master (Cho phép sửa đơn giá báo giá trực tiếp để thấy công thức tự tính lại)
 * - Pivot_Summary (Bảng Pivot động theo Khu vực / Kênh / Nhóm SKU / Phụ trách / Trạng thái)
 */

window.initExcelLab = function initExcelLab(onDatasetChange) {
  const {
    SKU_MASTER,
    RAW_ORDERS,
    titleCaseAccount,
    normalizeChannel,
    channelLabel,
    normalizeSku,
    cloneOrders,
    cloneMaster,
    evaluateRow,
  } = window.OPS_DATA;

  const ISSUE_LABELS = {
    CLEAN: 'Hợp lệ',
    DUPLICATE_PO: 'Trùng mã PO',
    PRICE_MISMATCH: 'Lệch đơn giá',
    SKU_NOT_FOUND: 'Thiếu mã SKU',
    MISSING_FIELD: 'Thiếu dữ liệu',
    FORMAT_NOISE: 'Lỗi định dạng',
    PENDING_CONFIRM: 'Cần xác nhận thủ công',
  };

  const state = {
    activeSheet: 'orders',
    orders: cloneOrders(RAW_ORDERS),
    master: cloneMaster(SKU_MASTER),
    flags: {
      trimmed: false,
      deduped: false,
      filledMissing: false,
    },
    fixedCells: new Set(),
    selected: { rowIdx: 2, colIdx: 7 },
    search: '',
    statusFilter: 'ALL',
    sortKey: 'po',
    sortDir: 'asc',
    pivotRowDim: 'region',
    pivotMetric: 'value',
    lastLog: 'Đang hiển thị 20 dòng đơn hàng giả lập có sẵn lỗi thường gặp. Bấm vào bất kỳ ô nào để xem công thức Excel.',
  };

  const ORDER_COLS = [
    { letter: 'A', key: 'po',         label: 'Mã_PO',         num: false },
    { letter: 'B', key: 'account',    label: 'Khách_hàng',    num: false },
    { letter: 'C', key: 'channel',    label: 'Kênh_bán',      num: false },
    { letter: 'D', key: 'sku',        label: 'Mã_SKU',        num: false },
    { letter: 'E', key: 'qty',        label: 'SL',            num: true  },
    { letter: 'F', key: 'poPrice',    label: 'Giá_PO',        num: true  },
    { letter: 'G', key: 'quotePrice', label: 'Giá_XLOOKUP',   num: true, formula: true },
    { letter: 'H', key: 'variance',   label: 'Chênh_lệch',    num: true, formula: true },
    { letter: 'I', key: 'etaDate',    label: 'Ngày_giao',     num: false },
    { letter: 'J', key: 'owner',      label: 'Phụ_trách',     num: false },
    { letter: 'K', key: 'status',     label: 'Kiểm_tra',      num: false, formula: true },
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

  function foldVi(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase();
  }

  function getFilteredSortedRows(evaluated) {
    const q = foldVi(state.search.trim());
    let list = evaluated.filter(r => {
      if (state.statusFilter !== 'ALL' && r.status !== state.statusFilter) return false;
      if (!q) return true;
      const issueViList = r.issues.length
        ? r.issues.map(k => ISSUE_LABELS[k] || k).join(' ')
        : ISSUE_LABELS.CLEAN;
      const haystack = foldVi([
        r.po,
        r.account,
        r.sku,
        r.channel,
        channelLabel(r.channel),
        r.region,
        r.owner,
        r.etaDate,
        r.issues.join(' '),
        issueViList,
      ].join(' '));
      return haystack.includes(q);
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
        formula: `=XLOOKUP(D${rowNum}, SKU_Master!$A$2:$A$11, SKU_Master!$D$2:$D$11, "#KHÔNG_THẤY_SKU")`,
        hint: 'Tra đơn giá báo giá chuẩn từ sheet SKU_Master',
        precedents: ['sku'],
      };
    }
    if (col.key === 'variance') {
      return {
        ref,
        formula: `=IF(ISNUMBER(G${rowNum}), ROUND((F${rowNum}-G${rowNum})*E${rowNum}, 2), "LỖI_SKU")`,
        hint: 'Tính tổng chênh lệch giá trị giữa PO và Báo giá',
        precedents: ['qty', 'poPrice', 'quotePrice'],
      };
    }
    if (col.key === 'status') {
      return {
        ref,
        formula: `=IF(COUNTIF($A$2:$A$${state.orders.length + 1},A${rowNum})>1,"TRÙNG_PO",IF(ISNA(G${rowNum}),"THIẾU_SKU",IF(H${rowNum}<>0,"LỆCH_GIÁ",IF(OR(I${rowNum}="",J${rowNum}=""),"THIẾU_TRƯỜNG","HỢP_LỆ"))))`,
        hint: 'Hàm kiểm duyệt điều kiện trước khi đẩy đơn vào ERP',
        precedents: ['po', 'quotePrice', 'variance', 'etaDate', 'owner'],
      };
    }
    const rawVal = row[col.key];
    return {
      ref,
      formula: rawVal === '' || rawVal === null || rawVal === undefined ? '(ô trống)' : String(rawVal),
      hint: col.key === 'sku' ? 'Cột khóa được hàm XLOOKUP tham chiếu' : 'Dữ liệu đầu vào (thô / sau chuẩn hóa)',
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
    const pendingConfirm = evaluated.filter(r => r.isPendingConfirm).length;

    els.valPills.innerHTML = [
      `<span class="val-pill ok">Hợp lệ: ${clean}/${total}</span>`,
      `<span class="val-pill ${dups ? 'err' : 'ok'}">Dòng trùng PO: ${dups}</span>`,
      `<span class="val-pill ${priceDiff ? 'err' : 'ok'}">Lệch giá: ${priceDiff}</span>`,
      `<span class="val-pill ${skuMissing ? 'err' : 'ok'}">Thiếu SKU: ${skuMissing}</span>`,
      `<span class="val-pill ${missing ? 'warn' : 'ok'}">Thiếu ô: ${missing}</span>`,
      `<span class="val-pill ${formatNoise ? 'warn' : 'ok'}">Lỗi định dạng: ${formatNoise}</span>`,
      `<span class="val-pill ${pendingConfirm ? 'warn' : 'ok'}">Chờ xác nhận thủ công: ${pendingConfirm}</span>`,
    ].join('');

    els.changelog.textContent = state.lastLog;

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
      els.formulaText.textContent = 'Không có dòng nào khớp bộ lọc hiện tại';
      els.formulaHint.textContent = 'Xóa từ khóa tìm kiếm hoặc chọn Tất cả trạng thái';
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

        if (col.key === 'po' && row.isDuplicate) classes.push('cell-error');
        if ((col.key === 'sku' || col.key === 'account' || col.key === 'channel') && row.hasWhitespace) classes.push('cell-warn');
        if (col.key === 'sku' && row.isSkuMissing) classes.push('cell-error');
        if (col.key === 'quotePrice' && row.isSkuMissing) classes.push('cell-error');
        if (col.key === 'variance' && row.isPriceDiff) classes.push('cell-error');
        if ((col.key === 'etaDate' || col.key === 'owner') && !row[col.key]) classes.push('cell-warn');
        if (col.key === 'etaDate' && row.etaAutoFilled) classes.push('cell-pending');
        if (col.key === 'owner' && row.ownerAutoFilled) classes.push('cell-pending');

        let display = '';
        if (col.key === 'poPrice' || col.key === 'quotePrice') {
          display = formatCurrency(row[col.key]);
        } else if (col.key === 'variance') {
          if (row.variance === null) display = 'LỖI_SKU';
          else if (Math.abs(row.variance) < 0.01) display = '$0.00';
          else display = `${row.variance > 0 ? '+' : ''}${formatCurrency(row.variance)}`;
        } else if (col.key === 'status') {
          const badgeCls = row.status === 'CLEAN' ? 'clean' : (row.status === 'WARNING' ? 'warn' : 'err');
          const key = row.issues.length ? row.issues[0] : 'CLEAN';
          display = `<span class="status-chip ${badgeCls}">${ISSUE_LABELS[key] || key}</span>`;
        } else if (col.key === 'etaDate' || col.key === 'owner') {
          const autoFilled = (col.key === 'etaDate' && row.etaAutoFilled) || (col.key === 'owner' && row.ownerAutoFilled);
          if (!row[col.key]) display = '<span style="color:#b45309;font-family:var(--font-mono)">[TRỐNG]</span>';
          else if (autoFilled) display = `${row[col.key]} <span style="color:#b45309;font-size:10.5px">(gợi ý, chờ duyệt)</span>`;
          else display = String(row[col.key]);
        } else {
          display = String(row[col.key]);
        }

        return `<td class="${classes.join(' ')}" data-r="${rIdx}" data-c="${cIdx}">${display}</td>`;
      }).join('');

      return `<tr class="${row.isDuplicate ? 'row-dup' : ''}">
        <td class="row-num">${rowNum}</td>
        ${tds}
      </tr>`;
    }).join('') || `<tr><td colspan="${ORDER_COLS.length + 1}" style="text-align:center;padding:24px;color:var(--ink-3)">Không tìm thấy bản ghi phù hợp.</td></tr>`;

    els.gridWrap.innerHTML = `
      <table class="sheet-table" aria-label="Bảng tính đối soát đơn hàng PO">
        <thead>
          <tr>
            <th style="width:40px"><span class="col-letter">#</span><div style="padding:8px 0;text-align:center">1</div></th>
            ${headCells}
          </tr>
        </thead>
        <tbody>${bodyRows}</tbody>
      </table>
    `;

    els.sheetMeta.textContent = `Hiển thị ${rows.length}/${evaluated.length} dòng · Dữ liệu giả lập minh họa`;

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
    els.formulaText.textContent = 'Bảng giá chuẩn (Dataset B) — Thử sửa đơn giá bất kỳ bên dưới để thấy sheet Đối soát PO & Pivot tự tính lại';
    els.formulaHint.textContent = '10 mã SKU chuẩn';

    const rowsHtml = state.master.map((item, idx) => `
      <tr>
        <td class="row-num">${idx + 2}</td>
        <td class="mono" style="color:var(--ink-0);font-weight:600">${item.sku}</td>
        <td>${item.name}</td>
        <td>${item.category}</td>
        <td class="num">
          <input
            type="number"
            step="0.5"
            min="1"
            class="inline-price-input"
            aria-label="Đơn giá báo giá cho ${item.sku}"
            data-sku="${item.sku}"
            value="${item.quotePrice.toFixed(2)}"
          />
        </td>
        <td class="num">${item.stdLeadDays} ngày</td>
        <td><span class="status-chip clean">Đang áp dụng</span></td>
      </tr>
    `).join('');

    els.gridWrap.innerHTML = `
      <table class="sheet-table" style="min-width:720px" aria-label="Danh mục SKU và Báo giá chuẩn">
        <thead>
          <tr>
            <th style="width:40px"><span class="col-letter">#</span><div style="padding:8px 0;text-align:center">1</div></th>
            <th><span class="col-letter">A</span><div class="th-btn">Mã_SKU</div></th>
            <th><span class="col-letter">B</span><div class="th-btn">Tên_sản_phẩm</div></th>
            <th><span class="col-letter">C</span><div class="th-btn">Nhóm_hàng</div></th>
            <th><span class="col-letter">D</span><div class="th-btn">Đơn_giá_báo_giá ($) [Sửa trực tiếp]</div></th>
            <th><span class="col-letter">E</span><div class="th-btn">Lead_time_chuẩn</div></th>
            <th><span class="col-letter">F</span><div class="th-btn">Trạng_thái</div></th>
          </tr>
        </thead>
        <tbody>${rowsHtml}</tbody>
      </table>
    `;

    els.sheetMeta.textContent = `Bảng tham chiếu B · ${state.master.length} mã SKU (Nguồn tra cứu của hàm XLOOKUP)`;

    els.gridWrap.querySelectorAll('.inline-price-input').forEach(input => {
      input.addEventListener('change', () => {
        const val = parseFloat(input.value);
        if (!Number.isFinite(val) || val <= 0) return;
        const target = state.master.find(m => m.sku === input.dataset.sku);
        if (target) {
          const old = target.quotePrice;
          target.quotePrice = val;
          state.lastLog = `Đã cập nhật đơn giá ${target.sku}: $${old.toFixed(2)} -> $${val.toFixed(2)}. Hàm XLOOKUP và Dashboard đã tự tính lại.`;
          render();
        }
      });
    });
  }

  function renderPivotSheet(evaluated) {
    const dim = state.pivotRowDim;
    const metric = state.pivotMetric;
    const dimLabels = {
      region: 'Khu vực',
      channel: 'Kênh bán hàng',
      category: 'Nhóm hàng (XLOOKUP)',
      owner: 'Nhân sự phụ trách',
      status: 'Trạng thái kiểm duyệt',
    };

    els.cellRef.textContent = 'PIVOT';
    els.formulaText.textContent = `=PIVOTBY(PO_Orders[${dim.toUpperCase()}], "${metric.toUpperCase()}", SUM/COUNT)`;
    els.formulaHint.textContent = 'Tổng hợp Pivot trực tiếp từ tập dữ liệu đang mở';

    const groups = new Map();
    evaluated.forEach(r => {
      const rawKey = r[dim] || '(Trống)';
      const key = dim === 'status'
        ? (ISSUE_LABELS[rawKey] || rawKey)
        : (dim === 'channel' ? channelLabel(rawKey) : rawKey);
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
    const grand = list.reduce((acc, x) => ({
      orders: acc.orders + x.orders,
      value: acc.value + x.value,
      absVar: acc.absVar + x.absVar,
      issues: acc.issues + x.issues,
      clean: acc.clean + x.clean,
    }), { orders: 0, value: 0, absVar: 0, issues: 0, clean: 0 });

    const metricShareLabels = {
      value: 'Tỷ trọng (% Giá trị)',
      orders: 'Tỷ trọng (% Số đơn)',
      absVar: 'Tỷ trọng (% Lệch giá)',
      issues: 'Tỷ trọng (% Đơn lỗi)',
    };
    const totalMetric = grand[metric] || 0;

    const rowsHtml = list.map(g => {
      const sharePct = totalMetric > 0 ? (g[metric] / totalMetric) * 100 : 0;
      const cleanPct = ((g.clean / g.orders) * 100).toFixed(0);
      return `
        <tr>
          <td style="font-weight:600;color:var(--ink-0)">${g.key}</td>
          <td class="num">${g.orders}</td>
          <td class="num">${formatCurrency(g.value)}</td>
          <td class="num" style="color:${g.absVar > 0 ? '#be123c' : '#047857'}">${formatCurrency(g.absVar)}</td>
          <td class="num">${g.issues}</td>
          <td class="num">${cleanPct}%</td>
          <td>
            <div style="display:flex;align-items:center;gap:8px">
              <div class="pivot-bar-track"><div class="pivot-bar-fill" style="width:${sharePct.toFixed(1)}%"></div></div>
              <span class="mono" style="font-size:11.5px;min-width:42px;text-align:right">${sharePct.toFixed(1)}%</span>
            </div>
          </td>
        </tr>
      `;
    }).join('');

    els.gridWrap.innerHTML = `
      <div class="pivot-panel">
        <div class="pivot-controls">
          <label class="pivot-group">
            <span>Nhóm dòng theo (Rows):</span>
            <select id="pivotDimSelect" class="lab-select">
              <option value="region" ${dim === 'region' ? 'selected' : ''}>Khu vực</option>
              <option value="channel" ${dim === 'channel' ? 'selected' : ''}>Kênh bán hàng</option>
              <option value="category" ${dim === 'category' ? 'selected' : ''}>Nhóm hàng (từ XLOOKUP)</option>
              <option value="owner" ${dim === 'owner' ? 'selected' : ''}>Phụ trách đơn</option>
              <option value="status" ${dim === 'status' ? 'selected' : ''}>Trạng thái kiểm tra</option>
            </select>
          </label>
          <label class="pivot-group">
            <span>Sắp xếp theo chỉ số:</span>
            <select id="pivotMetricSelect" class="lab-select">
              <option value="value" ${metric === 'value' ? 'selected' : ''}>Tổng giá trị PO ($)</option>
              <option value="orders" ${metric === 'orders' ? 'selected' : ''}>Số lượng đơn</option>
              <option value="absVar" ${metric === 'absVar' ? 'selected' : ''}>Tổng lệch giá ($)</option>
              <option value="issues" ${metric === 'issues' ? 'selected' : ''}>Số đơn có cảnh báo</option>
            </select>
          </label>
        </div>
        <div class="pipe-table-wrap">
          <table class="mini-table" aria-label="Bảng tổng hợp Pivot Table">
            <thead>
              <tr>
                <th>Nhóm (${dimLabels[dim] || dim})</th>
                <th style="text-align:right">Số đơn</th>
                <th style="text-align:right">Tổng giá trị PO</th>
                <th style="text-align:right">Tổng chênh lệch giá</th>
                <th style="text-align:right">Đơn cần xử lý</th>
                <th style="text-align:right">Tỷ lệ sạch</th>
                <th>${metricShareLabels[metric] || 'Tỷ trọng'}</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              <tr style="background:var(--accent-soft);font-weight:700">
                <td style="color:var(--ink-0)">Tổng cộng (Grand Total)</td>
                <td class="num">${grand.orders}</td>
                <td class="num">${formatCurrency(grand.value)}</td>
                <td class="num">${formatCurrency(grand.absVar)}</td>
                <td class="num">${grand.issues}</td>
                <td class="num">${((grand.clean / Math.max(grand.orders, 1)) * 100).toFixed(0)}%</td>
                <td class="mono" style="color:var(--accent)">${totalMetric > 0 ? '100.0%' : '0.0%'}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    `;

    els.sheetMeta.textContent = `Pivot Table · ${list.length} nhóm tổng hợp từ ${evaluated.length} dòng dữ liệu`;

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

  // --- Các thao tác làm sạch dữ liệu thực tế ---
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
      ? `Đã chuẩn hóa ${changes} ô dữ liệu (xóa khoảng trắng thừa, chuẩn hóa chữ hoa/thường tên KH, Kênh, Mã SKU).`
      : 'Toàn bộ định dạng văn bản và mã SKU đã chuẩn.';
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
      ? `Đã lọc bỏ ${removed} dòng trùng mã PO (PO-2603, PO-2611). Tập dữ liệu còn ${state.orders.length}/${before} đơn duy nhất.`
      : 'Không còn mã PO nào bị trùng lặp.';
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
        r.etaAutoFilled = true;
        state.fixedCells.add(`${r.id}:etaDate`);
        patches++;
      }
      if (!r.owner) {
        r.owner = 'Ops-Queue';
        r.ownerAutoFilled = true;
        state.fixedCells.add(`${r.id}:owner`);
        patches++;
      }
    });
    state.flags.filledMissing = true;
    state.lastLog = patches > 0
      ? `Đã gợi ý ${patches} ô trống theo Lead time chuẩn và hàng đợi Ops-Queue — đây là giá trị đề xuất, các dòng này vẫn ở trạng thái "Cần xác nhận thủ công" cho tới khi người phụ trách duyệt lại, không tự tính là đã xử lý xong.`
      : 'Không còn ô dữ liệu bắt buộc nào bị trống.';
    render();
  }

  function applyCleanAll() {
    applyTrimNormalize();
    applyRemoveDuplicates();
    applyFillMissing();
    state.lastLog = 'Đã chuẩn hóa định dạng, lọc trùng và gợi ý các ô trống. Dòng đỏ = sai lệch giá PO/mã SKU cần đối soát với Sales; dòng vàng = giá trị do hệ thống gợi ý, còn chờ người phụ trách xác nhận thủ công.';
    render();
  }

  function resetAll() {
    state.orders = cloneOrders(RAW_ORDERS);
    state.master = cloneMaster(SKU_MASTER);
    state.flags = { trimmed: false, deduped: false, filledMissing: false };
    state.fixedCells.clear();
    state.search = '';
    state.statusFilter = 'ALL';
    els.searchInput.value = '';
    els.statusSelect.value = 'ALL';
    state.lastLog = 'Đã khôi phục nguyên bản 20 dòng dữ liệu thô giả lập (giữ nguyên toàn bộ lỗi ban đầu).';
    render();
  }

  function exportCsv() {
    const evaluated = getEvaluatedRows();
    const headers = ['Ma_PO', 'Ky', 'Khach_hang', 'Kenh_ban', 'Khu_vuc', 'Ma_SKU', 'So_luong', 'Gia_PO', 'Gia_Bao_gia', 'Chenh_lech', 'Ngay_giao', 'Phu_trach', 'Trang_thai'];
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
    const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'mai_sales_admin_excel_lab_demo.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    state.lastLog = `Đã xuất ${evaluated.length} dòng ra file mai_sales_admin_excel_lab_demo.csv.`;
    els.changelog.textContent = state.lastLog;
  }

  els.btnTrim.addEventListener('click', applyTrimNormalize);
  els.btnDedup.addEventListener('click', applyRemoveDuplicates);
  els.btnFill.addEventListener('click', applyFillMissing);
  els.btnCleanAll.addEventListener('click', applyCleanAll);
  els.btnReset.addEventListener('click', resetAll);
  els.btnExport.addEventListener('click', exportCsv);

  els.searchInput.addEventListener('input', e => {
    state.search = e.target.value;
    if (state.search.trim() && state.activeSheet !== 'orders') {
      state.activeSheet = 'orders';
    }
    render();
  });

  els.searchInput.addEventListener('search', e => {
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
