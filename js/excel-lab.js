/**
 * Interactive Excel Lab + Data Quality Assistant (DQA) Inspector
 * --------------------------------------------------------------
 * Practical Excel & Data QA demonstration on synthetic data:
 * - XLOOKUP pricing match against editable SKU_Master
 * - Auto-correct (Trim/Normalize casing, Deduplicate exact PO repeats)
 * - Honest Exception Handling: missing ETA/Owner or Price Diff stay in EXCEPTION
 *   until explicitly confirmed via Manual Verification ("Xác minh dòng đang chọn")
 * - Live DQA Inspector side panel with clickable issue filters & Quality Grade
 * - Dynamic Pivot Summary with true % share totaling 100.0%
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

  const STATUS_VI = {
    CLEAN: 'Sẵn sàng ERP',
    AUTO_FIXABLE: 'Lỗi tự sửa được',
    EXCEPTION: 'Chờ xác minh',
    RESOLVED: 'Đã xác minh',
  };

  const ISSUE_LABELS = {
    DUPLICATE_PO: 'Trùng mã PO',
    PRICE_MISMATCH: 'Lệch đơn giá',
    SKU_NOT_FOUND: 'Thiếu mã SKU',
    MISSING_FIELD: 'Thiếu dữ liệu',
    FORMAT_NOISE: 'Lỗi định dạng',
  };

  const state = {
    activeSheet: 'orders',
    orders: cloneOrders(RAW_ORDERS),
    master: cloneMaster(SKU_MASTER),
    verifiedIds: new Set(),
    flags: { trimmed: false, deduped: false },
    fixedCells: new Set(),
    selected: { rowIdx: 2, colIdx: 7 },
    search: '',
    statusFilter: 'ALL',
    issueFilter: 'ALL',
    sortKey: 'po',
    sortDir: 'asc',
    pivotRowDim: 'region',
    pivotMetric: 'value',
    lastLog: 'Tệp thô giả lập (20 dòng): ô trống & lệch giá giữ ở trạng thái Chờ xác minh — không tự điền bừa.',
  };

  const ORDER_COLS = [
    { letter: 'A', key: 'po',         label: 'Mã_PO',        num: false },
    { letter: 'B', key: 'account',    label: 'Khách_hàng',   num: false },
    { letter: 'C', key: 'channel',    label: 'Kênh_bán',     num: false },
    { letter: 'D', key: 'sku',        label: 'Mã_SKU',       num: false },
    { letter: 'E', key: 'qty',        label: 'SL',           num: true  },
    { letter: 'F', key: 'poPrice',    label: 'Giá_PO',       num: true  },
    { letter: 'G', key: 'quotePrice', label: 'Giá_XLOOKUP',  num: true  },
    { letter: 'H', key: 'variance',   label: 'Chênh_lệch',   num: true  },
    { letter: 'I', key: 'etaDate',    label: 'Ngày_giao',    num: false },
    { letter: 'J', key: 'owner',      label: 'Phụ_trách',    num: false },
    { letter: 'K', key: 'status',     label: 'Phân_loại',    num: false },
  ];

  const els = {
    gridWrap: document.getElementById('excelGridWrap'),
    cellRef: document.getElementById('formulaCellRef'),
    formulaText: document.getElementById('formulaText'),
    formulaHint: document.getElementById('formulaHint'),
    changelog: document.getElementById('excelChangelog'),
    sheetMeta: document.getElementById('excelSheetMeta'),
    dqaPanel: document.getElementById('dqaPanel'),
    searchInput: document.getElementById('labSearch'),
    statusSelect: document.getElementById('labStatusFilter'),
    btnTrim: document.getElementById('btnLabTrim'),
    btnDedup: document.getElementById('btnLabDedup'),
    btnVerifyRow: document.getElementById('btnLabVerifyRow'),
    btnReset: document.getElementById('btnLabReset'),
    btnExport: document.getElementById('btnLabExport'),
    sheetTabs: document.querySelectorAll('.sheet-tab'),
  };

  function foldVi(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase();
  }

  function getMasterMap() {
    const map = new Map();
    state.master.forEach(item => map.set(item.sku, item));
    return map;
  }

  function getEvaluatedRows() {
    const masterMap = getMasterMap();
    return state.orders.map(row => evaluateRow(row, state.orders, masterMap, state.verifiedIds));
  }

  function getFilteredSortedRows(evaluated) {
    const q = foldVi(state.search.trim());
    const list = evaluated.filter(r => {
      if (state.statusFilter !== 'ALL' && r.status !== state.statusFilter) return false;
      if (state.issueFilter !== 'ALL' && !r.issues.includes(state.issueFilter)) return false;
      if (!q) return true;
      const issueVi = r.issues.map(k => ISSUE_LABELS[k] || k).join(' ');
      const haystack = foldVi([
        r.po, r.account, r.sku, r.channel, channelLabel(r.channel),
        r.region, r.owner, r.etaDate, r.issues.join(' '), issueVi, STATUS_VI[r.status] || r.status,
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
        hint: 'Chênh lệch giữa đơn giá PO và đơn giá báo giá chuẩn',
        precedents: ['qty', 'poPrice', 'quotePrice'],
      };
    }
    if (col.key === 'status') {
      return {
        ref,
        formula: `=IF(COUNTIF($A$2:$A$${state.orders.length + 1},A${rowNum})>1,"TRÙNG_PO",IF(ISNA(G${rowNum}),"EXCEPTION_SKU",IF(H${rowNum}<>0,"EXCEPTION_GIÁ",IF(OR(I${rowNum}="",J${rowNum}=""),"EXCEPTION_THIẾU","SẴN_SÀNG_ERP"))))`,
        hint: 'Tách bạch lỗi tự sửa được vs Exception cần người xác minh',
        precedents: ['po', 'quotePrice', 'variance', 'etaDate', 'owner'],
      };
    }
    const rawVal = row[col.key];
    return {
      ref,
      formula: rawVal === '' || rawVal === null || rawVal === undefined ? '(ô trống — giữ Exception)' : String(rawVal),
      hint: col.key === 'sku' ? 'Cột khóa được hàm XLOOKUP tham chiếu' : 'Dữ liệu đầu vào',
      precedents: [],
    };
  }

  function formatCurrency(val) {
    if (val === null || val === undefined) return '#N/A';
    const sign = val < 0 ? '-' : '';
    return `${sign}$${Math.abs(val).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
  }

  function renderDqaInspector(evaluated) {
    if (!els.dqaPanel) return;
    const total = evaluated.length || 1;
    const cleanCount = evaluated.filter(r => r.status === 'CLEAN').length;
    const resolvedCount = evaluated.filter(r => r.status === 'RESOLVED').length;
    const formatCount = evaluated.filter(r => r.hasWhitespace).length;
    const dupCount = evaluated.filter(r => r.isDuplicate).length;
    const missingCount = evaluated.filter(r => r.isMissing && !r.isManuallyVerified).length;
    const priceDiffCount = evaluated.filter(r => r.isPriceDiff && !r.isManuallyVerified).length;
    const skuErrCount = evaluated.filter(r => r.isSkuMissing && !r.isManuallyVerified).length;

    const passRatio = (cleanCount + resolvedCount) / total;
    let grade = 'C';
    let gradeCls = 'grade-c';
    if (passRatio >= 0.85) { grade = 'A'; gradeCls = 'grade-a'; }
    else if (passRatio >= 0.55) { grade = 'B'; gradeCls = 'grade-b'; }

    els.dqaPanel.innerHTML = `
      <div class="dqa-head">
        <div>
          <h3>Data Quality Inspector</h3>
          <div style="font-size:11.5px;color:var(--light-ink-2)">Đánh giá lô ${evaluated.length} dòng</div>
        </div>
        <span class="dqa-grade ${gradeCls}" title="Quality Grade">${grade}</span>
      </div>

      <div class="dqa-list">
        <button type="button" class="dqa-item ok" data-qstatus="CLEAN" data-qissue="ALL">
          <span>Sẵn sàng ERP (Clean)</span><strong>${cleanCount}</strong>
        </button>
        <button type="button" class="dqa-item ok" data-qstatus="RESOLVED" data-qissue="ALL">
          <span>Đã xác minh thủ công</span><strong>${resolvedCount}</strong>
        </button>
        <button type="button" class="dqa-item ${formatCount ? 'warn' : 'ok'}" data-qstatus="ALL" data-qissue="FORMAT_NOISE">
          <span>Lỗi định dạng (Auto-correct)</span><strong>${formatCount}</strong>
        </button>
        <button type="button" class="dqa-item ${dupCount ? 'err' : 'ok'}" data-qstatus="ALL" data-qissue="DUPLICATE_PO">
          <span>Dòng trùng PO (Auto-correct)</span><strong>${dupCount}</strong>
        </button>
        <button type="button" class="dqa-item ${missingCount ? 'warn' : 'ok'}" data-qstatus="ALL" data-qissue="MISSING_FIELD">
          <span>Thiếu ETA / Owner (Exception)</span><strong>${missingCount}</strong>
        </button>
        <button type="button" class="dqa-item ${priceDiffCount ? 'err' : 'ok'}" data-qstatus="ALL" data-qissue="PRICE_MISMATCH">
          <span>Lệch đơn giá (Exception)</span><strong>${priceDiffCount}</strong>
        </button>
        <button type="button" class="dqa-item ${skuErrCount ? 'err' : 'ok'}" data-qstatus="ALL" data-qissue="SKU_NOT_FOUND">
          <span>Thiếu mã SKU (Exception)</span><strong>${skuErrCount}</strong>
        </button>
      </div>

      <p class="dqa-note">
        <strong>Nguyên tắc kiểm soát:</strong> Chỉ chuẩn hóa định dạng và lọc trùng lặp mới được sửa tự động. Các dòng thiếu ngày giao, thiếu người phụ trách hoặc lệch đơn giá bắt buộc giữ ở trạng thái <em>Chờ xác minh</em> đến khi bấm xác minh thủ công.
      </p>
    `;

    els.dqaPanel.querySelectorAll('.dqa-item').forEach(btn => {
      btn.addEventListener('click', () => {
        state.activeSheet = 'orders';
        state.statusFilter = btn.dataset.qstatus;
        state.issueFilter = btn.dataset.qissue;
        els.statusSelect.value = state.statusFilter;
        state.lastLog = `Đang lọc theo tiêu chí DQA: ${btn.querySelector('span').textContent}.`;
        render();
      });
    });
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
      els.formulaHint.textContent = 'Thử xóa bộ lọc hoặc Khôi phục gốc';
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
        if (state.fixedCells.has(cellFixKey) || row.isManuallyVerified && col.key === 'status') {
          classes.push('cell-fixed');
        }

        if (!row.isManuallyVerified) {
          if (col.key === 'po' && row.isDuplicate) classes.push('cell-error');
          if ((col.key === 'sku' || col.key === 'account' || col.key === 'channel') && row.hasWhitespace) classes.push('cell-warn');
          if ((col.key === 'sku' || col.key === 'quotePrice') && row.isSkuMissing) classes.push('cell-error');
          if (col.key === 'variance' && row.isPriceDiff) classes.push('cell-error');
          if ((col.key === 'etaDate' || col.key === 'owner') && !row[col.key]) classes.push('cell-warn');
        }

        let display = '';
        if (col.key === 'poPrice' || col.key === 'quotePrice') {
          display = formatCurrency(row[col.key]);
        } else if (col.key === 'variance') {
          if (row.variance === null) display = 'LỖI_SKU';
          else if (Math.abs(row.variance) < 0.01) display = '$0.00';
          else display = `${row.variance > 0 ? '+' : ''}${formatCurrency(row.variance)}`;
        } else if (col.key === 'status') {
          const chipCls = row.status === 'CLEAN' || row.status === 'RESOLVED' ? 'clean' : (row.status === 'EXCEPTION' ? 'err' : 'warn');
          const txt = row.status === 'CLEAN'
            ? 'Sẵn sàng ERP'
            : (row.status === 'RESOLVED' ? 'Đã xác minh' : (ISSUE_LABELS[row.issues[0]] || row.issues[0]));
          display = `<span class="status-chip ${chipCls}">${txt}</span>`;
        } else if (col.key === 'etaDate' || col.key === 'owner') {
          display = row[col.key] ? row[col.key] : '<span style="color:#92400e;font-family:var(--font-mono)">[TRỐNG]</span>';
        } else if (col.key === 'channel') {
          display = row.hasWhitespace ? row[col.key] : channelLabel(row[col.key]);
        } else {
          display = String(row[col.key]);
        }

        return `<td class="${classes.join(' ')}" data-r="${rIdx}" data-c="${cIdx}">${display}</td>`;
      }).join('');

      return `<tr class="${row.isDuplicate ? 'row-dup' : ''}">
        <td class="row-num">${rowNum}</td>
        ${tds}
      </tr>`;
    }).join('') || `<tr><td colspan="${ORDER_COLS.length + 1}" style="text-align:center;padding:24px;color:var(--light-ink-2)">Không có bản ghi phù hợp.</td></tr>`;

    els.gridWrap.innerHTML = `
      <table class="sheet-table" aria-label="Bảng tính đối soát đơn hàng PO">
        <thead>
          <tr>
            <th style="width:36px"><span class="col-letter">#</span><div style="padding:7px 0;text-align:center">1</div></th>
            ${headCells}
          </tr>
        </thead>
        <tbody>${bodyRows}</tbody>
      </table>
    `;

    els.sheetMeta.textContent = `Hiển thị ${rows.length}/${evaluated.length} dòng · Dữ liệu giả lập minh họa`;

    // Enable manual verify button only when selected row is an EXCEPTION
    if (els.btnVerifyRow) {
      const canVerify = Boolean(activeRow && activeRow.status === 'EXCEPTION');
      els.btnVerifyRow.disabled = !canVerify;
      els.btnVerifyRow.style.opacity = canVerify ? '1' : '0.5';
    }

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
    els.formulaText.textContent = 'Bảng giá chuẩn (Dataset B) — Sửa đơn giá trực tiếp để xem bảng Đối soát PO & Dashboard tự tính lại';
    els.formulaHint.textContent = '10 mã SKU chuẩn';

    const rowsHtml = state.master.map((item, idx) => `
      <tr>
        <td class="row-num">${idx + 2}</td>
        <td class="mono" style="font-weight:600;color:var(--light-ink-0)">${item.sku}</td>
        <td>${item.name}</td>
        <td>${item.category}</td>
        <td class="num">
          <input type="number" step="0.5" min="1" class="inline-price-input" aria-label="Đơn giá ${item.sku}" data-sku="${item.sku}" value="${item.quotePrice.toFixed(2)}" />
        </td>
        <td class="num">${item.stdLeadDays} ngày</td>
        <td><span class="status-chip clean">Đang áp dụng</span></td>
      </tr>
    `).join('');

    els.gridWrap.innerHTML = `
      <table class="sheet-table" style="min-width:680px" aria-label="Danh mục SKU và Báo giá chuẩn">
        <thead>
          <tr>
            <th style="width:36px"><span class="col-letter">#</span><div style="padding:7px 0;text-align:center">1</div></th>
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

    els.sheetMeta.textContent = `Bảng tham chiếu B · ${state.master.length} mã SKU (Nguồn hàm XLOOKUP)`;

    els.gridWrap.querySelectorAll('.inline-price-input').forEach(input => {
      input.addEventListener('change', () => {
        const val = parseFloat(input.value);
        if (!Number.isFinite(val) || val <= 0) return;
        const target = state.master.find(m => m.sku === input.dataset.sku);
        if (target) {
          const old = target.quotePrice;
          target.quotePrice = val;
          state.lastLog = `Đã cập nhật đơn giá ${target.sku}: $${old.toFixed(2)} -> $${val.toFixed(2)}. Chênh lệch XLOOKUP & Dashboard đã tính lại.`;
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
      owner: 'Phụ trách đơn',
      status: 'Phân loại trạng thái',
    };

    els.cellRef.textContent = 'PIVOT';
    els.formulaText.textContent = `=PIVOTBY(PO_Orders[${dim.toUpperCase()}], "${metric.toUpperCase()}", SUM/COUNT)`;
    els.formulaHint.textContent = 'Tổng hợp Pivot trực tiếp từ tập dữ liệu đang mở';

    const groups = new Map();
    evaluated.forEach(r => {
      const rawKey = r[dim] || '(Trống — Exception)';
      const key = dim === 'status'
        ? (STATUS_VI[rawKey] || rawKey)
        : (dim === 'channel' ? channelLabel(rawKey) : rawKey);
      if (!groups.has(key)) {
        groups.set(key, { key, orders: 0, value: 0, absVar: 0, exceptions: 0, ready: 0 });
      }
      const g = groups.get(key);
      g.orders += 1;
      g.value += r.poTotal;
      g.absVar += r.variance ? Math.abs(r.variance) : 0;
      if (r.status === 'CLEAN' || r.status === 'RESOLVED') g.ready += 1;
      else g.exceptions += 1;
    });

    const list = Array.from(groups.values()).sort((a, b) => b[metric] - a[metric]);
    const grand = list.reduce((acc, x) => ({
      orders: acc.orders + x.orders,
      value: acc.value + x.value,
      absVar: acc.absVar + x.absVar,
      exceptions: acc.exceptions + x.exceptions,
      ready: acc.ready + x.ready,
    }), { orders: 0, value: 0, absVar: 0, exceptions: 0, ready: 0 });

    const metricShareLabels = {
      value: 'Tỷ trọng (% Giá trị)',
      orders: 'Tỷ trọng (% Số đơn)',
      absVar: 'Tỷ trọng (% Lệch giá)',
      exceptions: 'Tỷ trọng (% Cần xử lý)',
    };
    const totalMetric = grand[metric] || 0;

    const rowsHtml = list.map(g => {
      const sharePct = totalMetric > 0 ? (g[metric] / totalMetric) * 100 : 0;
      const readyPct = ((g.ready / g.orders) * 100).toFixed(0);
      return `
        <tr>
          <td style="font-weight:600;color:var(--light-ink-0)">${g.key}</td>
          <td class="num">${g.orders}</td>
          <td class="num">${formatCurrency(g.value)}</td>
          <td class="num" style="color:${g.absVar > 0 ? 'var(--rose)' : 'var(--emerald-dark)'}">${formatCurrency(g.absVar)}</td>
          <td class="num">${g.exceptions}</td>
          <td class="num">${readyPct}%</td>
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
            <span>Nhóm dòng theo:</span>
            <select id="pivotDimSelect" class="lab-select">
              <option value="region" ${dim === 'region' ? 'selected' : ''}>Khu vực</option>
              <option value="channel" ${dim === 'channel' ? 'selected' : ''}>Kênh bán hàng</option>
              <option value="category" ${dim === 'category' ? 'selected' : ''}>Nhóm hàng (XLOOKUP)</option>
              <option value="owner" ${dim === 'owner' ? 'selected' : ''}>Phụ trách đơn</option>
              <option value="status" ${dim === 'status' ? 'selected' : ''}>Phân loại trạng thái</option>
            </select>
          </label>
          <label class="pivot-group">
            <span>Sắp xếp theo chỉ số:</span>
            <select id="pivotMetricSelect" class="lab-select">
              <option value="value" ${metric === 'value' ? 'selected' : ''}>Tổng giá trị PO ($)</option>
              <option value="orders" ${metric === 'orders' ? 'selected' : ''}>Số lượng đơn</option>
              <option value="absVar" ${metric === 'absVar' ? 'selected' : ''}>Tổng lệch giá ($)</option>
              <option value="exceptions" ${metric === 'exceptions' ? 'selected' : ''}>Đơn chưa đạt chuẩn</option>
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
                <th style="text-align:right">Tổng lệch giá</th>
                <th style="text-align:right">Cần xử lý</th>
                <th style="text-align:right">Tỷ lệ đạt</th>
                <th>${metricShareLabels[metric] || 'Tỷ trọng'}</th>
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              <tr style="background:var(--emerald-soft);font-weight:700">
                <td style="color:var(--light-ink-0)">Tổng cộng (Grand Total)</td>
                <td class="num">${grand.orders}</td>
                <td class="num">${formatCurrency(grand.value)}</td>
                <td class="num">${formatCurrency(grand.absVar)}</td>
                <td class="num">${grand.exceptions}</td>
                <td class="num">${((grand.ready / Math.max(grand.orders, 1)) * 100).toFixed(0)}%</td>
                <td class="mono" style="color:var(--emerald-dark)">${totalMetric > 0 ? '100.0%' : '0.0%'}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    `;

    els.sheetMeta.textContent = `Pivot Table · ${list.length} nhóm tổng hợp từ ${evaluated.length} dòng`;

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
    if (els.changelog) els.changelog.textContent = state.lastLog;
    if (els.btnTrim) els.btnTrim.classList.toggle('applied', state.flags.trimmed);
    if (els.btnDedup) els.btnDedup.classList.toggle('applied', state.flags.deduped);

    renderDqaInspector(evaluated);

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
      ? `Auto-correct: Đã chuẩn hóa ${changes} ô định dạng chữ và mã SKU (không chạm tới các ô trống Exception).`
      : 'Toàn bộ định dạng chữ và mã SKU đã chuẩn.';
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
      ? `Auto-correct: Đã lọc bỏ ${removed} bản ghi trùng mã PO (PO-2603, PO-2611). Còn ${state.orders.length}/${before} đơn duy nhất.`
      : 'Không còn bản ghi trùng mã PO.';
    render();
  }

  function verifySelectedException() {
    const evaluated = getEvaluatedRows();
    const rows = getFilteredSortedRows(evaluated);
    const activeRow = rows[state.selected.rowIdx];
    if (!activeRow || activeRow.status !== 'EXCEPTION') {
      state.lastLog = 'Hãy chọn một dòng đang ở trạng thái Chờ xác minh (đỏ/vàng) để thực hiện xác minh thủ công.';
      render();
      return;
    }
    state.verifiedIds.add(activeRow.id);
    state.lastLog = `Xác minh thủ công: Đã ghi nhận kiểm tra ${activeRow.po} — chuyển sang trạng thái Đã xác minh.`;
    render();
  }

  function resetAll() {
    state.orders = cloneOrders(RAW_ORDERS);
    state.master = cloneMaster(SKU_MASTER);
    state.verifiedIds.clear();
    state.flags = { trimmed: false, deduped: false };
    state.fixedCells.clear();
    state.search = '';
    state.statusFilter = 'ALL';
    state.issueFilter = 'ALL';
    els.searchInput.value = '';
    els.statusSelect.value = 'ALL';
    state.lastLog = 'Đã khôi phục 20 dòng dữ liệu thô giả lập (giữ nguyên toàn bộ lỗi & Exception ban đầu).';
    render();
  }

  function exportCsv() {
    const evaluated = getEvaluatedRows();
    const headers = ['Ma_PO', 'Ky', 'Khach_hang', 'Kenh_ban', 'Khu_vuc', 'Ma_SKU', 'So_luong', 'Gia_PO', 'Gia_Bao_gia', 'Chenh_lech', 'Ngay_giao', 'Phu_trach', 'Phan_loai'];
    const lines = [headers.join(',')];
    evaluated.forEach(r => {
      const vals = [
        r.po, r.period, `"${r.account}"`, channelLabel(r.channel), r.region, r.sku, r.qty,
        r.poPrice.toFixed(2),
        r.quotePrice !== null ? r.quotePrice.toFixed(2) : '#N/A',
        r.variance !== null ? r.variance.toFixed(2) : 'LỖI_SKU',
        r.etaDate || '',
        r.owner || '',
        STATUS_VI[r.status] || r.status,
      ];
      lines.push(vals.join(','));
    });
    const blob = new Blob(['\uFEFF' + lines.join('\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'mai_excel_lab_reconciled_demo.csv';
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    state.lastLog = `Đã xuất ${evaluated.length} dòng ra file mai_excel_lab_reconciled_demo.csv.`;
    if (els.changelog) els.changelog.textContent = state.lastLog;
  }

  els.btnTrim.addEventListener('click', applyTrimNormalize);
  els.btnDedup.addEventListener('click', applyRemoveDuplicates);
  if (els.btnVerifyRow) els.btnVerifyRow.addEventListener('click', verifySelectedException);
  els.btnReset.addEventListener('click', resetAll);
  els.btnExport.addEventListener('click', exportCsv);

  els.searchInput.addEventListener('input', e => {
    state.search = e.target.value;
    if (state.search.trim() && state.activeSheet !== 'orders') state.activeSheet = 'orders';
    render();
  });

  els.statusSelect.addEventListener('change', e => {
    state.statusFilter = e.target.value;
    state.issueFilter = 'ALL';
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
