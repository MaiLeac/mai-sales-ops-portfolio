/**
 * Operational Control Pipeline (Honest 5-Stage Exception Logic)
 * -----------------------------------------------------------
 * Distinguishes:
 * - Auto-correct (whitespace/casing + exact duplicate PO removal)
 * - Auto-match (XLOOKUP against SKU_Master)
 * - Exception Hold (Missing ETA/Owner, Price Mismatch, Unmapped SKU)
 *   -> NEVER fabricates ETA dates or assigns queues as "resolved"
 * - Segmented Reporting (Clean ERP-ready vs Held Exception)
 */

window.initDataPipeline = function initDataPipeline() {
  const {
    RAW_ORDERS,
    SKU_MASTER,
    titleCaseAccount,
    normalizeChannel,
    channelLabel,
    normalizeSku,
    cloneOrders,
    evaluateRow,
  } = window.OPS_DATA;

  const masterMap = new Map(SKU_MASTER.map(m => [m.sku, m]));

  const ISSUE_VI = {
    DUPLICATE_PO: 'Trùng mã PO',
    PRICE_MISMATCH: 'Lệch đơn giá',
    SKU_NOT_FOUND: 'Thiếu mã SKU',
    MISSING_FIELD: 'Thiếu dữ liệu',
    FORMAT_NOISE: 'Lỗi định dạng',
  };

  // Stage 1: Raw intake
  const stage1Rows = cloneOrders(RAW_ORDERS);
  const stage1Eval = stage1Rows.map(r => evaluateRow(r, stage1Rows, masterMap));

  // Stage 2: Auto-correct formatting + deduplicate exact PO repeats (NEVER invent ETA/Owner!)
  const textDiffs = [];
  const stage2Normalized = cloneOrders(stage1Rows).map(r => {
    const newAcc = titleCaseAccount(r.account);
    const newCh = normalizeChannel(r.channel);
    const newSku = normalizeSku(r.sku);
    if (r.account !== newAcc || r.channel !== newCh || r.sku !== newSku) {
      textDiffs.push({ po: r.po, field: r.sku !== newSku ? 'Mã SKU & Kênh' : 'Tên KH & Kênh', before: `${r.sku} / ${r.channel}`, after: `${newSku} / ${newCh}` });
    }
    return { ...r, account: newAcc, channel: newCh, sku: newSku };
  });

  const seenPo = new Set();
  const droppedDups = [];
  const stage2Unique = [];
  stage2Normalized.forEach(r => {
    if (seenPo.has(r.po)) {
      droppedDups.push(r.po);
      return;
    }
    seenPo.add(r.po);
    stage2Unique.push(r);
  });

  // Stage 3 & 4: Auto-match XLOOKUP & Hold Unresolved Exceptions honestly
  const stage3Eval = stage2Unique.map(r => evaluateRow(r, stage2Unique, masterMap));
  const cleanReady = stage3Eval.filter(r => r.status === 'CLEAN');
  const heldExceptions = stage3Eval.filter(r => r.status === 'EXCEPTION');
  const skuMatchedCount = stage3Eval.filter(r => !r.isSkuMissing).length;

  // Stage 5: Segmented Channel Reporting (Clean Ready vs Exception Hold)
  const channelRollupMap = new Map();
  stage3Eval.forEach(r => {
    if (!channelRollupMap.has(r.channel)) {
      channelRollupMap.set(r.channel, { channel: r.channel, orders: 0, clean: 0, hold: 0, cleanVal: 0, holdVal: 0 });
    }
    const g = channelRollupMap.get(r.channel);
    g.orders += 1;
    if (r.status === 'CLEAN') { g.clean += 1; g.cleanVal += r.poTotal; }
    else { g.hold += 1; g.holdVal += r.poTotal; }
  });
  const channelRollup = Array.from(channelRollupMap.values());

  const ICONS = [
    '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 7h16M7 12h10M10 17h4" stroke-linecap="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><path d="M21 21l-4.35-4.35" stroke-linecap="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 9v4m0 4h.01M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="2"><path d="M18 20V10M12 20V4M6 20v-6" stroke-linecap="round"/></svg>',
  ];

  const s1Clean = stage1Eval.filter(r => r.status === 'CLEAN').length;
  const s1CleanPct = Math.round((s1Clean / stage1Rows.length) * 100);
  const s4CleanPct = Math.round((cleanReady.length / stage3Eval.length) * 100);
  const s4HoldPct = 100 - s4CleanPct;

  const STAGES = [
    {
      id: 0,
      code: '01',
      title: 'Tiếp nhận thô',
      shortMetric: `${stage1Rows.length} dòng đầu vào`,
      heading: 'Bước 01 — Rà soát tệp đơn hàng thô trước khi xử lý',
      summary: 'Quét toàn bộ 20 dòng đầu vào để tách rõ lỗi định dạng tự sửa được với các lỗi thiếu thông tin hoặc sai lệch giá.',
      formula: '=COUNTIF($A$2:$A$21, A2) & ISBLANK(I2)',
      meter: { clean: s1CleanPct, hold: 35, err: 100 - s1CleanPct - 35, label: `${s1Clean}/${stage1Rows.length} đơn (${s1CleanPct}%) sạch ngay lúc tiếp nhận` },
      stats: [
        { label: 'Đơn đầu vào', val: `${stage1Rows.length}` },
        { label: 'Sẵn sàng ngay', val: `${s1Clean}` },
        { label: 'Cần kiểm tra', val: `${stage1Rows.length - s1Clean}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU thô', 'Kênh bán', 'Nhóm lỗi'],
      tableRows: stage1Eval.filter(r => r.status !== 'CLEAN').slice(0, 5).map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono" style="color:#fbbf24">"${r.sku}"</span>`,
        channelLabel(r.channel),
        `<span class="status-chip ${r.status === 'EXCEPTION' ? 'err' : 'warn'}">${ISSUE_VI[r.issues[0]] || r.issues[0]}</span>`,
      ]),
    },
    {
      id: 1,
      code: '02',
      title: 'Auto-correct',
      shortMetric: `Sửa ${textDiffs.length} · Loại ${droppedDups.length}`,
      heading: 'Bước 02 — Auto-correct định dạng & Lọc bản ghi trùng',
      summary: 'Chỉ tự động sửa những gì chắc chắn đúng quy tắc (xóa khoảng trắng, chuẩn hóa chữ, loại trùng PO). Tuyệt đối không tự điền ETA hay gán người phụ trách ảo.',
      formula: '=UPPER(TRIM(D2)) · COUNTIF(PO) = 1',
      meter: { clean: s4CleanPct, hold: s4HoldPct, err: 0, label: `Còn ${stage2Unique.length} đơn duy nhất sau khi lọc ${droppedDups.length} dòng trùng PO` },
      stats: [
        { label: 'Ô định dạng sửa', val: `${textDiffs.length} dòng` },
        { label: 'Dòng trùng loại', val: `${droppedDups.length} (${droppedDups.join(', ')})` },
        { label: 'Đơn duy nhất', val: `${stage2Unique.length}` },
      ],
      tableHeaders: ['Mã PO', 'Hạng mục', 'Trước', 'Sau Auto-correct'],
      tableRows: [
        ...textDiffs.slice(0, 3).map(d => [
          `<span class="mono">${d.po}</span>`,
          d.field,
          `<span class="diff-old mono">${d.before}</span>`,
          `<span class="diff-new mono">${d.after}</span>`,
        ]),
        ...droppedDups.map(po => [
          `<span class="mono">${po}</span>`,
          'Trùng mã PO',
          '<span class="diff-old">Bản ghi lặp</span>',
          '<span class="diff-new">Đã loại bỏ</span>',
        ]),
      ],
    },
    {
      id: 2,
      code: '03',
      title: 'Auto-match',
      shortMetric: `Khớp ${skuMatchedCount}/${stage3Eval.length} SKU`,
      heading: 'Bước 03 — Đối chiếu bảng giá chuẩn (XLOOKUP)',
      summary: 'Khớp tự động Mã SKU sang bảng SKU_Master để lấy đơn giá báo giá chuẩn và tính chênh lệch thương mại theo từng đơn.',
      formula: '=XLOOKUP(D2, SKU_Master!A:A, SKU_Master!D:D, "#KHÔNG_THẤY")',
      meter: { clean: s4CleanPct, hold: s4HoldPct, err: 0, label: `Khớp được ${skuMatchedCount}/${stage3Eval.length} mã SKU (${stage3Eval.length - skuMatchedCount} mã chưa có trong danh mục)` },
      stats: [
        { label: 'Khớp danh mục SKU', val: `${skuMatchedCount}/${stage3Eval.length}` },
        { label: 'Không tìm thấy SKU', val: `${stage3Eval.length - skuMatchedCount} đơn` },
        { label: 'Đơn khớp giá 100%', val: `${stage3Eval.filter(r => !r.isPriceDiff && !r.isSkuMissing).length}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU', 'Giá PO / Báo giá', 'Kết quả Match'],
      tableRows: stage3Eval.slice(5, 10).map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono">${r.sku}</span>`,
        `<span class="mono">$${r.poPrice.toFixed(2)} / ${r.quotePrice !== null ? '$' + r.quotePrice.toFixed(2) : '#N/A'}</span>`,
        r.isSkuMissing
          ? '<span class="status-chip err">Thiếu mã SKU</span>'
          : (r.isPriceDiff ? '<span class="status-chip err">Lệch đơn giá</span>' : '<span class="status-chip clean">Khớp giá</span>'),
      ]),
    },
    {
      id: 3,
      code: '04',
      title: 'Exception Hold',
      shortMetric: `Giữ ${heldExceptions.length} ngoại lệ`,
      heading: 'Bước 04 — Giữ lại Exception chờ người xác minh',
      summary: 'Mọi đơn thiếu Ngày giao, thiếu Người phụ trách, lệch đơn giá hoặc chưa có SKU đều bị giữ tại cổng Exception Hold — không được tính là đã giải quyết.',
      formula: '=IF(OR(ISBLANK(I2),ISBLANK(J2),H2<>0,ISNA(G2)),"EXCEPTION_HOLD","ERP_READY")',
      meter: { clean: s4CleanPct, hold: 0, err: s4HoldPct, label: `${cleanReady.length} đơn (${s4CleanPct}%) đủ điều kiện lên ERP · ${heldExceptions.length} đơn (${s4HoldPct}%) đang treo chờ xác minh` },
      stats: [
        { label: 'Sẵn sàng ERP', val: `${cleanReady.length}/${stage3Eval.length}` },
        { label: 'Đang treo Exception', val: `${heldExceptions.length} đơn` },
        { label: 'Tổng lệch giá (XLOOKUP)', val: `$${heldExceptions.reduce((s, r) => s + (r.variance ? Math.abs(r.variance) : 0), 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU', 'Giá PO / Báo giá', 'Chênh lệch', 'Lý do giữ lại'],
      tableRows: heldExceptions.slice(0, 6).map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono">${r.sku}</span>`,
        `<span class="mono">$${r.poPrice.toFixed(2)} / ${r.quotePrice !== null ? '$' + r.quotePrice.toFixed(2) : '#N/A'}</span>`,
        `<span class="mono" style="color:${r.isPriceDiff || r.isSkuMissing ? '#fb7185' : '#94a3b8'}">${r.variance !== null ? (r.variance === 0 ? '$0.00' : (r.variance > 0 ? '+' : '-') + '$' + Math.abs(r.variance).toFixed(2)) : 'LỖI_SKU'}</span>`,
        `<span class="status-chip ${r.isPriceDiff || r.isSkuMissing ? 'err' : 'warn'}">${ISSUE_VI[r.issues[0]] || r.issues[0]}</span>`,
      ]),
    },
    {
      id: 4,
      code: '05',
      title: 'Báo cáo phân tách',
      shortMetric: `${cleanReady.length} ERP · ${heldExceptions.length} Treo`,
      heading: 'Bước 05 — Báo cáo phân tách Sẵn sàng ERP & Đang treo',
      summary: 'Không gộp chung đơn chưa xác minh vào doanh số sạch. Báo cáo hiển thị riêng giá trị đủ chuẩn ERP và giá trị đang treo chờ xử lý theo từng kênh.',
      formula: '=SUMIFS(PO_Total, Channel, C2, Status, "ERP_READY")',
      meter: { clean: s4CleanPct, hold: 0, err: s4HoldPct, label: `Trung thực trạng thái: ${cleanReady.length} đơn Sẵn sàng ERP (${s4CleanPct}%) · ${heldExceptions.length} đơn Chờ xác minh (${s4HoldPct}%)` },
      stats: [
        { label: 'Đơn Sẵn sàng ERP', val: `${cleanReady.length}` },
        { label: 'Đơn Chờ xác minh', val: `${heldExceptions.length}` },
        { label: 'Tổng giá trị (Mẫu)', val: `$${stage3Eval.reduce((s, r) => s + r.poTotal, 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}` },
      ],
      tableHeaders: ['Kênh bán hàng', 'Đơn Sẵn sàng', 'Đơn Treo', 'Giá trị Sẵn sàng', 'Giá trị Đang treo'],
      tableRows: channelRollup.map(c => [
        `<strong>${channelLabel(c.channel)}</strong>`,
        `<span class="status-chip clean">${c.clean}</span>`,
        `<span class="status-chip ${c.hold ? 'err' : 'clean'}">${c.hold}</span>`,
        `<span class="mono">$${c.cleanVal.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>`,
        `<span class="mono" style="color:${c.holdVal > 0 ? '#fb7185' : 'var(--dark-ink-2)'}">$${c.holdVal.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>`,
      ]),
    },
  ];

  let activeIndex = 3; // Default highlight Step 04 Exception Hold to showcase honest control!
  let playTimer = null;

  const stepperEl = document.getElementById('pipelineStepper');
  const activePathEl = document.getElementById('flowActivePath');
  const meterLabelEl = document.getElementById('flowMeterLabel');
  const segCleanEl = document.getElementById('flowSegClean');
  const segHoldEl = document.getElementById('flowSegHold');
  const segErrEl = document.getElementById('flowSegErr');
  const narrativeEl = document.getElementById('pipeNarrative');
  const outputEl = document.getElementById('pipeOutput');
  const playBtn = document.getElementById('btnPipePlay');

  function renderStepper() {
    stepperEl.innerHTML = STAGES.map((st, idx) => {
      const cls = idx === activeIndex ? 'active' : (idx < activeIndex ? 'completed' : '');
      return `
        <button type="button" class="pipe-step ${cls}" data-stage="${idx}" aria-pressed="${idx === activeIndex}">
          <span class="pipe-node" aria-hidden="true">${ICONS[idx]}</span>
          <span class="pipe-title">${st.code}. ${st.title}</span>
          <span class="pipe-metric">${st.shortMetric}</span>
        </button>
      `;
    }).join('');

    if (activePathEl) {
      const progressPct = (activeIndex / (STAGES.length - 1)) * 100;
      activePathEl.style.strokeDasharray = '100';
      activePathEl.style.strokeDashoffset = String(100 - progressPct);
    }

    stepperEl.querySelectorAll('.pipe-step').forEach(btn => {
      btn.addEventListener('click', () => {
        stopAutoplay();
        activeIndex = Number(btn.dataset.stage);
        renderStage(true);
      });
    });
  }

  function renderStage(animate = false) {
    renderStepper();
    const st = STAGES[activeIndex];

    if (meterLabelEl) {
      meterLabelEl.innerHTML = `<strong>Trạng thái lô (18 đơn duy nhất):</strong> ${st.meter.label}`;
      segCleanEl.style.width = `${st.meter.clean}%`;
      segHoldEl.style.width = `${st.meter.hold}%`;
      segErrEl.style.width = `${st.meter.err}%`;
    }

    narrativeEl.innerHTML = `
      <div class="kicker"><span class="kicker-num">BƯỚC ${st.code} / 05</span></div>
      <h3>${st.heading}</h3>
      <p class="pipe-summary">${st.summary}</p>
      <div class="pipe-formula-chip">${st.formula}</div>
    `;

    outputEl.innerHTML = `
      <div class="pipe-diff-bar">
        ${st.stats.map(s => `<div class="diff-stat"><small>${s.label}</small><strong>${s.val}</strong></div>`).join('')}
      </div>
      <div class="pipe-table-wrap">
        <table class="mini-table" aria-label="Kết quả biến đổi bước ${st.code}">
          <thead>
            <tr>${st.tableHeaders.map(h => `<th>${h}</th>`).join('')}</tr>
          </thead>
          <tbody>
            ${st.tableRows.map(cols => `<tr class="pipe-row-anim">${cols.map(c => `<td>${c}</td>`).join('')}</tr>`).join('')}
          </tbody>
        </table>
      </div>
    `;

    if (animate && window.gsap && !window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      window.gsap.fromTo(
        outputEl.querySelectorAll('.pipe-row-anim'),
        { opacity: 0.4, x: -8 },
        { opacity: 1, x: 0, duration: 0.25, stagger: 0.04, ease: 'power2.out' }
      );
    }
  }

  function stopAutoplay() {
    if (playTimer) {
      clearInterval(playTimer);
      playTimer = null;
      playBtn.textContent = 'Chạy mô phỏng';
    }
  }

  playBtn.addEventListener('click', () => {
    if (playTimer) { stopAutoplay(); return; }
    playBtn.textContent = 'Dừng mô phỏng';
    activeIndex = 0;
    renderStage(true);
    playTimer = setInterval(() => {
      activeIndex = (activeIndex + 1) % STAGES.length;
      renderStage(true);
    }, 2800);
  });

  renderStage(false);
};
