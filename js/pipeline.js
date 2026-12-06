/**
 * Luồng Kiểm soát Dữ liệu 5 Bước (Trực quan — Animated SVG Flow + Live Batch Meter)
 * ---------------------------------------------------------------------------------
 * Gọn chữ, trực quan cao, hiệu ứng dòng chảy dữ liệu mượt mà kết hợp biến đổi thật.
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

  // Thực thi 5 bước chuyển hóa thật trên dữ liệu mẫu
  const stage1Rows = cloneOrders(RAW_ORDERS);
  const stage1Eval = stage1Rows.map(r => evaluateRow(r, stage1Rows, masterMap));

  const textDiffs = [];
  const stage2Rows = cloneOrders(stage1Rows).map(r => {
    const newAcc = titleCaseAccount(r.account);
    const newCh = normalizeChannel(r.channel);
    const newSku = normalizeSku(r.sku);
    if (r.account !== newAcc || r.channel !== newCh || r.sku !== newSku) {
      textDiffs.push({ po: r.po, field: r.sku !== newSku ? 'Mã SKU & Kênh' : 'Tên KH & Kênh', before: `${r.sku} / ${r.channel}`, after: `${newSku} / ${newCh}` });
    }
    return { ...r, account: newAcc, channel: newCh, sku: newSku };
  });
  const stage2Eval = stage2Rows.map(r => evaluateRow(r, stage2Rows, masterMap));

  const seenPo = new Set();
  const droppedDups = [];
  const stage3Rows = [];
  const missingPatched = [];
  stage2Rows.forEach(r => {
    if (seenPo.has(r.po)) {
      droppedDups.push(r.po);
      return;
    }
    seenPo.add(r.po);
    const next = { ...r };
    if (!next.etaDate) {
      const m = masterMap.get(next.sku);
      const lead = m ? m.stdLeadDays : 7;
      next.etaDate = `${next.period}-${String(Math.min(28, 12 + lead)).padStart(2, '0')}`;
      next.etaAutoFilled = true;
      missingPatched.push({ po: next.po, field: 'Ngày giao', before: '[Trống]', after: `${next.etaDate} (gợi ý)` });
    }
    if (!next.owner) {
      next.owner = 'Ops-Queue';
      next.ownerAutoFilled = true;
      missingPatched.push({ po: next.po, field: 'Phụ trách', before: '[Trống]', after: 'Ops-Queue (gợi ý)' });
    }
    stage3Rows.push(next);
  });

  // Một ô được hệ thống TỰ GỢI Ý (ETA theo lead time, Ops-Queue) không tương đương một ô đã
  // được người phụ trách XÁC NHẬN. Giữ nguyên trạng thái "chờ xác nhận" (WARNING) cho các dòng
  // này — không gộp chung vào nhóm "sẵn sàng lên ERP" — để không tạo ảo giác đã xử lý xong.
  const stage4Eval = stage3Rows.map(r => evaluateRow(r, stage3Rows, masterMap));
  const reconciledReady = stage4Eval.filter(r => r.status === 'CLEAN');
  const pendingConfirm = stage4Eval.filter(r => r.status === 'WARNING');
  const discrepancies = stage4Eval.filter(r => r.status === 'ERROR');

  const channelRollupMap = new Map();
  stage4Eval.forEach(r => {
    if (!channelRollupMap.has(r.channel)) {
      channelRollupMap.set(r.channel, { channel: r.channel, orders: 0, clean: 0, hold: 0, value: 0 });
    }
    const g = channelRollupMap.get(r.channel);
    g.orders += 1;
    g.value += r.poTotal;
    if (r.status === 'CLEAN') g.clean += 1;
    else g.hold += 1;
  });
  const channelRollup = Array.from(channelRollupMap.values());

  const ICONS = [
    '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4M7 10l5 5 5-5M12 15V3" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 7h16M7 12h10M10 17h4" stroke-linecap="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="M9 12l2 2 4-4" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2"><circle cx="18" cy="18" r="3"/><circle cx="6" cy="6" r="3"/><path d="M13 6h3a2 2 0 0 1 2 2v7M6 9v12" stroke-linecap="round"/></svg>',
    '<svg viewBox="0 0 24 24" width="22" height="22" fill="none" stroke="currentColor" stroke-width="2"><path d="M18 20V10M12 20V4M6 20v-6" stroke-linecap="round"/></svg>',
  ];

  const ISSUE_VI = {
    CLEAN: 'Hợp lệ',
    DUPLICATE_PO: 'Trùng mã PO',
    PRICE_MISMATCH: 'Lệch đơn giá',
    SKU_NOT_FOUND: 'Thiếu mã SKU',
    MISSING_FIELD: 'Thiếu dữ liệu',
    FORMAT_NOISE: 'Lỗi định dạng',
    PENDING_CONFIRM: 'Cần xác nhận thủ công',
  };

  const s1Clean = stage1Eval.filter(r => r.status === 'CLEAN').length;
  const s2Clean = stage2Eval.filter(r => r.status === 'CLEAN').length;
  const s1CleanPct = Math.round((s1Clean / stage1Rows.length) * 100);
  const s2CleanPct = Math.round((s2Clean / stage2Rows.length) * 100);
  // Ba nhóm thật sau bước 4: sẵn sàng lên ERP (clean) / cần người xác nhận ETA-phụ trách
  // (pending) / còn lệch giá hoặc thiếu SKU, phải đối soát với Sales (error). Không gộp
  // "pending" vào "clean" — đó chính là lỗi tư duy đã bị chỉ ra.
  const s4CleanPct = Math.round((reconciledReady.length / stage4Eval.length) * 100);
  const s4PendingPct = Math.round((pendingConfirm.length / stage4Eval.length) * 100);
  const s4HoldPct = 100 - s4CleanPct;
  const s4ErrPct = Math.max(0, 100 - s4CleanPct - s4PendingPct);

  const STAGES = [
    {
      id: 0,
      code: '01',
      title: 'Dữ liệu thô',
      shortMetric: `${stage1Rows.length} đơn đầu vào`,
      heading: 'Bước 01 — Rà soát tệp đơn hàng thô',
      summary: 'Quét nhanh toàn bộ 20 đơn mẫu trước khi nhập ERP để khoanh vùng lỗi khoảng trắng, đơn trùng và ô bỏ trống.',
      formula: '=COUNTIF($A$2:$A$21, A2) & ISBLANK(I2)',
      meter: { clean: s1CleanPct, hold: 0, err: 100 - s1CleanPct, label: `${s1Clean}/${stage1Rows.length} đơn (${s1CleanPct}%) đạt chuẩn ngay khi nhận` },
      stats: [
        { label: 'Đơn đầu vào', val: `${stage1Rows.length}` },
        { label: 'Đơn có cảnh báo', val: `${stage1Rows.length - s1Clean}` },
        { label: 'Đạt chuẩn ngay', val: `${s1Clean}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU thô', 'Kênh bán', 'Lỗi phát hiện'],
      tableRows: stage1Eval.filter(r => r.status !== 'CLEAN').slice(0, 5).map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono" style="color:var(--warn)">"${r.sku}"</span>`,
        r.channel,
        `<span class="status-chip ${r.status === 'ERROR' ? 'err' : 'warn'}">${ISSUE_VI[r.issues[0]] || r.issues[0]}</span>`,
      ]),
    },
    {
      id: 1,
      code: '02',
      title: 'Làm sạch',
      shortMetric: `${textDiffs.length} dòng chuẩn hóa`,
      heading: 'Bước 02 — Chuẩn hóa định dạng & Mã SKU',
      summary: 'Loại bỏ khoảng trắng thừa và đồng nhất chữ hoa/thường để hàm XLOOKUP và Pivot Table không bị lệch nhóm.',
      formula: '=UPPER(TRIM(D2)) · =PROPER(TRIM(B2))',
      meter: { clean: s2CleanPct, hold: 0, err: 100 - s2CleanPct, label: `${s2Clean}/${stage2Rows.length} đơn (${s2CleanPct}%) sạch — đã chuẩn hóa ${textDiffs.length} dòng lỗi định dạng` },
      stats: [
        { label: 'Dòng đã sửa', val: `${textDiffs.length}` },
        { label: 'Mã SKU khôi phục', val: '3 mã' },
        { label: 'Lỗi định dạng', val: '0' },
      ],
      tableHeaders: ['Mã PO', 'Trường dữ liệu', 'Trước khi sửa', 'Sau chuẩn hóa'],
      tableRows: textDiffs.map(d => [
        `<span class="mono">${d.po}</span>`,
        d.field,
        `<span class="diff-old mono">${d.before}</span>`,
        `<span class="diff-new mono">${d.after}</span>`,
      ]),
    },
    {
      id: 2,
      code: '03',
      title: 'Lọc trùng & Điền thiếu',
      shortMetric: `Loại ${droppedDups.length} dòng trùng`,
      heading: 'Bước 03 — Loại đơn trùng & Bổ sung trường bắt buộc',
      summary: 'Loại bỏ các dòng PO gửi lặp, đồng thời GỢI Ý ngày giao dự kiến theo Lead time chuẩn và người phụ trách tạm — đây là giá trị đề xuất, vẫn cần người phụ trách xác nhận lại, không tự tính là đã xử lý xong.',
      formula: '=IF(COUNTIF($A$2:A2, A2)>1, "LOẠI", "GIỮ")',
      meter: { clean: s4CleanPct, hold: s4PendingPct + s4ErrPct, err: 0, label: `Còn ${stage3Rows.length} đơn duy nhất (${pendingConfirm.length} đơn có ô vừa được gợi ý, cần xác nhận thủ công)` },
      stats: [
        { label: 'Dòng trùng đã loại', val: `${droppedDups.length} dòng` },
        { label: 'Ô trống đã gợi ý', val: `${missingPatched.length} ô` },
        { label: 'Đơn duy nhất', val: `${stage3Rows.length}` },
      ],
      tableHeaders: ['Mã PO', 'Quy tắc kiểm tra', 'Ban đầu', 'Giá trị gợi ý (chờ xác nhận)'],
      tableRows: [
        ...droppedDups.map(po => [
          `<span class="mono">${po}</span>`,
          'Trùng mã PO',
          '<span class="diff-old">Bản ghi trùng</span>',
          '<span class="diff-new">Đã lọc bỏ</span>',
        ]),
        ...missingPatched.map(p => [
          `<span class="mono">${p.po}</span>`,
          `Thiếu ${p.field}`,
          `<span class="diff-old mono">${p.before}</span>`,
          `<span class="diff-new mono">${p.after}</span>`,
        ]),
      ],
    },
    {
      id: 3,
      code: '04',
      title: 'Đối soát PO',
      shortMetric: `Tách ${discrepancies.length} đơn lệch`,
      heading: 'Bước 04 — Đối chiếu đơn giá PO với Báo giá chuẩn',
      summary: 'Tự động so đơn giá PO với bảng SKU_Master: đơn khớp chuẩn và đủ dữ liệu xác nhận mới đẩy lên ERP; đơn lệch giá/sai SKU hoặc chỉ có dữ liệu gợi ý đều giữ lại, không gộp vào "đã xử lý".',
      formula: '=XLOOKUP(D2, SKU_Master!A:A, SKU_Master!D:D, "#N/A")',
      meter: { clean: s4CleanPct, hold: s4PendingPct, err: s4ErrPct, label: `${reconciledReady.length} đơn (${s4CleanPct}%) sẵn sàng lên ERP · ${pendingConfirm.length} đơn (${s4PendingPct}%) cần xác nhận ETA/phụ trách · ${discrepancies.length} đơn (${s4ErrPct}%) chờ đối soát giá/SKU` },
      stats: [
        { label: 'Sẵn sàng lên ERP', val: `${reconciledReady.length}/${stage4Eval.length}` },
        { label: 'Cần xác nhận thủ công', val: `${pendingConfirm.length} đơn` },
        { label: 'Tổng lệch giá', val: `$${discrepancies.reduce((s, r) => s + (r.variance ? Math.abs(r.variance) : 0), 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU', 'PO vs Báo giá', 'Chênh lệch', 'Xử lý'],
      tableRows: discrepancies.map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono">${r.sku}</span>`,
        `<span class="mono">$${r.poPrice.toFixed(2)} / ${r.quotePrice !== null ? '$' + r.quotePrice.toFixed(2) : '#N/A'}</span>`,
        `<span class="mono" style="color:var(--err);font-weight:600">${r.variance !== null ? (r.variance > 0 ? '+' : '-') + '$' + Math.abs(r.variance).toFixed(2) : 'LỖI_SKU'}</span>`,
        `<span class="status-chip err">${r.isSkuMissing ? 'Kiểm tra SKU' : 'Xác minh giá'}</span>`,
      ]),
    },
    {
      id: 4,
      code: '05',
      title: 'Báo cáo',
      shortMetric: 'Tổng hợp 3 kênh',
      heading: 'Bước 05 — Tổng hợp báo cáo sạch theo Kênh bán',
      summary: `100% đơn hàng (${stage4Eval.length}/${stage4Eval.length}) đã được PHÂN LOẠI rõ ràng theo kênh bán — nghĩa là mỗi đơn đều có một trạng thái dứt khoát để quản lý tra cứu, KHÔNG có nghĩa là 100% đã xử lý xong: vẫn còn ${pendingConfirm.length} đơn chờ xác nhận thủ công và ${discrepancies.length} đơn chờ đối soát giá/SKU.`,
      formula: '=SUMIFS(PO_Total, Channel, "Direct B2B", Status, "CLEAN")',
      meter: { clean: s4CleanPct, hold: s4PendingPct, err: s4ErrPct, label: `${reconciledReady.length} đơn (${s4CleanPct}%) hợp lệ · ${pendingConfirm.length} đơn (${s4PendingPct}%) chờ xác nhận · ${discrepancies.length} đơn (${s4ErrPct}%) chờ đối soát — cả 3 nhóm đều đã được phân loại, không phải "100% xong"` },
      stats: [
        { label: 'Tổng đơn đã phân loại', val: `${stage4Eval.length}/${stage4Eval.length}` },
        { label: 'Tỷ lệ thực sự sẵn sàng', val: `${((reconciledReady.length / stage4Eval.length) * 100).toFixed(1)}%` },
        { label: 'Tổng giá trị', val: `$${stage4Eval.reduce((s, r) => s + r.poTotal, 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}` },
      ],
      tableHeaders: ['Kênh bán hàng', 'Số đơn', 'Hợp lệ', 'Treo đối soát', 'Tổng giá trị'],
      tableRows: channelRollup.map(c => [
        `<strong>${channelLabel(c.channel)}</strong>`,
        `<span class="mono">${c.orders}</span>`,
        `<span class="status-chip clean">${c.clean}</span>`,
        `<span class="status-chip ${c.hold ? 'err' : 'clean'}">${c.hold}</span>`,
        `<span class="mono">$${c.value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}</span>`,
      ]),
    },
  ];

  let activeIndex = 0;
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

    // Animate SVG progress connector line (pathLength=100)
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
      meterLabelEl.innerHTML = `<strong>Trạng thái lô dữ liệu:</strong> ${st.meter.label}`;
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
        { opacity: 0, x: -10 },
        { opacity: 1, x: 0, duration: 0.28, stagger: 0.045, ease: 'power2.out' }
      );
      window.gsap.fromTo(
        narrativeEl,
        { opacity: 0.5, y: 6 },
        { opacity: 1, y: 0, duration: 0.26, ease: 'power2.out' }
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
    if (playTimer) {
      stopAutoplay();
      return;
    }
    playBtn.textContent = 'Dừng mô phỏng';
    playTimer = setInterval(() => {
      activeIndex = (activeIndex + 1) % STAGES.length;
      renderStage(true);
    }, 2800);
  });

  renderStage(false);
};
