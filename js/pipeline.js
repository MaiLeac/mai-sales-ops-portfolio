/**
 * Quy trình Xử lý & Kiểm soát Dữ liệu Đơn hàng (5 bước — Tiếng Việt)
 * -------------------------------------------------------------------
 * Thực thi biến đổi thực tế trên tập dữ liệu giả lập OPS_DATA.RAW_ORDERS:
 * 01 Dữ liệu thô -> 02 Làm sạch -> 03 Kiểm tra hợp lệ -> 04 Đối soát PO & Báo giá -> 05 Tổng hợp báo cáo
 */

window.initDataPipeline = function initDataPipeline() {
  const {
    RAW_ORDERS,
    SKU_MASTER,
    titleCaseAccount,
    normalizeChannel,
    normalizeSku,
    cloneOrders,
    evaluateRow,
  } = window.OPS_DATA;

  const masterMap = new Map(SKU_MASTER.map(m => [m.sku, m]));

  const stage1Rows = cloneOrders(RAW_ORDERS);
  const stage1Eval = stage1Rows.map(r => evaluateRow(r, stage1Rows, masterMap));

  const textDiffs = [];
  const stage2Rows = cloneOrders(stage1Rows).map(r => {
    const oldAcc = r.account;
    const oldCh = r.channel;
    const oldSku = r.sku;
    const newAcc = titleCaseAccount(oldAcc);
    const newCh = normalizeChannel(oldCh);
    const newSku = normalizeSku(oldSku);
    if (oldAcc !== newAcc || oldCh !== newCh || oldSku !== newSku) {
      textDiffs.push({ po: r.po, field: oldSku !== newSku ? 'Mã SKU & Kênh' : 'Định dạng chữ', before: `${oldSku} / ${oldCh}`, after: `${newSku} / ${newCh}` });
    }
    return { ...r, account: newAcc, channel: newCh, sku: newSku };
  });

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
      missingPatched.push({ po: next.po, field: 'Ngày giao (ETA)', before: '[TRỐNG]', after: next.etaDate });
    }
    if (!next.owner) {
      next.owner = 'Ops-Queue';
      missingPatched.push({ po: next.po, field: 'Phụ trách đơn', before: '[TRỐNG]', after: 'Ops-Queue' });
    }
    stage3Rows.push(next);
  });

  const stage4Eval = stage3Rows.map(r => evaluateRow(r, stage3Rows, masterMap));
  const discrepancies = stage4Eval.filter(r => r.isPriceDiff || r.isSkuMissing);
  const reconciledReady = stage4Eval.filter(r => !r.isPriceDiff && !r.isSkuMissing);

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

  const STAGES = [
    {
      id: 0,
      code: '01',
      title: 'Dữ liệu thô',
      shortMetric: `${stage1Rows.length} dòng PO đầu vào`,
      heading: 'Bước 01 — Tiếp nhận tệp đơn hàng thô chưa kiểm soát',
      problem: 'Đơn đặt hàng gửi qua email, cổng khách hàng hoặc xuất từ CRM thường lẫn khoảng trắng thừa, chữ hoa/thường không đồng nhất, gửi trùng PO và bỏ trống trường bắt buộc.',
      action: 'Quét sơ bộ toàn bộ 20 dòng đơn hàng giả lập trước khi nhập vào hệ thống ERP để nhận diện đầy đủ các nhóm lỗi.',
      outputNote: 'Không bao giờ nhập thẳng dữ liệu thô vào ERP — mọi sai lệch đều được khoanh vùng trước khi xử lý.',
      stats: [
        { label: 'Tổng dòng đầu vào', val: `${stage1Rows.length}` },
        { label: 'Dòng có lỗi / thiếu', val: `${stage1Eval.filter(r => r.status !== 'CLEAN').length}` },
        { label: 'Đạt chuẩn ngay', val: `${stage1Eval.filter(r => r.status === 'CLEAN').length}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU thô', 'Kênh bán thô', 'Ngày giao / Phụ trách', 'Lỗi phát hiện'],
      tableRows: stage1Eval.filter(r => r.status !== 'CLEAN').slice(0, 6).map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono" style="color:#b45309">"${r.sku}"</span>`,
        r.channel,
        `${r.etaDate || '[TRỐNG]'} / ${r.owner || '[TRỐNG]'}`,
        `<span class="status-chip ${r.status === 'ERROR' ? 'err' : 'warn'}">${r.issues.join(', ')}</span>`,
      ]),
    },
    {
      id: 1,
      code: '02',
      title: 'Làm sạch',
      shortMetric: `${textDiffs.length} dòng chuẩn hóa`,
      heading: 'Bước 02 — Chuẩn hóa định dạng văn bản & Mã SKU',
      problem: 'Khoảng trắng thừa và mã SKU viết thường (vd: "  cnc-ss304-02 ") làm công thức XLOOKUP trả lỗi #N/A và làm Pivot Table tách sai nhóm kênh bán hàng.',
      action: 'Áp dụng TRIM(), UPPER() cho cột Mã SKU, chuẩn hóa viết hoa tên khách hàng và đồng nhất tên Kênh bán trên toàn bộ bảng.',
      outputNote: '3 mã SKU bị lỗi định dạng đã khớp hoàn toàn với danh mục chuẩn SKU_Master.',
      stats: [
        { label: 'Dòng đã chuẩn hóa', val: `${textDiffs.length}` },
        { label: 'Mã SKU khôi phục', val: '3 mã' },
        { label: 'Lỗi định dạng còn lại', val: '0' },
      ],
      tableHeaders: ['Mã PO', 'Trường dữ liệu', 'Trước khi sửa (Thô)', 'Sau khi chuẩn hóa'],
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
      title: 'Kiểm tra hợp lệ',
      shortMetric: `Loại ${droppedDups.length} đơn trùng`,
      heading: 'Bước 03 — Lọc trùng lặp & Bổ sung trường bắt buộc',
      problem: 'Đơn PO gửi trùng dễ gây xuất trùng hàng và sai lệch báo cáo doanh số; còn thiếu Ngày giao hoặc Người phụ trách khiến đơn bị trôi không theo dõi được SLA.',
      action: 'Chạy quy tắc COUNTIF theo Mã PO để loại bản ghi trùng, đồng thời bổ sung Ngày giao dự kiến theo Lead time chuẩn và gán hàng đợi Ops-Queue.',
      outputNote: `Rút gọn từ ${stage2Rows.length} dòng xuống còn ${stage3Rows.length} đơn hàng duy nhất, đủ trường thông tin.`,
      stats: [
        { label: 'Đơn trùng đã loại', val: `${droppedDups.length} (${droppedDups.join(', ')})` },
        { label: 'Ô trống đã bổ sung', val: `${missingPatched.length}` },
        { label: 'Đơn hợp lệ duy nhất', val: `${stage3Rows.length}` },
      ],
      tableHeaders: ['Mã PO', 'Quy tắc kiểm tra', 'Trạng thái ban đầu', 'Kết quả xử lý'],
      tableRows: [
        ...droppedDups.map(po => [
          `<span class="mono">${po}</span>`,
          'COUNTIF(Mã_PO) > 1',
          '<span class="diff-old">Bản ghi trùng</span>',
          '<span class="diff-new">Đã loại (giữ 1 bản)</span>',
        ]),
        ...missingPatched.map(p => [
          `<span class="mono">${p.po}</span>`,
          `Bắt buộc: ${p.field}`,
          `<span class="diff-old mono">${p.before}</span>`,
          `<span class="diff-new mono">${p.after}</span>`,
        ]),
      ],
    },
    {
      id: 3,
      code: '04',
      title: 'Đối soát PO',
      shortMetric: `Giữ ${discrepancies.length} đơn lệch`,
      heading: 'Bước 04 — Đối chiếu đơn giá PO với Báo giá chuẩn (XLOOKUP)',
      problem: 'Dù định dạng đã sạch, đơn PO vẫn có thể ghi sai đơn giá so với báo giá đã duyệt hoặc dùng mã SKU cũ chưa có trong danh mục.',
      action: 'Dùng XLOOKUP(Mã_SKU, SKU_Master!A:A, SKU_Master!D:D) đối chiếu từng đơn giá, tách riêng mọi đơn lệch giá hoặc chưa có mã SKU.',
      outputNote: `${reconciledReady.length} đơn khớp 100% sẵn sàng đẩy xử lý; ${discrepancies.length} đơn bất thường được khoanh lại để gửi Sales/Kỹ thuật xác nhận.`,
      stats: [
        { label: 'Sẵn sàng lên ERP', val: `${reconciledReady.length} / ${stage4Eval.length}` },
        { label: 'Đơn cần xác minh', val: `${discrepancies.length}` },
        { label: 'Tổng giá trị lệch', val: `$${discrepancies.reduce((s, r) => s + (r.variance ? Math.abs(r.variance) : 0), 0).toLocaleString('en-US', { minimumFractionDigits: 2 })}` },
      ],
      tableHeaders: ['Mã PO', 'Mã SKU', 'Giá PO vs Báo giá', 'Chênh lệch ($)', 'Hướng xử lý'],
      tableRows: discrepancies.map(r => [
        `<span class="mono">${r.po}</span>`,
        `<span class="mono">${r.sku}</span>`,
        `<span class="mono">$${r.poPrice.toFixed(2)} vs ${r.quotePrice !== null ? '$' + r.quotePrice.toFixed(2) : '#N/A'}</span>`,
        `<span class="mono" style="color:#be123c;font-weight:600">${r.variance !== null ? (r.variance > 0 ? '+' : '') + '$' + r.variance.toFixed(2) : 'LỖI_SKU'}</span>`,
        `<span class="status-chip err">${r.isSkuMissing ? 'Chờ kiểm tra SKU' : 'Chờ duyệt lệch giá'}</span>`,
      ]),
    },
    {
      id: 4,
      code: '05',
      title: 'Báo cáo tổng hợp',
      shortMetric: 'Tổng hợp 3 kênh bán',
      heading: 'Bước 05 — Tổng hợp báo cáo quản trị theo Kênh bán hàng',
      problem: 'Quản lý Kinh doanh cần số liệu tổng hợp rõ ràng, tách bạch giữa đơn đã khớp sẵn sàng giao hàng và đơn đang treo đối soát để không bị ảo doanh số.',
      action: 'Tổng hợp bảng theo Kênh bán hàng (Direct B2B, Marketplace, Distributor) với tỷ lệ sạch và giá trị từng nhóm.',
      outputNote: 'Nguồn dữ liệu chuẩn đầu vào cho Dashboard Phân tích Vận hành ở phần ngay bên dưới.',
      stats: [
        { label: 'Tổng đơn đã kiểm', val: `${stage4Eval.length}` },
        { label: 'Tỷ lệ khớp chuẩn', val: `${((reconciledReady.length / stage4Eval.length) * 100).toFixed(1)}%` },
        { label: 'Tổng giá trị PO (Mẫu)', val: `$${stage4Eval.reduce((s, r) => s + r.poTotal, 0).toLocaleString('en-US', { maximumFractionDigits: 0 })}` },
      ],
      tableHeaders: ['Kênh bán hàng', 'Số đơn duy nhất', 'Đơn hợp lệ', 'Đơn treo đối soát', 'Tổng giá trị (Mẫu)'],
      tableRows: channelRollup.map(c => [
        `<strong>${c.channel}</strong>`,
        `<span class="mono">${c.orders}</span>`,
        `<span class="status-chip clean">${c.clean}</span>`,
        `<span class="status-chip ${c.hold ? 'err' : 'clean'}">${c.hold}</span>`,
        `<span class="mono">$${c.value.toLocaleString('en-US', { minimumFractionDigits: 2 })}</span>`,
      ]),
    },
  ];

  let activeIndex = 0;
  let playTimer = null;

  const stepperEl = document.getElementById('pipelineStepper');
  const narrativeEl = document.getElementById('pipeNarrative');
  const outputEl = document.getElementById('pipeOutput');
  const playBtn = document.getElementById('btnPipePlay');

  function renderStepper() {
    stepperEl.innerHTML = STAGES.map((st, idx) => {
      const cls = idx === activeIndex ? 'active' : (idx < activeIndex ? 'completed' : '');
      return `
        <button type="button" class="pipe-step ${cls}" data-stage="${idx}" aria-pressed="${idx === activeIndex}">
          <div class="pipe-num">
            <span>BƯỚC ${st.code}</span>
            <span>${idx < activeIndex ? '✓' : (idx === activeIndex ? '●' : '○')}</span>
          </div>
          <div class="pipe-title">${st.title}</div>
          <div class="pipe-metric">${st.shortMetric}</div>
        </button>
      `;
    }).join('');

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

    narrativeEl.innerHTML = `
      <div class="kicker"><span class="kicker-num">BƯỚC ${st.code} / 05</span><span>NGHIỆP VỤ XỬ LÝ</span></div>
      <h3>${st.heading}</h3>
      <div class="pipe-detail-list">
        <div class="pipe-detail-item warn">
          <small>Vấn đề vận hành gặp phải</small>
          <p>${st.problem}</p>
        </div>
        <div class="pipe-detail-item">
          <small>Cách xử lý &amp; kiểm soát</small>
          <p>${st.action}</p>
        </div>
        <div class="pipe-detail-item accent">
          <small>Kết quả đầu ra</small>
          <p>${st.outputNote}</p>
        </div>
      </div>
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
            ${st.tableRows.map(cols => `<tr>${cols.map(c => `<td>${c}</td>`).join('')}</tr>`).join('')}
          </tbody>
        </table>
      </div>
    `;

    if (animate && window.gsap && !window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      window.gsap.fromTo(
        [narrativeEl, outputEl],
        { opacity: 0.45, y: 8 },
        { opacity: 1, y: 0, duration: 0.32, ease: 'power2.out', stagger: 0.05 }
      );
    }
  }

  function stopAutoplay() {
    if (playTimer) {
      clearInterval(playTimer);
      playTimer = null;
      playBtn.textContent = 'Chạy tự động 5 bước';
    }
  }

  playBtn.addEventListener('click', () => {
    if (playTimer) {
      stopAutoplay();
      return;
    }
    playBtn.textContent = 'Tạm dừng';
    playTimer = setInterval(() => {
      activeIndex = (activeIndex + 1) % STAGES.length;
      renderStage(true);
    }, 3200);
  });

  renderStage(false);
};
