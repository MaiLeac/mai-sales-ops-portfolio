/**
 * Dashboard Phân tích Vận hành (Apache ECharts — Light Mode, Tiếng Việt)
 * ----------------------------------------------------------------------
 * Đồng bộ trực tiếp 100% từ dữ liệu giả lập của Excel Lab.
 * Hỗ trợ: So sánh cùng kỳ (Q4 2025), lọc Kênh & Trạng thái, bấm cột để drill-down.
 */

window.initDashboard = function initDashboard(initialRows) {
  const { PRIOR_PERIOD_SUMMARY, normalizeChannel } = window.OPS_DATA;

  const ISSUE_VI = {
    CLEAN: 'Hợp lệ',
    PRICE_MISMATCH: 'Lệch đơn giá',
    DUPLICATE_PO: 'Trùng mã PO',
    MISSING_FIELD: 'Thiếu dữ liệu',
    FORMAT_NOISE: 'Lỗi định dạng',
    SKU_NOT_FOUND: 'Thiếu mã SKU',
  };

  const state = {
    sourceRows: initialRows || [],
    channel: 'ALL',
    status: 'ALL',
    comparePrior: true,
    drillPeriod: null,
    drillIssue: null,
  };

  const els = {
    channelSel: document.getElementById('dashChannel'),
    statusSel: document.getElementById('dashStatus'),
    compareToggle: document.getElementById('dashComparePrior'),
    drillStatus: document.getElementById('dashDrillStatus'),
    kpis: document.getElementById('dashKpis'),
    tableBody: document.getElementById('dashTableBody'),
    insights: document.getElementById('dashInsights'),
    mainChartDom: document.getElementById('dashMainChart'),
    issueChartDom: document.getElementById('dashIssueChart'),
  };

  const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const mainChart = window.echarts ? window.echarts.init(els.mainChartDom) : null;
  const issueChart = window.echarts ? window.echarts.init(els.issueChartDom) : null;

  function getFilteredRows(ignoreDrill = false) {
    return state.sourceRows.filter(r => {
      const ch = normalizeChannel(r.channel);
      if (state.channel !== 'ALL' && ch !== state.channel) return false;
      if (state.status !== 'ALL' && r.status !== state.status) return false;
      if (!ignoreDrill && state.drillPeriod && r.period !== state.drillPeriod) return false;
      if (!ignoreDrill && state.drillIssue) {
        const primary = r.issues.length ? r.issues[0] : 'CLEAN';
        if (primary !== state.drillIssue) return false;
      }
      return true;
    });
  }

  function formatMoney(v) {
    return '$' + Math.round(v).toLocaleString('en-US');
  }

  function renderKpis(rows) {
    const totalVal = rows.reduce((s, r) => s + r.poTotal, 0);
    const totalOrders = rows.length;
    const cleanOrders = rows.filter(r => r.status === 'CLEAN').length;
    const cleanRate = totalOrders ? (cleanOrders / totalOrders) * 100 : 0;
    const flaggedOrders = totalOrders - cleanOrders;
    const absVariance = rows.reduce((s, r) => s + (r.variance ? Math.abs(r.variance) : 0), 0);

    const activePeriods = state.drillPeriod ? [state.drillPeriod] : ['2026-01', '2026-02', '2026-03'];
    const priorVal = activePeriods.reduce((s, p) => s + (PRIOR_PERIOD_SUMMARY[p]?.priorValue || 0), 0);
    const valDeltaPct = priorVal ? (((totalVal - priorVal) / priorVal) * 100).toFixed(1) : '0.0';
    const showDelta = state.channel === 'ALL' && state.status === 'ALL' && !state.drillIssue && state.comparePrior;

    els.kpis.innerHTML = `
      <div class="kpi-tile cyan">
        <small>Tổng giá trị PO (Mẫu)</small>
        <strong>${formatMoney(totalVal)}</strong>
        <span class="kpi-delta ${Number(valDeltaPct) >= 0 ? 'up' : 'down'}">
          ${showDelta ? `${Number(valDeltaPct) >= 0 ? '+' : ''}${valDeltaPct}% so với kỳ mẫu Q4/2025` : `${totalOrders} đơn hàng giả lập đang lọc`}
        </span>
      </div>
      <div class="kpi-tile emerald">
        <small>Tỷ lệ đơn hợp lệ</small>
        <strong>${cleanRate.toFixed(1)}%</strong>
        <span class="kpi-delta">${cleanOrders}/${totalOrders} đơn đạt đủ điều kiện</span>
      </div>
      <div class="kpi-tile amber">
        <small>Đơn có cảnh báo</small>
        <strong>${flaggedOrders}</strong>
        <span class="kpi-delta">${flaggedOrders ? 'Đang giữ lại trước khi lên ERP' : 'Không còn đơn lỗi nào'}</span>
      </div>
      <div class="kpi-tile rose">
        <small>Tổng chênh lệch giá</small>
        <strong>${formatMoney(absVariance)}</strong>
        <span class="kpi-delta">Tính tự động qua hàm XLOOKUP</span>
      </div>
    `;
  }

  function renderMainChart(baseRows) {
    if (!mainChart) return;
    const periods = ['2026-01', '2026-02', '2026-03'];
    const labels = ['Tháng 01/2026', 'Tháng 02/2026', 'Tháng 03/2026'];

    const cleanSeries = periods.map(p =>
      Number(baseRows.filter(r => r.period === p && r.status === 'CLEAN').reduce((s, r) => s + r.poTotal, 0).toFixed(2))
    );
    const holdSeries = periods.map(p =>
      Number(baseRows.filter(r => r.period === p && r.status !== 'CLEAN').reduce((s, r) => s + r.poTotal, 0).toFixed(2))
    );
    const priorSeries = periods.map(p => PRIOR_PERIOD_SUMMARY[p].priorValue);

    const series = [
      {
        name: 'Đơn hợp lệ ($)',
        type: 'bar',
        stack: 'current',
        barMaxWidth: 40,
        itemStyle: { color: '#059669', borderRadius: [0, 0, 2, 2] },
        data: cleanSeries,
      },
      {
        name: 'Đơn cần đối soát ($)',
        type: 'bar',
        stack: 'current',
        barMaxWidth: 40,
        itemStyle: { color: '#e11d48', borderRadius: [4, 4, 0, 0] },
        data: holdSeries,
      },
    ];

    if (state.comparePrior && state.channel === 'ALL' && state.status === 'ALL') {
      series.push({
        name: 'Kỳ trước Q4/2025 ($)',
        type: 'line',
        smooth: true,
        symbol: 'circle',
        symbolSize: 8,
        lineStyle: { width: 2.5, type: 'dashed', color: '#2563eb' },
        itemStyle: { color: '#2563eb' },
        data: priorSeries,
      });
    }

    mainChart.setOption({
      animation: !reducedMotion,
      animationDuration: 650,
      tooltip: {
        trigger: 'axis',
        backgroundColor: '#ffffff',
        borderColor: '#cbd5e1',
        borderWidth: 1,
        textStyle: { color: '#0f172a', fontFamily: 'JetBrains Mono, monospace', fontSize: 12 },
      },
      legend: {
        bottom: 0,
        textStyle: { color: '#475569', fontSize: 11.5 },
        itemWidth: 12,
        itemHeight: 8,
      },
      grid: { top: 22, left: 56, right: 18, bottom: 42 },
      xAxis: {
        type: 'category',
        data: labels,
        axisLine: { lineStyle: { color: '#cbd5e1' } },
        axisLabel: { color: '#334155', fontFamily: 'Be Vietnam Pro, sans-serif', fontSize: 12 },
      },
      yAxis: {
        type: 'value',
        splitLine: { lineStyle: { color: '#e2e8f0' } },
        axisLabel: {
          color: '#64748b',
          fontFamily: 'JetBrains Mono, monospace',
          fontSize: 11,
          formatter: v => '$' + (v / 1000).toFixed(0) + 'k',
        },
      },
      series,
    }, true);
  }

  function renderIssueChart(baseRows) {
    if (!issueChart) return;
    const buckets = [
      { key: 'CLEAN', label: 'Hợp lệ', color: '#059669' },
      { key: 'PRICE_MISMATCH', label: 'Lệch đơn giá', color: '#e11d48' },
      { key: 'DUPLICATE_PO', label: 'Trùng mã PO', color: '#f43f5e' },
      { key: 'MISSING_FIELD', label: 'Thiếu dữ liệu', color: '#d97706' },
      { key: 'FORMAT_NOISE', label: 'Lỗi định dạng', color: '#2563eb' },
      { key: 'SKU_NOT_FOUND', label: 'Thiếu mã SKU', color: '#7c3aed' },
    ];

    const counts = buckets.map(b => {
      const n = baseRows.filter(r => (r.issues.length ? r.issues[0] : 'CLEAN') === b.key).length;
      return { ...b, value: n };
    }).filter(b => b.value > 0);

    issueChart.setOption({
      animation: !reducedMotion,
      animationDuration: 600,
      tooltip: {
        trigger: 'axis',
        axisPointer: { type: 'shadow' },
        backgroundColor: '#ffffff',
        borderColor: '#cbd5e1',
        borderWidth: 1,
        textStyle: { color: '#0f172a', fontFamily: 'JetBrains Mono, monospace', fontSize: 12 },
      },
      grid: { top: 14, left: 108, right: 32, bottom: 24 },
      xAxis: {
        type: 'value',
        minInterval: 1,
        splitLine: { lineStyle: { color: '#e2e8f0' } },
        axisLabel: { color: '#64748b', fontFamily: 'JetBrains Mono, monospace', fontSize: 11 },
      },
      yAxis: {
        type: 'category',
        inverse: true,
        data: counts.map(c => c.label),
        axisLine: { show: false },
        axisTick: { show: false },
        axisLabel: { color: '#334155', fontSize: 12 },
      },
      series: [{
        name: 'Số đơn',
        type: 'bar',
        barMaxWidth: 22,
        label: {
          show: true,
          position: 'right',
          color: '#0f172a',
          fontFamily: 'JetBrains Mono, monospace',
          fontSize: 11.5,
          fontWeight: 600,
        },
        data: counts.map(c => ({
          value: c.value,
          issueKey: c.key,
          itemStyle: { color: c.color, borderRadius: [0, 4, 4, 0] },
        })),
      }],
    }, true);
  }

  function renderTableAndInsights(rows) {
    const chips = [];
    if (state.drillPeriod) {
      chips.push(`<span class="drill-pill">Đang lọc tháng: ${state.drillPeriod} <button type="button" class="drill-clear" data-clear="period" aria-label="Bỏ lọc tháng">×</button></span>`);
    }
    if (state.drillIssue) {
      chips.push(`<span class="drill-pill">Đang lọc lỗi: ${ISSUE_VI[state.drillIssue] || state.drillIssue} <button type="button" class="drill-clear" data-clear="issue" aria-label="Bỏ lọc nhóm lỗi">×</button></span>`);
    }
    els.drillStatus.innerHTML = chips.length
      ? chips.join(' ')
      : '<span class="mono" style="font-size:11.5px;color:var(--ink-3)">Mẹo: Bấm trực tiếp vào cột biểu đồ để xem chi tiết đơn hàng bên dưới</span>';

    els.drillStatus.querySelectorAll('.drill-clear').forEach(btn => {
      btn.addEventListener('click', () => {
        if (btn.dataset.clear === 'period') state.drillPeriod = null;
        if (btn.dataset.clear === 'issue') state.drillIssue = null;
        render();
      });
    });

    els.tableBody.innerHTML = rows.slice(0, 10).map(r => {
      const chipCls = r.status === 'CLEAN' ? 'clean' : (r.status === 'WARNING' ? 'warn' : 'err');
      const key = r.issues.length ? r.issues[0] : 'CLEAN';
      const varTxt = r.variance === null
        ? 'LỖI_SKU'
        : (Math.abs(r.variance) < 0.01 ? '$0.00' : `${r.variance > 0 ? '+' : '-'}$${Math.abs(r.variance).toFixed(2)}`);
      return `
        <tr>
          <td class="mono">${r.po}</td>
          <td class="mono">${r.period}</td>
          <td>${r.account}</td>
          <td>${normalizeChannel(r.channel)}</td>
          <td class="mono" style="text-align:right">$${r.poTotal.toLocaleString('en-US', { minimumFractionDigits: 2 })}</td>
          <td class="mono" style="text-align:right;color:${r.isPriceDiff || r.isSkuMissing ? '#be123c' : '#64748b'};font-weight:${r.isPriceDiff ? 600 : 400}">${varTxt}</td>
          <td><span class="status-chip ${chipCls}">${ISSUE_VI[key] || key}</span></td>
        </tr>
      `;
    }).join('') || '<tr><td colspan="7" style="text-align:center;padding:18px;color:var(--ink-3)">Không có đơn hàng nào khớp bộ lọc đang chọn.</td></tr>';

    const total = rows.length;
    const priceDiffRows = rows.filter(r => r.isPriceDiff);
    const largestVarRow = [...priceDiffRows].sort((a, b) => Math.abs(b.variance) - Math.abs(a.variance))[0];
    const channelTotals = new Map();
    rows.forEach(r => {
      const ch = normalizeChannel(r.channel);
      channelTotals.set(ch, (channelTotals.get(ch) || 0) + r.poTotal);
    });
    const topCh = Array.from(channelTotals.entries()).sort((a, b) => b[1] - a[1])[0];
    const avgSla = total ? (rows.reduce((s, r) => s + r.slaHours, 0) / total).toFixed(1) : '0.0';

    els.insights.innerHTML = [
      topCh
        ? `<li><strong>Kênh đóng góp lớn nhất:</strong> ${topCh[0]} chiếm <span class="mono">${formatMoney(topCh[1])}</span> trong nhóm đơn đang lọc.</li>`
        : '<li><strong>Chưa có dữ liệu lọc:</strong> Bỏ bộ lọc để xem lại tổng hợp theo kênh bán.</li>',
      largestVarRow
        ? `<li><strong>Đơn lệch giá lớn nhất:</strong> <span class="mono">${largestVarRow.po}</span> (${largestVarRow.sku}) chênh <span class="mono">${largestVarRow.variance > 0 ? '+' : '-'}$${Math.abs(largestVarRow.variance).toFixed(2)}</span> so với đơn giá chuẩn trên SKU_Master.</li>`
        : '<li><strong>Độ khớp đơn giá:</strong> Không phát hiện đơn hàng nào bị lệch đơn giá trong bộ lọc hiện tại.</li>',
      `<li><strong>Thời gian xử lý SLA (Mẫu):</strong> Trung bình <span class="mono">${avgSla} giờ/đơn</span> (${rows.filter(r => r.slaHours > 10).length} đơn vượt ngưỡng 10 giờ cần ưu tiên).</li>`,
      `<li><strong>Đồng bộ trực tiếp với Excel Lab:</strong> Thử bấm <em>Làm sạch toàn bộ</em> hoặc sửa đơn giá ở phần <strong>Excel Lab</strong> phía trên — toàn bộ biểu đồ ở đây sẽ cập nhật ngay lập tức.</li>`,
    ].join('');
  }

  function render() {
    const baseRows = getFilteredRows(true);
    const drilledRows = getFilteredRows(false);
    renderKpis(drilledRows);
    renderMainChart(baseRows);
    renderIssueChart(baseRows);
    renderTableAndInsights(drilledRows);
  }

  if (mainChart) {
    mainChart.on('click', params => {
      const periodMap = { 'Tháng 01/2026': '2026-01', 'Tháng 02/2026': '2026-02', 'Tháng 03/2026': '2026-03' };
      const p = periodMap[params.name];
      if (!p) return;
      state.drillPeriod = state.drillPeriod === p ? null : p;
      render();
    });
  }

  if (issueChart) {
    issueChart.on('click', params => {
      const key = params.data && params.data.issueKey;
      if (!key) return;
      state.drillIssue = state.drillIssue === key ? null : key;
      render();
    });
  }

  els.channelSel.addEventListener('change', e => {
    state.channel = e.target.value;
    render();
  });

  els.statusSel.addEventListener('change', e => {
    state.status = e.target.value;
    render();
  });

  els.compareToggle.addEventListener('change', e => {
    state.comparePrior = e.target.checked;
    render();
  });

  window.addEventListener('resize', () => {
    mainChart && mainChart.resize();
    issueChart && issueChart.resize();
  });

  render();

  return {
    updateRows(newRows) {
      state.sourceRows = newRows;
      render();
    },
  };
};
