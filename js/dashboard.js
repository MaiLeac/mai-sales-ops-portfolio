/**
 * Operations Intelligence Dashboard (Apache ECharts)
 * --------------------------------------------------
 * 100% derived from the active synthetic dataset (synced live with Excel Lab).
 * Features:
 * - Period comparison toggle (Q1 2026 vs Q4 2025 synthetic baseline)
 * - Channel & Validation Status filters
 * - Interactive Click-to-Drill-Down from ECharts bars into the order table
 * - Auto-computed analytical insights & live KPI strip
 */

window.initDashboard = function initDashboard(initialRows) {
  const { PRIOR_PERIOD_SUMMARY, normalizeChannel } = window.OPS_DATA;

  const state = {
    sourceRows: initialRows || [],
    channel: 'ALL',
    status: 'ALL',
    comparePrior: true,
    drillPeriod: null, // '2026-01' | '2026-02' | '2026-03' | null
    drillIssue: null,  // issue label | null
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

    // Compute synthetic prior baseline for selected periods
    const activePeriods = state.drillPeriod ? [state.drillPeriod] : ['2026-01', '2026-02', '2026-03'];
    const priorVal = activePeriods.reduce((s, p) => s + (PRIOR_PERIOD_SUMMARY[p]?.priorValue || 0), 0);
    const valDeltaPct = priorVal ? (((totalVal - priorVal) / priorVal) * 100).toFixed(1) : '0.0';
    const showDelta = state.channel === 'ALL' && state.status === 'ALL' && !state.drillIssue && state.comparePrior;

    els.kpis.innerHTML = `
      <div class="kpi-tile cyan">
        <small>Synthetic PO Volume</small>
        <strong>${formatMoney(totalVal)}</strong>
        <span class="kpi-delta ${Number(valDeltaPct) >= 0 ? 'up' : 'down'}">
          ${showDelta ? `${Number(valDeltaPct) >= 0 ? '+' : ''}${valDeltaPct}% vs Q4 2025 baseline` : `${totalOrders} filtered synthetic orders`}
        </span>
      </div>
      <div class="kpi-tile emerald">
        <small>Clean Pass Rate</small>
        <strong>${cleanRate.toFixed(1)}%</strong>
        <span class="kpi-delta">${cleanOrders} of ${totalOrders} rows pass all gates</span>
      </div>
      <div class="kpi-tile amber">
        <small>Exceptions Flagged</small>
        <strong>${flaggedOrders}</strong>
        <span class="kpi-delta">${flaggedOrders ? 'Held before ERP release' : 'Zero active exceptions'}</span>
      </div>
      <div class="kpi-tile rose">
        <small>Abs Price Variance</small>
        <strong>${formatMoney(absVariance)}</strong>
        <span class="kpi-delta">Live XLOOKUP PO vs Quote delta</span>
      </div>
    `;
  }

  function renderMainChart(baseRows) {
    if (!mainChart) return;
    const periods = ['2026-01', '2026-02', '2026-03'];
    const labels = periods.map(p => PRIOR_PERIOD_SUMMARY[p].label + ' 2026');

    const cleanSeries = periods.map(p =>
      Number(baseRows.filter(r => r.period === p && r.status === 'CLEAN').reduce((s, r) => s + r.poTotal, 0).toFixed(2))
    );
    const holdSeries = periods.map(p =>
      Number(baseRows.filter(r => r.period === p && r.status !== 'CLEAN').reduce((s, r) => s + r.poTotal, 0).toFixed(2))
    );
    const priorSeries = periods.map(p => PRIOR_PERIOD_SUMMARY[p].priorValue);

    const series = [
      {
        name: 'Clean Reconciled ($)',
        type: 'bar',
        stack: 'current',
        barMaxWidth: 38,
        itemStyle: { color: '#10b981', borderRadius: [0, 0, 2, 2] },
        data: cleanSeries,
      },
      {
        name: 'Exception / Hold ($)',
        type: 'bar',
        stack: 'current',
        barMaxWidth: 38,
        itemStyle: { color: '#f43f5e', borderRadius: [3, 3, 0, 0] },
        data: holdSeries,
      },
    ];

    if (state.comparePrior && state.channel === 'ALL' && state.status === 'ALL') {
      series.push({
        name: 'Prior Q4 Baseline ($)',
        type: 'line',
        smooth: true,
        symbol: 'circle',
        symbolSize: 8,
        lineStyle: { width: 2.5, type: 'dashed', color: '#38bdf8' },
        itemStyle: { color: '#38bdf8' },
        data: priorSeries,
      });
    }

    mainChart.setOption({
      animation: !reducedMotion,
      animationDuration: 650,
      tooltip: {
        trigger: 'axis',
        backgroundColor: '#0c121e',
        borderColor: 'rgba(148,163,184,0.28)',
        textStyle: { color: '#f1f5f9', fontFamily: 'JetBrains Mono, monospace', fontSize: 12 },
      },
      legend: {
        bottom: 0,
        textStyle: { color: '#94a3b8', fontSize: 11.5 },
        itemWidth: 12,
        itemHeight: 8,
      },
      grid: { top: 22, left: 56, right: 18, bottom: 42 },
      xAxis: {
        type: 'category',
        data: labels,
        axisLine: { lineStyle: { color: 'rgba(148,163,184,0.2)' } },
        axisLabel: { color: '#cbd5e1', fontFamily: 'JetBrains Mono, monospace', fontSize: 11.5 },
      },
      yAxis: {
        type: 'value',
        splitLine: { lineStyle: { color: 'rgba(148,163,184,0.1)' } },
        axisLabel: {
          color: '#94a3b8',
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
      { key: 'CLEAN', label: 'Clean Pass', color: '#10b981' },
      { key: 'PRICE_MISMATCH', label: 'Price Diff', color: '#f43f5e' },
      { key: 'DUPLICATE_PO', label: 'Duplicate PO', color: '#fb7185' },
      { key: 'MISSING_FIELD', label: 'Missing Field', color: '#f59e0b' },
      { key: 'FORMAT_NOISE', label: 'Format Noise', color: '#38bdf8' },
      { key: 'SKU_NOT_FOUND', label: 'Unmapped SKU', color: '#a855f7' },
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
        backgroundColor: '#0c121e',
        borderColor: 'rgba(148,163,184,0.28)',
        textStyle: { color: '#f1f5f9', fontFamily: 'JetBrains Mono, monospace', fontSize: 12 },
      },
      grid: { top: 14, left: 108, right: 32, bottom: 24 },
      xAxis: {
        type: 'value',
        minInterval: 1,
        splitLine: { lineStyle: { color: 'rgba(148,163,184,0.1)' } },
        axisLabel: { color: '#94a3b8', fontFamily: 'JetBrains Mono, monospace', fontSize: 11 },
      },
      yAxis: {
        type: 'category',
        inverse: true,
        data: counts.map(c => c.label),
        axisLine: { show: false },
        axisTick: { show: false },
        axisLabel: { color: '#cbd5e1', fontSize: 11.5 },
      },
      series: [{
        name: 'Orders',
        type: 'bar',
        barMaxWidth: 22,
        label: {
          show: true,
          position: 'right',
          color: '#f1f5f9',
          fontFamily: 'JetBrains Mono, monospace',
          fontSize: 11.5,
        },
        data: counts.map(c => ({
          value: c.value,
          issueKey: c.key,
          itemStyle: { color: c.color, borderRadius: [0, 3, 3, 0] },
        })),
      }],
    }, true);
  }

  function renderTableAndInsights(rows) {
    // Drill-down status pill
    const chips = [];
    if (state.drillPeriod) {
      chips.push(`<span class="drill-pill">Month: ${state.drillPeriod} <button type="button" class="drill-clear" data-clear="period" aria-label="Clear month drill-down">×</button></span>`);
    }
    if (state.drillIssue) {
      chips.push(`<span class="drill-pill">Issue: ${state.drillIssue} <button type="button" class="drill-clear" data-clear="issue" aria-label="Clear issue drill-down">×</button></span>`);
    }
    els.drillStatus.innerHTML = chips.length
      ? chips.join(' ')
      : '<span class="mono" style="font-size:11.5px;color:var(--ink-3)">Tip: Click any chart bar to drill down into underlying rows</span>';

    els.drillStatus.querySelectorAll('.drill-clear').forEach(btn => {
      btn.addEventListener('click', () => {
        if (btn.dataset.clear === 'period') state.drillPeriod = null;
        if (btn.dataset.clear === 'issue') state.drillIssue = null;
        render();
      });
    });

    // Drill-down rows table
    els.tableBody.innerHTML = rows.slice(0, 10).map(r => {
      const chipCls = r.status === 'CLEAN' ? 'clean' : (r.status === 'WARNING' ? 'warn' : 'err');
      const label = r.issues.length ? r.issues[0] : 'CLEAN';
      const varTxt = r.variance === null
        ? 'SKU_ERR'
        : (Math.abs(r.variance) < 0.01 ? '$0.00' : `${r.variance > 0 ? '+' : '-'}$${Math.abs(r.variance).toFixed(2)}`);
      return `
        <tr>
          <td class="mono">${r.po}</td>
          <td class="mono">${r.period}</td>
          <td>${r.account}</td>
          <td>${normalizeChannel(r.channel)}</td>
          <td class="mono" style="text-align:right">$${r.poTotal.toLocaleString('en-US', { minimumFractionDigits: 2 })}</td>
          <td class="mono" style="text-align:right;color:${r.isPriceDiff || r.isSkuMissing ? '#fb7185' : '#94a3b8'}">${varTxt}</td>
          <td><span class="status-chip ${chipCls}">${label}</span></td>
        </tr>
      `;
    }).join('') || '<tr><td colspan="7" style="text-align:center;padding:18px;color:var(--ink-3)">No synthetic orders match the selected filters.</td></tr>';

    // Derived analytical insights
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
        ? `<li><strong>Top Volume Channel:</strong> ${topCh[0]} accounts for <span class="mono">${formatMoney(topCh[1])}</span> across the active synthetic slice.</li>`
        : '<li><strong>No Active Rows:</strong> Clear filters to inspect synthetic channel volume.</li>',
      largestVarRow
        ? `<li><strong>Highest Quote Variance:</strong> <span class="mono">${largestVarRow.po}</span> (${largestVarRow.sku}) deviates by <span class="mono">${largestVarRow.variance > 0 ? '+' : '-'}$${Math.abs(largestVarRow.variance).toFixed(2)}</span> vs. SKU_Master quote price.</li>`
        : '<li><strong>Price Alignment:</strong> Zero PO-vs-Quote price discrepancies in the current filtered view.</li>',
      `<li><strong>Ticket SLA Profile:</strong> Average synthetic processing cycle is <span class="mono">${avgSla} hrs</span> (${rows.filter(r => r.slaHours > 10).length} orders exceed 10-hour review threshold).</li>`,
      `<li><strong>Live Excel Sync:</strong> Try cleaning rows or editing a Quote Price in the <em>Excel Lab</em> above — these charts recalculate automatically.</li>`,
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

  // Click-to-drill-down handlers on ECharts
  if (mainChart) {
    mainChart.on('click', params => {
      const periodMap = { 'Jan 2026': '2026-01', 'Feb 2026': '2026-02', 'Mar 2026': '2026-03' };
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
