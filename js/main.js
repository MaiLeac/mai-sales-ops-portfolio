/**
 * Main Orchestration, Hero Signal Visualization & Motion Choreography
 * -------------------------------------------------------------------
 */

document.addEventListener('DOMContentLoaded', () => {
  const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const FONT_VI = '"Be Vietnam Pro", system-ui, sans-serif';

  // 1. Mobile navigation drawer
  const navToggle = document.getElementById('navToggle');
  const navLinks = document.getElementById('navLinks');
  if (navToggle && navLinks) {
    navToggle.addEventListener('click', () => {
      const open = navLinks.classList.toggle('open');
      navToggle.setAttribute('aria-expanded', String(open));
    });
    navLinks.querySelectorAll('a').forEach(a => {
      a.addEventListener('click', () => {
        navLinks.classList.remove('open');
        navToggle.setAttribute('aria-expanded', 'false');
      });
    });
  }

  // 2. Scroll progress & active navigation link
  const progressBar = document.getElementById('scrollProgress');
  const sections = Array.from(document.querySelectorAll('section[id]'));
  const navAnchorList = Array.from(document.querySelectorAll('.nav-links a[href^="#"]'));

  function onScroll() {
    const doc = document.documentElement;
    const maxScroll = doc.scrollHeight - doc.clientHeight;
    if (progressBar && maxScroll > 0) {
      progressBar.style.width = `${Math.min(100, (window.scrollY / maxScroll) * 100)}%`;
    }
    const scrollPos = window.scrollY + 130;
    let currentId = '';
    for (const sec of sections) {
      if (sec.offsetTop <= scrollPos) currentId = sec.id;
    }
    navAnchorList.forEach(a => {
      a.classList.toggle('active', a.getAttribute('href') === `#${currentId}`);
    });
  }
  window.addEventListener('scroll', onScroll, { passive: true });
  onScroll();

  // 3. Hero Signal Chart (Computed honestly from OPS_DATA without claiming 100% auto-resolved)
  const heroChartDom = document.getElementById('heroChart');
  if (heroChartDom && window.echarts && window.OPS_DATA) {
    const { RAW_ORDERS, SKU_MASTER, titleCaseAccount, normalizeChannel, normalizeSku, cloneOrders, evaluateRow } = window.OPS_DATA;
    const mMap = new Map(SKU_MASTER.map(m => [m.sku, m]));

    const st1 = cloneOrders(RAW_ORDERS);
    const pct1 = Number(((st1.map(r => evaluateRow(r, st1, mMap)).filter(r => r.status === 'CLEAN').length / st1.length) * 100).toFixed(1));

    const st2 = st1.map(r => ({ ...r, account: titleCaseAccount(r.account), channel: normalizeChannel(r.channel), sku: normalizeSku(r.sku) }));
    const pct2 = Number(((st2.map(r => evaluateRow(r, st2, mMap)).filter(r => r.status === 'CLEAN').length / st2.length) * 100).toFixed(1));

    const seen = new Set();
    const st3 = st2.filter(r => (seen.has(r.po) ? false : (seen.add(r.po), true)));
    const pct3 = Number(((st3.map(r => evaluateRow(r, st3, mMap)).filter(r => r.status === 'CLEAN').length / st3.length) * 100).toFixed(1));

    const readyCurve = [
      { value: pct1, label: { position: 'bottom' } },
      { value: pct2, label: { position: 'bottom' } },
      { value: pct3, label: { position: 'top' } },
    ];
    const holdCurve = [
      { value: Number((100 - pct1).toFixed(1)), label: { position: 'top' } },
      { value: Number((100 - pct2).toFixed(1)), label: { position: 'top' } },
      { value: Number((100 - pct3).toFixed(1)), label: { position: 'bottom' } },
    ];

    const heroChart = window.echarts.init(heroChartDom);
    const heroOption = {
      textStyle: { fontFamily: FONT_VI },
      animation: !reducedMotion,
      animationDuration: 900,
      tooltip: {
        trigger: 'axis',
        backgroundColor: '#111622',
        borderColor: 'rgba(255,255,255,0.2)',
        textStyle: { color: '#f8fafc', fontFamily: FONT_VI, fontSize: 11.5 },
        valueFormatter: v => v + '%',
      },
      legend: {
        bottom: 0,
        itemGap: 12,
        textStyle: { color: '#94a3b8', fontFamily: FONT_VI, fontSize: 10.5 },
      },
      grid: { top: 24, left: 42, right: 44, bottom: 58 },
      xAxis: {
        type: 'category',
        boundaryGap: false,
        data: ['Dữ liệu thô', 'Auto-correct', 'Sau lọc trùng'],
        axisLine: { lineStyle: { color: 'rgba(255,255,255,0.2)' } },
        axisTick: { show: false },
        axisLabel: { color: '#cbd5e1', fontFamily: FONT_VI, fontSize: 11 },
      },
      yAxis: {
        type: 'value',
        min: 0,
        max: 100,
        splitLine: { lineStyle: { color: 'rgba(255,255,255,0.08)' } },
        axisLabel: { color: '#94a3b8', fontFamily: FONT_VI, fontSize: 10.5, formatter: '{value}%' },
      },
      series: [
        {
          name: 'Sẵn sàng ERP (Tự động)',
          type: 'line',
          smooth: 0.2,
          symbol: 'circle',
          symbolSize: 7,
          data: readyCurve,
          lineStyle: { width: 2.5, color: '#10b981' },
          itemStyle: { color: '#10b981', borderColor: '#0b0e14', borderWidth: 2 },
          label: { show: true, position: 'top', color: '#34d399', fontFamily: FONT_VI, fontSize: 11, fontWeight: 700, formatter: '{c}%' },
          areaStyle: {
            color: new window.echarts.graphic.LinearGradient(0, 0, 0, 1, [
              { offset: 0, color: 'rgba(16, 185, 129, 0.25)' },
              { offset: 1, color: 'rgba(16, 185, 129, 0.00)' },
            ]),
          },
        },
        {
          name: 'Giữ lại Exception Hold',
          type: 'line',
          smooth: 0.2,
          symbol: 'circle',
          symbolSize: 6,
          data: holdCurve,
          lineStyle: { width: 2, type: 'dashed', color: '#f59e0b' },
          itemStyle: { color: '#f59e0b' },
          label: { show: true, position: 'bottom', color: '#fbbf24', fontFamily: FONT_VI, fontSize: 10.5, fontWeight: 600, formatter: '{c}%' },
        },
      ],
    };
    heroChart.setOption(heroOption);
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.then(() => heroChart.setOption(heroOption));
    }
    window.addEventListener('resize', () => heroChart.resize());
  }

  // 4. Initialize Experience Casebook, Excel Lab <-> Dashboard Live Sync, and Pipeline
  if (typeof window.initExperienceCasebook === 'function') {
    window.initExperienceCasebook();
  }
  if (typeof window.initWayfairLab === 'function') {
    window.initWayfairLab();
  }
  let dashboardApi = null;
  const excelApi = window.initExcelLab(evaluatedRows => {
    if (dashboardApi) dashboardApi.updateRows(evaluatedRows);
  });
  dashboardApi = window.initDashboard(excelApi.getEvaluatedRows());
  window.initDataPipeline();

  // 5. Copy Email
  const copyBtn = document.getElementById('copyEmailBtn');
  if (copyBtn) {
    copyBtn.addEventListener('click', async () => {
      const email = 'lethanhmaicombo@gmail.com';
      try {
        if (navigator.clipboard && navigator.clipboard.writeText) {
          await navigator.clipboard.writeText(email);
        } else {
          const ta = document.createElement('textarea');
          ta.value = email;
          ta.style.position = 'fixed';
          ta.style.opacity = '0';
          document.body.appendChild(ta);
          ta.select();
          document.execCommand('copy');
          ta.remove();
        }
        copyBtn.textContent = 'Đã sao chép Email';
        setTimeout(() => { copyBtn.textContent = 'Sao chép Email'; }, 2200);
      } catch {
        copyBtn.textContent = email;
      }
    });
  }

  // 6. Purposeful GSAP Motion (NEVER hides sections with opacity: 0!)
  if (window.gsap && !reducedMotion) {
    const gsap = window.gsap;
    if (window.ScrollTrigger) gsap.registerPlugin(window.ScrollTrigger);

    gsap.from('.hero-anim', {
      y: 14,
      duration: 0.55,
      stagger: 0.08,
      ease: 'power2.out',
      clearProps: 'transform',
    });

    if (window.ScrollTrigger) {
      document.querySelectorAll('.reveal-block').forEach(block => {
        gsap.from(block, {
          y: 12,
          duration: 0.45,
          ease: 'power2.out',
          clearProps: 'transform',
          scrollTrigger: {
            trigger: block,
            start: 'top 95%',
            once: true,
          },
        });
      });
    }
  }
});
