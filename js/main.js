/**
 * Điều phối ứng dụng, Biểu đồ Hero (Light Mode) & Hiệu ứng GSAP
 * -------------------------------------------------------------
 */

document.addEventListener('DOMContentLoaded', () => {
  const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  // 1. Menu di động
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

  // 2. Thanh tiến độ cuộn & Highlight mục đang xem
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

  // 3. Biểu đồ Hero (Tính trực tiếp 100% từ OPS_DATA — không hardcode số liệu)
  const FONT_VI = '"Be Vietnam Pro", system-ui, sans-serif';
  const heroChartDom = document.getElementById('heroChart');
  let heroChart = null;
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
    const st4 = st3.map(r => {
      const m = mMap.get(r.sku);
      // Gợi ý ETA/phụ trách cho ô trống KHÔNG phải là xác nhận thật — đánh dấu rõ để
      // evaluateRow giữ các dòng này ở trạng thái "chờ xác nhận", không tính là sạch.
      const out = { ...r };
      if (!out.etaDate) {
        out.etaDate = `${out.period}-${String(Math.min(28, 12 + (m ? m.stdLeadDays : 7))).padStart(2, '0')}`;
        out.etaAutoFilled = true;
      }
      if (!out.owner) {
        out.owner = 'Ops-Queue';
        out.ownerAutoFilled = true;
      }
      return out;
    });
    const pct4 = Number(((st4.map(r => evaluateRow(r, st4, mMap)).filter(r => r.status === 'CLEAN').length / st4.length) * 100).toFixed(1));
    // Bước 5 (Báo cáo) chỉ tổng hợp lại theo kênh bán, không làm sạch thêm dữ liệu —
    // nên tỷ lệ sạch thực sự không đổi so với bước 4. Không bịa một điểm 100% ở cuối.
    const cleanCurve = [pct1, pct2, pct3, pct4, pct4];
    const unresolvedCurve = cleanCurve.map(v => Number((100 - v).toFixed(1)));

    heroChart = window.echarts.init(heroChartDom);
    const heroOption = {
      textStyle: { fontFamily: FONT_VI },
      animation: !reducedMotion,
      animationDuration: 1000,
      animationEasing: 'cubicOut',
      tooltip: {
        trigger: 'axis',
        backgroundColor: '#ffffff',
        borderColor: '#d4d4d8',
        borderWidth: 1,
        textStyle: { color: '#111111', fontFamily: FONT_VI, fontSize: 11.5 },
        valueFormatter: v => v + '%',
      },
      grid: { top: 20, left: 44, right: 32, bottom: 28 },
      xAxis: {
        type: 'category',
        boundaryGap: false,
        data: ['Dữ liệu thô', 'Làm sạch', 'Lọc trùng', 'Gợi ý ô thiếu', 'Báo cáo'],
        axisLine: { lineStyle: { color: '#d4d4d8' } },
        axisTick: { show: false },
        axisLabel: { color: '#52525b', fontFamily: FONT_VI, fontSize: 11 },
      },
      yAxis: {
        type: 'value',
        min: 0,
        max: 100,
        splitLine: { lineStyle: { color: '#ecece9' } },
        axisLabel: {
          color: '#71717a',
          fontFamily: FONT_VI,
          fontSize: 10.5,
          formatter: '{value}%',
        },
      },
      series: [
        {
          name: 'Tỷ lệ sạch / kiểm soát',
          type: 'line',
          smooth: 0.2,
          symbol: 'circle',
          symbolSize: 6,
          data: cleanCurve,
          lineStyle: { width: 2.2, color: '#166534' },
          itemStyle: { color: '#166534', borderColor: '#ffffff', borderWidth: 2 },
          label: {
            show: true,
            position: 'top',
            color: '#166534',
            fontFamily: FONT_VI,
            fontSize: 10.5,
            fontWeight: 600,
            formatter: '{c}%',
          },
          areaStyle: {
            color: new window.echarts.graphic.LinearGradient(0, 0, 0, 1, [
              { offset: 0, color: 'rgba(22, 101, 52, 0.12)' },
              { offset: 1, color: 'rgba(22, 101, 52, 0.00)' },
            ]),
          },
        },
        {
          name: 'Lỗi chưa xử lý',
          type: 'line',
          smooth: 0.2,
          symbol: 'circle',
          symbolSize: 5,
          data: unresolvedCurve,
          lineStyle: { width: 1.8, type: 'dashed', color: '#71717a' },
          itemStyle: { color: '#71717a' },
        },
      ],
    };
    heroChart.setOption(heroOption);
    if (document.fonts && document.fonts.ready) {
      document.fonts.ready.then(() => heroChart.setOption(heroOption));
    }
    window.addEventListener('resize', () => heroChart.resize());
  }

  // 4. Khởi chạy Excel Lab <-> Đồng bộ live Dashboard & Quy trình 5 bước
  let dashboardApi = null;
  const excelApi = window.initExcelLab(evaluatedRows => {
    if (dashboardApi) dashboardApi.updateRows(evaluatedRows);
  });
  dashboardApi = window.initDashboard(excelApi.getEvaluatedRows());
  window.initDataPipeline();

  // 5. Nút Copy Email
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

  // 6. Hiệu ứng GSAP + ScrollTrigger (tôn trọng prefers-reduced-motion)
  const counters = document.querySelectorAll('[data-counter]');
  if (!window.gsap || reducedMotion) {
    counters.forEach(el => {
      const suffix = el.dataset.suffix || '';
      el.textContent = el.dataset.counter + suffix;
    });
    return;
  }

  const gsap = window.gsap;
  if (window.ScrollTrigger) gsap.registerPlugin(window.ScrollTrigger);

  const mm = gsap.matchMedia();
  mm.add('(prefers-reduced-motion: no-preference)', () => {
    gsap.from('.hero-anim', {
      opacity: 0,
      y: 18,
      duration: 0.65,
      stagger: 0.09,
      ease: 'power3.out',
      clearProps: 'transform,opacity',
    });

    const heroBg = document.querySelector('.hero-grid-bg');
    if (heroBg && window.ScrollTrigger) {
      gsap.to(heroBg, {
        y: 44,
        ease: 'none',
        scrollTrigger: {
          trigger: '.hero',
          start: 'top top',
          end: 'bottom top',
          scrub: true,
        },
      });
    }

    counters.forEach(el => {
      const target = parseFloat(el.dataset.counter);
      const decimals = Number(el.dataset.decimals || 0);
      const suffix = el.dataset.suffix || '';
      const obj = { val: 0 };
      gsap.to(obj, {
        val: target,
        duration: 1.35,
        ease: 'power2.out',
        onUpdate: () => {
          el.textContent = obj.val.toFixed(decimals) + suffix;
        },
      });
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
  });
});
