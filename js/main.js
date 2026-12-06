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

  // 3. Biểu đồ Hero (Apache ECharts Light Theme)
  const heroChartDom = document.getElementById('heroChart');
  let heroChart = null;
  if (heroChartDom && window.echarts) {
    heroChart = window.echarts.init(heroChartDom);
    const heroOption = {
      animation: !reducedMotion,
      animationDuration: 1100,
      animationEasing: 'cubicOut',
      tooltip: {
        trigger: 'axis',
        backgroundColor: '#ffffff',
        borderColor: '#cbd5e1',
        borderWidth: 1,
        textStyle: { color: '#0f172a', fontFamily: 'JetBrains Mono, monospace', fontSize: 11.5 },
      },
      grid: { top: 20, left: 42, right: 32, bottom: 28 },
      xAxis: {
        type: 'category',
        boundaryGap: false,
        data: ['Thô', 'Làm sạch', 'Lọc trùng', 'Hợp lệ', 'XLOOKUP', 'Báo cáo'],
        axisLine: { lineStyle: { color: '#cbd5e1' } },
        axisLabel: { color: '#475569', fontFamily: 'Be Vietnam Pro, sans-serif', fontSize: 11.5 },
      },
      yAxis: {
        type: 'value',
        min: 0,
        max: 100,
        splitLine: { lineStyle: { color: '#e2e8f0' } },
        axisLabel: {
          color: '#64748b',
          fontFamily: 'JetBrains Mono, monospace',
          fontSize: 10.5,
          formatter: '{value}%',
        },
      },
      series: [
        {
          name: 'Độ sạch dữ liệu (Mẫu)',
          type: 'line',
          smooth: 0.35,
          symbol: 'circle',
          symbolSize: 7,
          data: [45, 60, 72, 83, 94, 100],
          lineStyle: { width: 2.5, color: '#059669' },
          itemStyle: { color: '#059669', borderColor: '#ffffff', borderWidth: 2 },
          areaStyle: {
            color: new window.echarts.graphic.LinearGradient(0, 0, 0, 1, [
              { offset: 0, color: 'rgba(5, 150, 105, 0.22)' },
              { offset: 1, color: 'rgba(5, 150, 105, 0.02)' },
            ]),
          },
        },
        {
          name: 'Tỷ lệ lỗi chưa xử lý (%)',
          type: 'line',
          smooth: 0.35,
          symbol: 'diamond',
          symbolSize: 6,
          data: [55, 40, 28, 17, 6, 0],
          lineStyle: { width: 2, type: 'dashed', color: '#2563eb' },
          itemStyle: { color: '#2563eb' },
        },
      ],
    };
    heroChart.setOption(heroOption);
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
          opacity: 0,
          y: 22,
          duration: 0.55,
          ease: 'power2.out',
          clearProps: 'transform,opacity',
          scrollTrigger: {
            trigger: block,
            start: 'top 86%',
            once: true,
          },
        });
      });
    }
  });
});
