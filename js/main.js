/**
 * Main Orchestration, Hero Data Visualization & GSAP Motion Engine
 * ----------------------------------------------------------------
 * - Initializes Hero animated ECharts telemetry panel (synthetic order-integrity trend)
 * - Connects Excel Lab <-> Operations Intelligence Dashboard live sync
 * - Initializes Data Transformation Pipeline
 * - Configures purposeful GSAP + ScrollTrigger reveals, counters, subtle hero parallax,
 *   and full prefers-reduced-motion compliance
 */

document.addEventListener('DOMContentLoaded', () => {
  const reducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  // 1. Mobile Navigation Toggle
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

  // 2. Scroll Progress Bar & Active Nav Link Highlight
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

  // 3. Hero Animated ECharts Data Telemetry Panel (derived from synthetic dataset)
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
        backgroundColor: '#0c121e',
        borderColor: 'rgba(148,163,184,0.28)',
        textStyle: { color: '#f1f5f9', fontFamily: 'JetBrains Mono, monospace', fontSize: 11.5 },
      },
      grid: { top: 20, left: 42, right: 30, bottom: 28 },
      xAxis: {
        type: 'category',
        boundaryGap: false,
        data: ['Raw', 'Trimmed', 'Deduped', 'Validated', 'XLOOKUP', 'Reported'],
        axisLine: { lineStyle: { color: 'rgba(148,163,184,0.22)' } },
        axisLabel: { color: '#94a3b8', fontFamily: 'JetBrains Mono, monospace', fontSize: 10.5 },
      },
      yAxis: {
        type: 'value',
        min: 0,
        max: 100,
        splitLine: { lineStyle: { color: 'rgba(148,163,184,0.1)' } },
        axisLabel: {
          color: '#64748b',
          fontFamily: 'JetBrains Mono, monospace',
          fontSize: 10.5,
          formatter: '{value}%',
        },
      },
      series: [
        {
          name: 'Data Integrity Score (Demo)',
          type: 'line',
          smooth: 0.35,
          symbol: 'circle',
          symbolSize: 7,
          data: [45, 60, 72, 83, 94, 100],
          lineStyle: { width: 2.5, color: '#10b981' },
          itemStyle: { color: '#10b981', borderColor: '#070b12', borderWidth: 2 },
          areaStyle: {
            color: new window.echarts.graphic.LinearGradient(0, 0, 0, 1, [
              { offset: 0, color: 'rgba(16, 185, 129, 0.28)' },
              { offset: 1, color: 'rgba(16, 185, 129, 0.0)' },
            ]),
          },
        },
        {
          name: 'Unresolved Defects (%)',
          type: 'line',
          smooth: 0.35,
          symbol: 'diamond',
          symbolSize: 6,
          data: [55, 40, 28, 17, 6, 0],
          lineStyle: { width: 2, type: 'dashed', color: '#38bdf8' },
          itemStyle: { color: '#38bdf8' },
        },
      ],
    };
    heroChart.setOption(heroOption);
    window.addEventListener('resize', () => heroChart.resize());
  }

  // 4. Initialize Interactive Modules (Excel Lab -> Live Sync -> Dashboard, plus Pipeline)
  let dashboardApi = null;
  const excelApi = window.initExcelLab(evaluatedRows => {
    if (dashboardApi) dashboardApi.updateRows(evaluatedRows);
  });
  dashboardApi = window.initDashboard(excelApi.getEvaluatedRows());
  window.initDataPipeline();

  // 5. Copy Email Button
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
        copyBtn.textContent = 'Copied Email';
        setTimeout(() => { copyBtn.textContent = 'Copy Email'; }, 2200);
      } catch {
        copyBtn.textContent = email;
      }
    });
  }

  // 6. Purposeful GSAP + ScrollTrigger Animations (respecting prefers-reduced-motion)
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
    // Hero entrance stagger (subtle translateY, never blocking visibility if JS fails)
    gsap.from('.hero-anim', {
      opacity: 0,
      y: 18,
      duration: 0.65,
      stagger: 0.09,
      ease: 'power3.out',
      clearProps: 'transform,opacity',
    });

    // Subtle parallax on Hero grid backdrop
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

    // Animated numeric counters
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

    // Scroll-triggered reveals for sections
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
