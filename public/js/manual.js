/* ==========================================================================
   SAP-AFM-2026-01 — Cinematic Flight Manual Controller & PPTX Exporter
   ========================================================================== */

(function () {
  'use strict';

  const prefersReducedMotion = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  // 1. Scroll Progress Bar
  const progressEl = document.getElementById('scroll-progress');
  function updateProgress() {
    if (!progressEl) return;
    const max = document.documentElement.scrollHeight - window.innerHeight;
    const pct = max > 0 ? Math.min(100, Math.max(0, (window.scrollY / max) * 100)) : 0;
    progressEl.style.width = `${pct.toFixed(2)}%`;
  }
  window.addEventListener('scroll', updateProgress, { passive: true });
  updateProgress();

  // 2. Ambient Avionics Hero Canvas (Fallback & Atmospheric Depth)
  const canvas = document.getElementById('hero-canvas');
  if (canvas && !prefersReducedMotion) {
    const ctx = canvas.getContext('2d');
    let width = 0;
    let height = 0;
    let nodes = [];

    function resizeCanvas() {
      width = canvas.width = canvas.offsetWidth;
      height = canvas.height = canvas.offsetHeight;
      const count = Math.min(48, Math.max(20, Math.floor(width / 32)));
      nodes = Array.from({ length: count }, () => ({
        x: Math.random() * width,
        y: Math.random() * height,
        vx: (Math.random() - 0.5) * 0.32,
        vy: (Math.random() - 0.5) * 0.24,
        r: Math.random() * 1.6 + 0.8
      }));
    }

    function drawFrame() {
      ctx.clearRect(0, 0, width, height);
      for (let i = 0; i < nodes.length; i++) {
        const a = nodes[i];
        a.x += a.vx;
        a.y += a.vy;
        if (a.x < 0 || a.x > width) a.vx *= -1;
        if (a.y < 0 || a.y > height) a.vy *= -1;

        ctx.beginPath();
        ctx.arc(a.x, a.y, a.r, 0, Math.PI * 2);
        ctx.fillStyle = 'rgba(212, 175, 122, 0.45)';
        ctx.fill();

        for (let j = i + 1; j < nodes.length; j++) {
          const b = nodes[j];
          const dx = a.x - b.x;
          const dy = a.y - b.y;
          const dist = Math.hypot(dx, dy);
          if (dist < 140) {
            ctx.beginPath();
            ctx.moveTo(a.x, a.y);
            ctx.lineTo(b.x, b.y);
            ctx.strokeStyle = `rgba(56, 189, 248, ${(1 - dist / 140) * 0.16})`;
            ctx.lineWidth = 1;
            ctx.stroke();
          }
        }
      }
      requestAnimationFrame(drawFrame);
    }

    resizeCanvas();
    window.addEventListener('resize', resizeCanvas);
    requestAnimationFrame(drawFrame);
  }

  // 3. Scroll-Triggered Reveal & Viewport-Triggered Video Playback
  const revealEls = document.querySelectorAll('[data-reveal]');
  if ('IntersectionObserver' in window) {
    const revealObs = new IntersectionObserver(
      (entries, obs) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) {
            entry.target.classList.add('revealed');
            obs.unobserve(entry.target);
          }
        });
      },
      { threshold: 0.08 }
    );
    revealEls.forEach((el) => revealObs.observe(el));

    const videoObs = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          const vid = entry.target;
          const dataSrc = vid.getAttribute('data-src');
          if (entry.isIntersecting && !prefersReducedMotion) {
            if (dataSrc && !vid.getAttribute('src')) {
              vid.setAttribute('src', dataSrc);
              vid.addEventListener('error', () => {
                vid.style.display = 'none';
              }, { once: true });
            }
            const playPromise = vid.play();
            if (playPromise && typeof playPromise.catch === 'function') {
              playPromise.catch(() => {});
            }
          } else if (!vid.paused) {
            vid.pause();
          }
        });
      },
      { threshold: 0.15 }
    );
    document.querySelectorAll('video[data-src]').forEach((v) => videoObs.observe(v));
  } else {
    revealEls.forEach((el) => el.classList.add('revealed'));
  }

  // 4. Tab Group Controller
  document.querySelectorAll('[data-tab-group]').forEach((group) => {
    const buttons = group.querySelectorAll('.tab-btn');
    const panels = group.querySelectorAll('.tab-panel');

    buttons.forEach((btn) => {
      btn.addEventListener('click', () => {
        const targetId = btn.getAttribute('data-tab');
        buttons.forEach((b) => b.classList.remove('active'));
        panels.forEach((p) => p.classList.remove('active'));
        btn.classList.add('active');
        const targetPanel = group.querySelector(`#${targetId}`);
        if (targetPanel) targetPanel.classList.add('active');
      });
    });
  });

  // 5. Obsidian Outline Scroll-Spy
  const outlineLinks = Array.from(document.querySelectorAll('.outline-link'));
  const sections = outlineLinks
    .map((link) => document.querySelector(link.getAttribute('href')))
    .filter(Boolean);

  if ('IntersectionObserver' in window && sections.length > 0) {
    const observer = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) {
            const id = `#${entry.target.id}`;
            outlineLinks.forEach((link) => {
              link.classList.toggle('active', link.getAttribute('href') === id);
            });
          }
        });
      },
      { rootMargin: '-20% 0px -65% 0px', threshold: 0.05 }
    );
    sections.forEach((sec) => observer.observe(sec));
  }

  // 6. PDF Print Triggers
  ['btn-export-pdf', 'btn-export-pdf-footer'].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.addEventListener('click', () => window.print());
  });

  // 7. PowerPoint (.pptx) Export via PptxGenJS
  function exportPptx(triggerBtn) {
    if (typeof window.PptxGenJS === 'undefined') {
      alert('PowerPoint generator library is still loading or unavailable offline. Use Export PDF instead.');
      return;
    }

    const originalLabel = triggerBtn.textContent;
    triggerBtn.disabled = true;
    triggerBtn.textContent = 'Generating PPTX...';

    try {
      const pptx = new window.PptxGenJS();
      pptx.layout = 'LAYOUT_WIDE';
      pptx.author = 'Nyree Hinton';
      pptx.company = 'Sapientiae Ecosystem';
      pptx.title = 'SAP-AFM-2026-01 — Sapientiae Ecosystem Seed Capital Flight Manual';

      const BG = '05070B';
      const CARD = '10151E';
      const BORDER = '30363D';
      const TEXT = 'EEF2F7';
      const MUTED = '7F8CA0';
      const GOLD = 'D4AF7A';
      const CYAN = '38BDF8';
      const EMERALD = '10B981';
      const ROSE = 'F43F5E';

      function addHeader(slide, code, title) {
        slide.background = { color: BG };
        slide.addText(code, {
          x: 0.6, y: 0.35, w: 8.5, h: 0.25,
          fontFace: 'Consolas', fontSize: 10, bold: true, color: CYAN
        });
        slide.addText('SAP-AFM-2026-01 · REV 2.0', {
          x: 9.5, y: 0.35, w: 3.2, h: 0.25, align: 'right',
          fontFace: 'Consolas', fontSize: 9, color: MUTED
        });
        slide.addText(title, {
          x: 0.6, y: 0.62, w: 12.1, h: 0.45,
          fontFace: 'Arial', fontSize: 22, bold: true, color: TEXT
        });
        slide.addShape(pptx.ShapeType.line, {
          x: 0.6, y: 1.12, w: 12.1, h: 0,
          line: { color: BORDER, width: 1 }
        });
      }

      const s1 = pptx.addSlide();
      s1.background = { color: BG };
      s1.addText('AIRCRAFT FLIGHT MANUAL STANDARD · ASD-STE100', {
        x: 0.8, y: 1.1, w: 11.7, h: 0.3,
        fontFace: 'Consolas', fontSize: 11, bold: true, color: GOLD
      });
      s1.addText('Sapientiae Ecosystem\nSeed Capital Flight Manual', {
        x: 0.8, y: 1.55, w: 11.7, h: 1.5,
        fontFace: 'Arial', fontSize: 38, bold: true, color: TEXT
      });
      s1.addText(
        'Specification for $2,000.00 capital deployment across Sapientiae.io, Ree Productions, and the Markov Smart-Money Options Engine.',
        { x: 0.8, y: 3.25, w: 11.0, h: 0.7, fontFace: 'Arial', fontSize: 15, color: MUTED }
      );
      s1.addTable(
        [
          ['DOCUMENT ID', 'REVISION', 'CAPITAL ENVELOPE', 'PRINCIPAL', 'STATUS'],
          ['SAP-AFM-2026-01', 'REV 2.0 (2026-12-16)', '$2,000.00 USD (100%)', 'Nyree Hinton', 'PRE-FLIGHT READY']
        ],
        {
          x: 0.8, y: 4.4, w: 11.7,
          fontFace: 'Consolas', fontSize: 10, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s2 = pptx.addSlide();
      addHeader(s2, 'SECTION 1.0 · GENERAL & SYSTEM OVERVIEW', 'Operational Airframe & Readiness Telemetry');
      s2.addTable(
        [
          ['Subsystem', 'Readiness', 'Production Environment', 'Primary Metric'],
          ['Sapientiae.io', '92%', 'Cloudflare Workers / R2 / D1 / Containers', '7.5M+ NHTSA records indexed'],
          ['Markov Smart-Money Engine', '90%', 'Python Quant Core + Robinhood MCP (••••9877)', '+405.66% 3Y walk-forward (2.26 Sharpe)'],
          ['Ree Productions', '85%', 'Cloudflare Worker Site + 4 Master Singles', '69 BMI works · 171 MLC recordings']
        ],
        {
          x: 0.6, y: 1.4, w: 12.1,
          fontFace: 'Arial', fontSize: 12, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s3 = pptx.addSlide();
      addHeader(s3, 'SECTION 2.0 · AVIONICS & RESEARCH SUBSYSTEMS', 'Dual-Engine Intelligence Spine ($500.00 / Year)');
      s3.addTable(
        [
          ['Subsystem', 'Annual Cost', 'Daily Rate', 'Operational Scope'],
          ['Grok Annual', '$300.00', '$0.82', 'Real-time X/market sentiment, catalyst velocity, options flow, code generation'],
          ['Perplexity Annual', '$200.00', '$0.55', 'Cited SAM.gov RFP discovery, DOT/NHTSA grants, PA LLC/Copyright, SEC 10-K/Q'],
          ['Combined Spine', '$500.00', '$1.37', 'Full quantitative, legal, and procurement support across all 3 entities']
        ],
        {
          x: 0.6, y: 1.5, w: 12.1,
          fontFace: 'Arial', fontSize: 12, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s4 = pptx.addSlide();
      addHeader(s4, 'SECTION 3.0 · VEHICLE INTELLIGENCE SYSTEM', 'Sapientiae.io — Automotive Safety AI & MBE Certification');
      s4.addTable(
        [
          ['Parameter', 'Specification'],
          ['Architecture', '100% Serverless on Cloudflare Workers, R2, D1, Queues, Containers + 7B LoRA LLM'],
          ['Data Coverage', '7.5M+ NHTSA Recalls/TSBs/Logs · 31,977 Vehicles (70 Makes · 4,521 Models)'],
          ['Commercial Rails', 'Consumer SaaS ($4.99–$78 Stripe D1) · B2B/Gov DaaS ($10K/yr, API $299–$749/mo)'],
          ['Capital Allocation', '$400.00 — Small Minority Business Certification (MBE/WBE/SBE) for Gov RFPs']
        ],
        {
          x: 0.6, y: 1.45, w: 12.1,
          fontFace: 'Arial', fontSize: 12, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s5 = pptx.addSlide();
      addHeader(s5, 'SECTION 4.0 · PUBLISHING & RIGHTS ADMINISTRATION', 'Ree Productions — 200% Rights Retention Protocol');
      s5.addTable(
        [
          ['Filing / Asset', 'Specification', 'Allocation'],
          ['PA LLC Filing', 'Certificate of Organization (DSCB:15-8821) — name clear', '$125.00'],
          ['DistroKid Musician Plus', 'Custom Ree Productions label + scheduled pitching', '$44.99'],
          ['EIN + PRO + MLC + SX', 'IRS SS-4 + ASCAP Writer/Pub + MLC + SoundExchange', '$0.00'],
          ['Copyright Form SR', 'Master + composition (file before 2027-01-05 fee hike)', '$65.00*'],
          ['Catalog Scope', '4 Ree Soul singles (001–004) + AvarexNJ (69 BMI / 171 MLC works)', '50/40/10 Split']
        ],
        {
          x: 0.6, y: 1.45, w: 12.1,
          fontFace: 'Arial', fontSize: 11.5, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s6 = pptx.addSlide();
      addHeader(s6, 'SECTION 5.0 · LIMITATIONS & QUANTITATIVE GATES', 'Markov 3×3 Matrix & 8 Hard Operational Limiters');
      s6.addTable(
        [
          ['Gate', 'Hard Rule', 'Gate', 'Hard Rule'],
          ['G1', '60–150 DTE & ≤ 2.5× T_conv', 'G5', 'Open Interest ≥ 500 contracts/leg'],
          ['G2', '0.25–0.45 |Delta| (no OTM lottery)', 'G6', 'Top Fresh Dollar-Delta Flow'],
          ['G3', '10% ITM to 25% OTM envelope', 'G7', 'Earnings IV → vertical debit spread'],
          ['G4', 'Bid/Ask spread ≤ 12% of mark', 'G8', 'Hard 30-DTE exit + Ban avg down (−15%)']
        ],
        {
          x: 0.6, y: 1.45, w: 12.1,
          fontFace: 'Consolas', fontSize: 11, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );
      s6.addText(
        'LIVE SCAN 2026-12-13: 469 Stocks · −29.4% Avg Edge (121 Bears vs. 32 Bulls). Bear→Bear persistence: 83.3%. Top Bear Leaders: IREN (−90.8%), WULF (−87.8%).',
        { x: 0.6, y: 4.3, w: 12.1, h: 0.8, fontFace: 'Consolas', fontSize: 11, color: ROSE }
      );

      const s7 = pptx.addSlide();
      addHeader(s7, 'SECTION 6.0 · FLIGHT TEST & PERFORMANCE DATA', 'Audited Backtests & Live Robinhood MCP Telemetry');
      s7.addTable(
        [
          ['Benchmark / Account', 'Result', 'Verified Telemetry (2026-12-15 Close)'],
          ['3Y Walk-Forward Backtest', '+405.66%', '2.26 Sharpe · −22.86% Max DD · vs. +11.45% IWM'],
          ['7Y Historical EDA (n=178)', '+$99,270 Net', '+$212,118 Wins / −$112,848 Losses · 1.88x PF · 3.79x Payoff'],
          ['Main Account (••••7088)', '+$36,314.86', '+29.98% Lifetime Return on Risk'],
          ['Live MCP Pilot (••••9877)', '$2,020.24', '+$254.00 Realized P&L (+25.05% RoR) across 6 closed trades']
        ],
        {
          x: 0.6, y: 1.45, w: 12.1,
          fontFace: 'Arial', fontSize: 12, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s8 = pptx.addSlide();
      addHeader(s8, 'SECTION 7.0 · CAPITAL DEPLOYMENT LEDGER', 'Itemized $2,000.00 Allocation');
      s8.addTable(
        [
          ['Line', 'Allocation Target', 'System', 'Amount', 'Share'],
          ['01', 'Markov Engine & Quant Scaling', 'Robinhood MCP', '$700.00', '35%'],
          ['02', 'Small Minority Business Cert.', 'Sapientiae.io', '$400.00', '20%'],
          ['03', 'Grok Annual Membership', 'All 3 Ventures', '$300.00', '15%'],
          ['04', 'Perplexity Annual Membership', 'All 3 Ventures', '$200.00', '10%'],
          ['05', 'Ree Productions Incorporation', 'Ree Productions', '$200.00', '10%'],
          ['06', 'Filing & Compute Reserve', 'Ecosystem Buffer', '$200.00', '10%'],
          ['—', 'TOTAL SEED CAPITAL ENVELOPE', 'ALL SYSTEMS', '$2,000.00', '100%']
        ],
        {
          x: 0.6, y: 1.4, w: 12.1,
          fontFace: 'Consolas', fontSize: 11, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s9 = pptx.addSlide();
      addHeader(s9, 'SECTION 7.2 · 90-DAY FLIGHT PLAN', 'Procedural Execution Roadmap');
      s9.addTable(
        [
          ['Phase I · Days 1–30', 'Phase II · Days 31–60', 'Phase III · Days 61–90'],
          [
            '• Activate Grok ($300) + Perplexity ($200)\n• File Ree PA LLC ($125), EIN & Form SR ($65) before 2027-01-05\n• Submit Sapientiae MBE/SBE ($400)',
            '• Release A Little Room for Me + 200% admin (69 BMI / 171 MLC)\n• Expand Markov 500-stock scanner + 30-DTE alerts\n• Begin B2B & municipal demos on sapientiae.io',
            '• Submit initial MBE grant & fleet-safety bids\n• Conduct 90-day Robinhood MCP audit\n• Reinvest trading, SaaS & publishing cash flows'
          ]
        ],
        {
          x: 0.6, y: 1.5, w: 12.1,
          fontFace: 'Arial', fontSize: 12, color: TEXT,
          fill: { color: CARD }, border: { pt: 1, color: BORDER }
        }
      );

      const s10 = pptx.addSlide();
      addHeader(s10, 'DISCLOSURES · WARNINGS & PROVENANCE', 'Regulatory & Risk Boundaries');
      s10.addText(
        'WARNING: Options trading involves substantial risk of capital loss. Past backtest (+405.66%) and historical EDA (+$99,270) results do not guarantee future returns.\n\n' +
        'CAUTION: Submit Copyright Form SR ($65.00) prior to 2027-01-05 to avoid statutory fee increases.\n\n' +
        'NOTE: Robinhood snapshots (••••7088, ••••9877) reflect market close on 2026-12-15. All entity and copyright filings execute directly via official PA DOS, IRS, and Copyright.gov portals.',
        { x: 0.6, y: 1.5, w: 12.1, h: 4.5, fontFace: 'Arial', fontSize: 14, color: EMERALD }
      );

      pptx.writeFile({ fileName: 'SAP-AFM-2026-01_Proposal.pptx' }).finally(() => {
        triggerBtn.disabled = false;
        triggerBtn.textContent = originalLabel;
      });
    } catch (err) {
      console.error('PPTX export failed:', err);
      alert('Failed to generate PowerPoint file. Use Export PDF instead.');
      triggerBtn.disabled = false;
      triggerBtn.textContent = originalLabel;
    }
  }

  ['btn-export-pptx', 'btn-export-pptx-footer'].forEach((id) => {
    const el = document.getElementById(id);
    if (el) el.addEventListener('click', () => exportPptx(el));
  });
})();
