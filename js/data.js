/**
 * Synthetic B2B Order & SKU Operations Dataset
 * --------------------------------------------
 * CLEAR NOTICE: 100% synthetic demonstration data created strictly to showcase
 * Excel formulas (XLOOKUP, Pivot, Validation), data cleaning pipelines, and
 * operational reconciliation. Contains zero confidential employer data.
 */

window.OPS_DATA = (() => {
  // Reference Dataset B: Master SKU & Quote Price Catalog (for XLOOKUP matching)
  const SKU_MASTER = [
    { sku: 'CNC-AL6061-01', name: 'Aluminum 6061 Bracket', category: 'CNC Machining', quotePrice: 145.00, stdLeadDays: 5, status: 'Active' },
    { sku: 'CNC-SS304-02',  name: 'Stainless 304 Flange',  category: 'CNC Machining', quotePrice: 210.00, stdLeadDays: 7, status: 'Active' },
    { sku: 'SHT-CRS16-03',  name: 'Cold-Rolled Steel Panel', category: 'Sheet Metal', quotePrice: 88.50,  stdLeadDays: 4, status: 'Active' },
    { sku: 'SHT-AL5052-04', name: 'Anodized Enclosure Lid', category: 'Sheet Metal', quotePrice: 112.00, stdLeadDays: 6, status: 'Active' },
    { sku: 'INJ-ABS-05',    name: 'ABS Housing Shell',      category: 'Injection Molding', quotePrice: 34.00, stdLeadDays: 10, status: 'Active' },
    { sku: 'INJ-PC-06',     name: 'Polycarbonate Lens Cap', category: 'Injection Molding', quotePrice: 27.50, stdLeadDays: 9, status: 'Active' },
    { sku: '3DP-NYL12-07',  name: 'SLS Nylon 12 Manifold',  category: '3D Printing', quotePrice: 64.00, stdLeadDays: 3, status: 'Active' },
    { sku: '3DP-RES-08',    name: 'SLA Tough Resin Guide',  category: '3D Printing', quotePrice: 49.00, stdLeadDays: 3, status: 'Active' },
    { sku: 'CNC-TI64-09',   name: 'Titanium Shaft Spacer',  category: 'CNC Machining', quotePrice: 390.00, stdLeadDays: 12, status: 'Active' },
    { sku: 'SHT-BRS-10',    name: 'Brass Contact Clip',     category: 'Sheet Metal', quotePrice: 19.50, stdLeadDays: 5, status: 'Active' },
  ];

  // Raw Dataset A: Incoming Synthetic B2B Purchase Orders (seeded with realistic ops defects)
  // Defects seeded:
  // - Whitespace / inconsistent casing in sku, channel, account
  // - Duplicate PO numbers (PO-2603, PO-2611)
  // - Missing required fields (owner or etaDate blank)
  // - PO Unit Price vs Quote Price discrepancies
  // - Unrecognized SKU code (SKU typo / legacy code)
  const RAW_ORDERS = [
    { id: 1,  po: 'PO-2601', period: '2026-01', account: 'Northstar Robotics (Demo)',   channel: 'Direct B2B',  region: 'North America', sku: 'CNC-AL6061-01', qty: 40,  poPrice: 145.00, etaDate: '2026-01-14', slaHours: 4,  owner: 'Ops-A' },
    { id: 2,  po: 'PO-2602', period: '2026-01', account: '  meridian industrial (demo)', channel: 'direct b2b',  region: 'North America', sku: '  cnc-ss304-02 ', qty: 25, poPrice: 210.00, etaDate: '2026-01-18', slaHours: 6,  owner: 'Ops-B' },
    { id: 3,  po: 'PO-2603', period: '2026-01', account: 'Apex Automation (Demo)',      channel: 'Marketplace', region: 'Europe',        sku: 'SHT-CRS16-03',  qty: 60,  poPrice: 82.00,  etaDate: '2026-01-20', slaHours: 9,  owner: 'Ops-A' },
    { id: 4,  po: 'PO-2603', period: '2026-01', account: 'Apex Automation (Demo)',      channel: 'Marketplace', region: 'Europe',        sku: 'SHT-CRS16-03',  qty: 60,  poPrice: 82.00,  etaDate: '2026-01-20', slaHours: 9,  owner: 'Ops-A' }, // Duplicate PO
    { id: 5,  po: 'PO-2604', period: '2026-01', account: 'Kestrel MedTech (Demo)',      channel: 'Direct B2B',  region: 'North America', sku: 'INJ-ABS-05',    qty: 180, poPrice: 34.00,  etaDate: '',           slaHours: 14, owner: 'Ops-C' }, // Missing ETA
    { id: 6,  po: 'PO-2605', period: '2026-01', account: 'Vanguard Mobility (Demo)',    channel: 'Distributor', region: 'APAC',          sku: '3DP-NYL12-07',  qty: 50,  poPrice: 64.00,  etaDate: '2026-01-25', slaHours: 5,  owner: 'Ops-B' },
    { id: 7,  po: 'PO-2606', period: '2026-02', account: 'solaris energy (demo) ',      channel: 'DIRECT B2B',  region: 'Europe',        sku: 'sht-al5052-04', qty: 35,  poPrice: 124.50, etaDate: '2026-02-09', slaHours: 11, owner: 'Ops-A' }, // Casing + Price Diff
    { id: 8,  po: 'PO-2607', period: '2026-02', account: 'Helios Instruments (Demo)',   channel: 'Marketplace', region: 'North America', sku: 'CNC-TI64-09',   qty: 12,  poPrice: 390.00, etaDate: '2026-02-14', slaHours: 3,  owner: 'Ops-C' },
    { id: 9,  po: 'PO-2608', period: '2026-02', account: 'Cobalt Systems (Demo)',       channel: 'Direct B2B',  region: 'APAC',          sku: 'INJ-PC-06',     qty: 220, poPrice: 27.50,  etaDate: '2026-02-16', slaHours: 5,  owner: '' },      // Missing Owner
    { id: 10, po: 'PO-2609', period: '2026-02', account: 'Orion Hardware (Demo)',       channel: 'Distributor', region: 'North America', sku: 'CNC-AL6061-99', qty: 30,  poPrice: 145.00, etaDate: '2026-02-21', slaHours: 16, owner: 'Ops-B' }, // Unmatched SKU
    { id: 11, po: 'PO-2610', period: '2026-02', account: 'Vector Dynamics (Demo)',      channel: 'Marketplace', region: 'Europe',        sku: '3DP-RES-08',    qty: 90,  poPrice: 49.00,  etaDate: '2026-02-24', slaHours: 4,  owner: 'Ops-A' },
    { id: 12, po: 'PO-2611', period: '2026-02', account: '  stratos labs (demo)',       channel: 'marketplace', region: 'North America', sku: 'SHT-BRS-10 ',   qty: 300, poPrice: 19.50,  etaDate: '2026-02-27', slaHours: 6,  owner: 'Ops-C' },
    { id: 13, po: 'PO-2611', period: '2026-02', account: '  stratos labs (demo)',       channel: 'marketplace', region: 'North America', sku: 'SHT-BRS-10 ',   qty: 300, poPrice: 19.50,  etaDate: '2026-02-27', slaHours: 6,  owner: 'Ops-C' }, // Duplicate PO
    { id: 14, po: 'PO-2612', period: '2026-03', account: 'Atlas Precision (Demo)',      channel: 'Direct B2B',  region: 'Europe',        sku: 'CNC-SS304-02',  qty: 40,  poPrice: 195.00, etaDate: '2026-03-08', slaHours: 8,  owner: 'Ops-A' }, // Price Diff
    { id: 15, po: 'PO-2613', period: '2026-03', account: 'Pulse Medical (Demo)',        channel: 'Direct B2B',  region: 'North America', sku: 'CNC-AL6061-01', qty: 55,  poPrice: 145.00, etaDate: '2026-03-11', slaHours: 4,  owner: 'Ops-B' },
    { id: 16, po: 'PO-2614', period: '2026-03', account: 'Nova Logistics (Demo)',       channel: 'Distributor', region: 'APAC',          sku: 'SHT-CRS16-03',  qty: 80,  poPrice: 88.50,  etaDate: '2026-03-15', slaHours: 5,  owner: 'Ops-C' },
    { id: 17, po: 'PO-2615', period: '2026-03', account: 'Boreal Tech (Demo)',          channel: 'Marketplace', region: 'Europe',        sku: 'INJ-ABS-05',    qty: 140, poPrice: 37.50,  etaDate: '2026-03-19', slaHours: 12, owner: 'Ops-A' }, // Price Diff
    { id: 18, po: 'PO-2616', period: '2026-03', account: 'Zenith Robotics (Demo)',      channel: 'Direct B2B',  region: 'North America', sku: '3DP-NYL12-07',  qty: 75,  poPrice: 64.00,  etaDate: '',           slaHours: 10, owner: 'Ops-B' }, // Missing ETA
    { id: 19, po: 'PO-2617', period: '2026-03', account: 'Cinder Fab (Demo)',           channel: 'Distributor', region: 'Europe',        sku: 'SHT-AL5052-04', qty: 45,  poPrice: 112.00, etaDate: '2026-03-26', slaHours: 4,  owner: 'Ops-C' },
    { id: 20, po: 'PO-2618', period: '2026-03', account: 'Delta Optics (Demo)',         channel: 'Marketplace', region: 'APAC',          sku: 'INJ-PC-06',     qty: 160, poPrice: 27.50,  etaDate: '2026-03-29', slaHours: 5,  owner: 'Ops-A' },
  ];

  // Prior Period Baseline (Q4 2025 Synthetic Comparison Baseline for Operations Dashboard)
  const PRIOR_PERIOD_SUMMARY = {
    '2026-01': { label: 'Jan', priorMonth: 'Oct 2025', priorValue: 26800, priorOrders: 5, priorCleanRate: 60.0 },
    '2026-02': { label: 'Feb', priorMonth: 'Nov 2025', priorValue: 29400, priorOrders: 6, priorCleanRate: 66.7 },
    '2026-03': { label: 'Mar', priorMonth: 'Dec 2025', priorValue: 33200, priorOrders: 7, priorCleanRate: 71.4 },
  };

  // Pure helper functions shared across Excel Lab, Pipeline, and Dashboard
  function titleCaseAccount(str) {
    return str
      .trim()
      .replace(/\s+/g, ' ')
      .replace(/\b\w/g, c => c.toUpperCase())
      .replace(/\(Demo\)/i, '(Demo)');
  }

  function normalizeChannel(str) {
    const clean = str.trim().toLowerCase();
    if (clean === 'direct b2b') return 'Direct B2B';
    if (clean === 'marketplace') return 'Marketplace';
    if (clean === 'distributor') return 'Distributor';
    return str.trim();
  }

  const CHANNEL_VI = {
    'Direct B2B': 'B2B Trực tiếp',
    'Marketplace': 'Sàn TMĐT',
    'Distributor': 'Nhà phân phối',
  };

  function channelLabel(ch) {
    const norm = normalizeChannel(ch);
    return CHANNEL_VI[norm] || norm;
  }

  function normalizeSku(str) {
    return str.trim().toUpperCase();
  }

  function cloneOrders(list) {
    return list.map(r => ({ ...r }));
  }

  function cloneMaster(list) {
    return list.map(r => ({ ...r }));
  }

  function evaluateRow(row, allRows, masterMap, options = {}) {
    const cleanSku = options.normalized ? row.sku : row.sku;
    const master = masterMap.get(cleanSku) || null;
    const poTotal = Number((row.qty * row.poPrice).toFixed(2));
    const quotePrice = master ? master.quotePrice : null;
    const variance = quotePrice !== null ? Number(((row.poPrice - quotePrice) * row.qty).toFixed(2)) : null;

    const poCount = allRows.filter(r => r.po === row.po).length;
    const hasWhitespace =
      row.sku !== row.sku.trim() ||
      row.sku !== row.sku.toUpperCase() ||
      row.account !== row.account.trim() ||
      row.channel !== normalizeChannel(row.channel);
    const isDuplicate = poCount > 1;
    const isMissing = !row.etaDate || !row.owner;
    const isSkuMissing = !master;
    const isPriceDiff = quotePrice !== null && Math.abs(row.poPrice - quotePrice) > 0.001;
    // A blank ETA/owner that gets auto-suggested (Lead time default, Ops-Queue) is NOT the
    // same thing as a human-verified value. It must stay flagged for manual confirmation —
    // never silently reclassified as CLEAN — so the demo doesn't claim 100% resolved when
    // part of it is a placeholder nobody has actually checked yet.
    const isPendingConfirm = Boolean(row.etaAutoFilled || row.ownerAutoFilled);

    const issues = [];
    if (isDuplicate) issues.push('DUPLICATE_PO');
    if (hasWhitespace) issues.push('FORMAT_NOISE');
    if (isMissing) issues.push('MISSING_FIELD');
    if (isSkuMissing) issues.push('SKU_NOT_FOUND');
    if (isPriceDiff) issues.push('PRICE_MISMATCH');
    if (isPendingConfirm) issues.push('PENDING_CONFIRM');

    let status = 'CLEAN';
    if (isSkuMissing || isPriceDiff || isDuplicate) status = 'ERROR';
    else if (isMissing || hasWhitespace || isPendingConfirm) status = 'WARNING';

    return {
      ...row,
      poTotal,
      quotePrice,
      variance,
      category: master ? master.category : 'Unmapped',
      issues,
      status,
      isDuplicate,
      hasWhitespace,
      isMissing,
      isSkuMissing,
      isPriceDiff,
      isPendingConfirm,
    };
  }

  return {
    SKU_MASTER,
    RAW_ORDERS,
    PRIOR_PERIOD_SUMMARY,
    titleCaseAccount,
    normalizeChannel,
    channelLabel,
    normalizeSku,
    cloneOrders,
    cloneMaster,
    evaluateRow,
  };
})();
