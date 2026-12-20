import {
  FREE_ORDER_LIMIT,
  CANONICAL_FIELDS,
  ACCOUNTING_DISCLAIMER_TH,
  ACCOUNTING_DISCLAIMER_EN,
  WHT_LABEL_TH,
  WHT_LABEL_EN,
  parseTabularFile,
  parseSkuCostMap,
  reconcileDatasets,
  exportUtf8BomCsv,
  exportMultiSheetXlsx,
  getSampleDatasetFiles
} from './lib/engine.js';

const IS_STANDALONE_PRO = Boolean(window.__ECOMTAX_STANDALONE_PRO__);

const state = {
  lang: 'th',
  datasets: [],
  skuCosts: new Map(),
  skuFileName: '',
  vatRegistered: false,
  isPro: IS_STANDALONE_PRO || localStorage.getItem('ecomtax_pro_unlocked') === '1',
  licenseKey: localStorage.getItem('ecomtax_license_key') || '',
  reconciled: null,
  activeTab: 'platform',
  editingDatasetIdx: -1
};

const I18N = {
  th: {
    privacyBanner: '🔒 ประมวลผลในเบราว์เซอร์ของคุณ 100% — ข้อมูลยอดขายและไฟล์ Excel/CSV ไม่ถูกอัปโหลดขึ้นเซิร์ฟเวอร์ใดๆ',
    brandSub: 'โปรแกรมรวมยอดขาย-ค่าธรรมเนียม-ภาษี Shopee + Lazada + TikTok Shop',
    unlockBtn: '🔑 ปลดล็อก Pro ($15)',
    badgeOffline: 'รันในเครื่อง 100% / Offline-Ready',
    badgeTax: 'แยกยอดขายเต็ม + WHT 3% + ค่าธรรมเนียม',
    badgeFlow: 'พร้อมส่งเข้า FlowAccount / PEAK',
    heroTitle: 'รวมยอดขาย Shopee + Lazada + TikTok Shop ใน 10 วินาที — ไม่ต้องจ่ายรายเดือน',
    heroDesc: 'ลากวางไฟล์ .CSV หรือ .XLSX จาก Seller Center เพื่อแยก ยอดขายเต็ม (Gross) vs ค่าคอมมิชชัน/ค่าธุรกรรม/ค่าส่ง/ส่วนลด vs ภาษีหัก ณ ที่จ่าย 3% และกำไรสุทธิต่อ SKU พร้อม Export เป็น Excel & CSV ภาษาไทยไม่เพี้ยน',
    loadSampleBtn: '⚡ โหลดตัวอย่าง 3 แพลตฟอร์ม (16 ออเดอร์)',
    chooseFilesBtn: '📂 เลือกไฟล์ .CSV / .XLSX',
    compareTitle: 'ทำไมร้านค้าออนไลน์เลือก EcomTax Local?',
    step1Title: '1. นำเข้าไฟล์รายงานจาก Seller Center (.CSV หรือ .XLSX)',
    clearAll: 'ล้างไฟล์ทั้งหมด',
    dropTitle: 'ลากวางไฟล์ .csv / .xlsx จาก Shopee, Lazada, TikTok Shop ที่นี่',
    dropSub: 'รองรับทั้งหัวคอลัมน์ภาษาไทยและอังกฤษ • รวมหลายไฟล์พร้อมกันได้ • ข้อมูลไม่ออกนอกเครื่อง',
    skuCostLabel: 'ไฟล์ต้นทุนสินค้าต่อ SKU (ไม่บังคับ)',
    uploadSkuBtn: '📊 อัปโหลดต้นทุน SKU',
    sampleSkuBtn: 'ใช้ต้นทุนตัวอย่าง',
    vatLabel: 'ร้านค้าจด VAT 7% (แยกภาษีขาย Output VAT ในชีต FlowAccount/PEAK)',
    step2Title: '2. ผลลัพธ์การกระทบยอด & ส่งออกรายงาน (Export)',
    exportCsv: '⬇ Export UTF-8 BOM .CSV (Excel ไทยไม่เพี้ยน)',
    exportXlsx: '📊 Export Multi-Sheet .XLSX (FlowAccount / PEAK)',
    tabPlatform: 'สรุปแยกแพลตฟอร์ม & ภาษี',
    tabSku: 'กำไรสุทธิต่อ SKU',
    tabOrders: 'รายการออเดอร์ทั้งหมด',
    proTitle: 'ปลดล็อกไม่จำกัดออเดอร์ + รวมหลายเดือน + Export Multi-Sheet Excel เต็มรูปแบบ',
    proDesc: 'ฟรีใช้ได้ 50 ออเดอร์แรก + CSV ภาษาไทย • เวอร์ชัน Pro จ่ายครั้งเดียวจบ ไม่มีรายเดือน พร้อมไฟล์ Offline ใช้งานบนเครื่องตลอดชีพ',
    buyBtn: 'ซื้อ Pro $15 (Gumroad)',
    verifyBtn: 'ยืนยัน License Key',
    mapperHint: 'ระบบจับคู่คอลัมน์ให้อัตโนมัติแล้ว หากแพลตฟอร์มอัปเดตชื่อคอลัมน์ใหม่ คุณสามารถปรับเลือกให้ตรงได้ทันที',
    previewTitle: 'ตัวอย่าง 3 แถวแรกจากไฟล์:',
    saveMapper: 'บันทึกการจับคู่ & คำนวณใหม่'
  },
  en: {
    privacyBanner: '🔒 100% Local Browser Processing — Store sales files NEVER leave your computer',
    brandSub: 'Shopee + Lazada + TikTok Shop Tax, Fee & SKU Profit Reconciler',
    unlockBtn: '🔑 Unlock Pro ($15)',
    badgeOffline: '100% Client-Side / Offline-Ready',
    badgeTax: 'Gross Sales + WHT 3% + Platform Fees',
    badgeFlow: 'FlowAccount / PEAK Ready',
    heroTitle: 'Reconcile Shopee + Lazada + TikTok Shop in 10 Seconds — Zero Monthly Fees',
    heroDesc: 'Drop .CSV or .XLSX exports to separate Gross Sales, Commissions, Payment Fees, Shipping, Vouchers, 3% WHT, and Net Profit per SKU. Export Thai-safe UTF-8 BOM CSV & multi-sheet Excel locally.',
    loadSampleBtn: '⚡ Load 3-Platform Sample (16 Orders)',
    chooseFilesBtn: '📂 Choose .CSV / .XLSX Files',
    compareTitle: 'Why Sellers Choose EcomTax Local',
    step1Title: '1. Import Seller Center Exports (.CSV or .XLSX)',
    clearAll: 'Clear All Files',
    dropTitle: 'Drag & drop .csv / .xlsx files from Shopee, Lazada, or TikTok Shop',
    dropSub: 'Supports Thai & English headers • Multi-file merge • Zero server upload',
    skuCostLabel: 'SKU Unit Cost File (Optional)',
    uploadSkuBtn: '📊 Upload SKU Costs',
    sampleSkuBtn: 'Load Sample Costs',
    vatLabel: 'VAT 7% Registered (Split Output VAT in FlowAccount/PEAK sheet)',
    step2Title: '2. Reconciliation Breakdown & Exports',
    exportCsv: '⬇ Export UTF-8 BOM .CSV',
    exportXlsx: '📊 Export Multi-Sheet .XLSX (FlowAccount / PEAK)',
    tabPlatform: 'Platform & Tax Summary',
    tabSku: 'Net Profit by SKU',
    tabOrders: 'All Orders',
    proTitle: 'Unlock Unlimited Orders, Multi-Month Merge & Full Multi-Sheet Excel Export',
    proDesc: 'Free up to 50 orders + UTF-8 CSV • One-time $15 lifetime license includes standalone offline bundle.',
    buyBtn: 'Buy Pro $15 (Gumroad)',
    verifyBtn: 'Verify License Key',
    mapperHint: 'Columns were auto-detected. Adjust any field below if a marketplace changed its export header.',
    previewTitle: 'First 3 Rows Preview:',
    saveMapper: 'Save Mapping & Recalculate'
  }
};

const FIELD_LABELS = {
  orderId: 'Order ID / หมายเลขคำสั่งซื้อ',
  orderDate: 'Order Date / วันที่สั่งซื้อ',
  sku: 'SKU / รหัสสินค้า',
  productName: 'Product Name / ชื่อสินค้า',
  quantity: 'Qty / จำนวน',
  grossSales: 'Gross Sales / ยอดขายเต็ม',
  sellerDiscount: 'Seller Discount / ส่วนลดร้านค้า',
  commissionFee: 'Commission / ค่าคอมมิชชั่น',
  transactionFee: 'Transaction Fee / ค่าธุรกรรม',
  shippingFee: 'Shipping Fee / ค่าส่งผู้ขาย',
  serviceFee: 'Service Fee / ค่าบริการอื่น',
  whtTax: 'WHT 3% / ภาษีหัก ณ ที่จ่าย',
  netPayout: 'Net Payout / ยอดโอนสุทธิ',
  status: 'Status / สถานะ'
};

const $ = (id) => document.getElementById(id);

function fmt(n) {
  return Number(n || 0).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function escapeHtml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function applyLanguage() {
  const dict = I18N[state.lang];
  document.querySelectorAll('[data-i18n]').forEach((el) => {
    const key = el.getAttribute('data-i18n');
    if (dict[key]) el.textContent = dict[key];
  });
  const badge = $('planBadge');
  if (state.isPro) {
    badge.textContent = IS_STANDALONE_PRO ? 'PRO OFFLINE UNLOCKED' : 'PRO UNLOCKED (UNLIMITED)';
    badge.className = 'badge badge-pro';
  } else {
    badge.textContent = state.lang === 'th' ? `FREE (ฟรีสูงสุด ${FREE_ORDER_LIMIT} ออเดอร์)` : `FREE (≤ ${FREE_ORDER_LIMIT} orders)`;
    badge.className = 'badge badge-teal';
  }
}

function recomputeAndRender() {
  if (state.datasets.length === 0) {
    $('resultsSection').classList.add('hidden');
    $('limitAlert').classList.add('hidden');
    if ($('excludedAlert')) $('excludedAlert').classList.add('hidden');
    $('diffAlert').classList.add('hidden');
    $('clearAllBtn').classList.add('hidden');
    renderFileList();
    return;
  }

  $('clearAllBtn').classList.remove('hidden');
  state.reconciled = reconcileDatasets(state.datasets, {
    isPro: state.isPro,
    freeLimit: FREE_ORDER_LIMIT,
    skuCosts: state.skuCosts,
    vatRegistered: state.vatRegistered
  });

  renderFileList();
  renderAlerts();
  renderKpis();
  const discEl = $('accountingDisclaimer');
  if (discEl) {
    discEl.textContent = `ℹ️ ${state.lang === 'th' ? ACCOUNTING_DISCLAIMER_TH : ACCOUNTING_DISCLAIMER_EN}`;
  }
  renderPlatformTable();
  renderSkuTable();
  renderOrdersTable();
  $('resultsSection').classList.remove('hidden');
}

function renderFileList() {
  const wrap = $('fileList');
  if (state.datasets.length === 0) {
    wrap.innerHTML = '';
    return;
  }
  wrap.innerHTML = state.datasets.map((ds, idx) => {
    const plat = ds.platform || ds.detectedPlatform || 'Other';
    const platCls = plat.startsWith('TikTok') ? 'TikTok' : plat;
    return `
      <div class="file-item">
        <div class="file-meta">
          <span class="plat-pill plat-${escapeHtml(platCls)}">${escapeHtml(plat)}</span>
          <strong>${escapeHtml(ds.fileName)}</strong>
          <span style="font-size:12px;color:var(--muted);">${ds.dataRows.length} rows • ${ds.headers.length} cols</span>
        </div>
        <div style="display:flex;gap:8px;align-items:center;">
          <select class="plat-select" data-idx="${idx}">
            ${['Shopee', 'Lazada', 'TikTok Shop', 'Other'].map((p) => `<option value="${p}" ${plat === p ? 'selected' : ''}>${p}</option>`).join('')}
          </select>
          <button class="btn btn-outline btn-sm map-btn" data-idx="${idx}" type="button">⚙ ${state.lang === 'th' ? 'ตั้งค่าคอลัมน์' : 'Map Columns'}</button>
          <button class="btn btn-outline btn-sm remove-btn" data-idx="${idx}" type="button">✕</button>
        </div>
      </div>
    `;
  }).join('');

  wrap.querySelectorAll('.plat-select').forEach((sel) => {
    sel.addEventListener('change', (e) => {
      const idx = Number(e.target.dataset.idx);
      state.datasets[idx].platform = e.target.value;
      recomputeAndRender();
    });
  });

  wrap.querySelectorAll('.map-btn').forEach((btn) => {
    btn.addEventListener('click', (e) => openMapperModal(Number(e.currentTarget.dataset.idx)));
  });

  wrap.querySelectorAll('.remove-btn').forEach((btn) => {
    btn.addEventListener('click', (e) => {
      const idx = Number(e.currentTarget.dataset.idx);
      state.datasets.splice(idx, 1);
      recomputeAndRender();
    });
  });
}

function renderAlerts() {
  const { totals } = state.reconciled;
  const limitEl = $('limitAlert');
  if (totals.truncated) {
    limitEl.innerHTML = `
      <span>⚠ ${state.lang === 'th'
        ? `เวอร์ชันฟรีแสดง <strong>${totals.freeLimit} ออเดอร์แรก</strong> จากทั้งหมด ${totals.totalUploadedOrders} ออเดอร์ — ปลดล็อก Pro ($15 ครั้งเดียว) เพื่อรวมทุกออเดอร์และ Export Excel เต็มรูปแบบ`
        : `Free tier processed first <strong>${totals.freeLimit}</strong> of ${totals.totalUploadedOrders} uploaded orders. Unlock Pro ($15 one-time) for unlimited orders.`
      }</span>
      <button class="btn btn-accent btn-sm" id="bannerProBtn" type="button">${state.lang === 'th' ? 'ปลดล็อก Pro' : 'Unlock Pro'}</button>
    `;
    limitEl.classList.remove('hidden');
    $('bannerProBtn').addEventListener('click', () => {
      $('licenseSection').scrollIntoView({ behavior: 'smooth' });
      $('licenseKeyInput').focus();
    });
  } else {
    limitEl.classList.add('hidden');
  }

  const excludedEl = $('excludedAlert');
  if (excludedEl) {
    if (totals.excludedOrderCount > 0) {
      excludedEl.textContent = state.lang === 'th'
        ? `🚫 คัดออเดอร์ที่ ยกเลิก / ยังไม่ชำระ / ไม่สำเร็จ ออกแล้ว ${totals.excludedOrderCount} ออเดอร์ (ไม่นำไปคำนวณรายได้ ภาษี และกำไร)`
        : `🚫 Excluded ${totals.excludedOrderCount} cancelled / unpaid / failed order(s) from revenue, VAT, fees, and profit.`;
      excludedEl.classList.remove('hidden');
    } else {
      excludedEl.classList.add('hidden');
    }
  }

  const diffEl = $('diffAlert');
  const absDiff = Math.abs(totals.discrepancy);
  if (absDiff < 0.05) {
    diffEl.className = 'alert alert-ok';
    diffEl.textContent = state.lang === 'th'
      ? `✓ กระทบยอดสำเร็จ ${totals.orderCount} ออเดอร์: ยอดขายเต็ม - ส่วนลด - ค่าธรรมเนียม - WHT 3% ตรงกับยอดโอนเข้าบัญชี 100%`
      : `✓ Reconciled ${totals.orderCount} orders: Gross - Discount - Fees - WHT matches Net Payout (0.00 diff).`;
  } else {
    diffEl.className = 'alert alert-warn';
    diffEl.textContent = state.lang === 'th'
      ? `⚠ พบส่วนต่างรวม ฿${fmt(totals.discrepancy)} ระหว่างสูตรคำนวณกับยอดโอนแพลตฟอร์ม (ดูคอลัมน์ Diff ในแท็บรายการออเดอร์)`
      : `⚠ Net discrepancy of ฿${fmt(totals.discrepancy)} detected between calculated fees and platform payout.`;
  }
  diffEl.classList.remove('hidden');
}

function renderKpis() {
  const { totals } = state.reconciled;
  const th = state.lang === 'th';
  const cards = [
    {
      label: th ? 'ยอดขายเต็ม / ฐานก่อน VAT' : 'Gross Sales / Pre-VAT Base',
      val: `฿${fmt(state.vatRegistered ? totals.salesExVat : totals.grossSales)}`,
      sub: state.vatRegistered
        ? `Gross ฿${fmt(totals.grossSales)} • VAT 7% ฿${fmt(totals.vatOutput)} • ${totals.orderCount} orders`
        : `${totals.orderCount} orders • ${totals.units} units`,
      cls: ''
    },
    {
      label: th ? 'รวมค่าธรรมเนียม + ส่วนลด' : 'Platform Fees & Discounts',
      val: `-฿${fmt((state.vatRegistered ? totals.feesExVat : totals.totalFees) + totals.sellerDiscount)}`,
      sub: state.vatRegistered
        ? `Fees Ex-VAT ฿${fmt(totals.feesExVat)} (Input VAT ฿${fmt(totals.inputVatOnFees)})`
        : `Com ฿${fmt(totals.commissionFee)} • Tx ฿${fmt(totals.transactionFee)} • Ship ฿${fmt(totals.shippingFee)}`,
      cls: 'expense'
    },
    {
      label: th ? WHT_LABEL_TH : WHT_LABEL_EN,
      val: `฿${fmt(totals.whtTax)}`,
      sub: th ? 'แสดงตามรายงานแพลตฟอร์ม (ไม่หักอัตโนมัติ)' : 'Per uploaded file only',
      cls: ''
    },
    {
      label: th ? 'ยอดเงินโอนสุทธิเข้าธนาคาร (Net Cash)' : 'Net Cash Payout',
      val: `฿${fmt(totals.netPayout)}`,
      sub: state.vatRegistered ? `Output VAT 7%: ฿${fmt(totals.vatOutput)}` : (th ? 'ยังไม่เปิดโหมด VAT 7%' : 'VAT 7% toggle off'),
      cls: 'positive'
    },
    {
      label: th ? 'กำไรจากการดำเนินงาน (Operating Profit)' : 'Operating Net Profit',
      val: `฿${fmt(totals.netProfit)}`,
      sub: totals.cogs > 0
        ? `COGS: ฿${fmt(totals.cogs)} • Margin: ${totals.marginPct.toFixed(1)}%`
        : (th ? `Margin: ${totals.marginPct.toFixed(1)}% (อัปโหลดต้นทุน SKU เพื่อหัก COGS)` : `Margin: ${totals.marginPct.toFixed(1)}%`),
      cls: 'positive'
    }
  ];

  $('kpiGrid').innerHTML = cards.map((c) => `
    <div class="kpi-card">
      <div class="kpi-label">${c.label}</div>
      <div class="kpi-val ${c.cls}">${c.val}</div>
      <div class="kpi-sub">${c.sub}</div>
    </div>
  `).join('');
}

function renderPlatformTable() {
  const { byPlatform, totals } = state.reconciled;
  const rowsHtml = byPlatform.map((p) => `
    <tr>
      <td><strong>${escapeHtml(p.platform)}</strong></td>
      <td class="num">${p.orderCount}</td>
      <td class="num">${fmt(p.grossSales)}</td>
      <td class="num">${fmt(p.sellerDiscount)}</td>
      <td class="num">${fmt(p.commissionFee)}</td>
      <td class="num">${fmt(p.transactionFee)}</td>
      <td class="num">${fmt(p.shippingFee + p.serviceFee)}</td>
      <td class="num">${fmt(p.whtTax)}</td>
      <td class="num"><strong>${fmt(p.netPayout)}</strong></td>
      <td class="num">${fmt(p.cogs)}</td>
      <td class="num"><strong>${fmt(p.netProfit)}</strong></td>
    </tr>
  `).join('');

  $('tab-platform').innerHTML = `
    <table>
      <thead>
        <tr>
          <th>Platform</th>
          <th class="num">Orders</th>
          <th class="num">Gross Sales</th>
          <th class="num">Seller Disc.</th>
          <th class="num">Commission</th>
          <th class="num">Tx Fee</th>
          <th class="num">Ship + Svc</th>
          <th class="num">WHT 3%</th>
          <th class="num">Net Payout</th>
          <th class="num">COGS</th>
          <th class="num">Net Profit</th>
        </tr>
      </thead>
      <tbody>
        ${rowsHtml}
        <tr class="total-row">
          <td>TOTAL</td>
          <td class="num">${totals.orderCount}</td>
          <td class="num">${fmt(totals.grossSales)}</td>
          <td class="num">${fmt(totals.sellerDiscount)}</td>
          <td class="num">${fmt(totals.commissionFee)}</td>
          <td class="num">${fmt(totals.transactionFee)}</td>
          <td class="num">${fmt(totals.shippingFee + totals.serviceFee)}</td>
          <td class="num">${fmt(totals.whtTax)}</td>
          <td class="num">${fmt(totals.netPayout)}</td>
          <td class="num">${fmt(totals.cogs)}</td>
          <td class="num">${fmt(totals.netProfit)}</td>
        </tr>
      </tbody>
    </table>
  `;
}

function renderSkuTable() {
  const { bySku } = state.reconciled;
  $('tab-sku').innerHTML = `
    <table>
      <thead>
        <tr>
          <th>SKU</th>
          <th>Product Name</th>
          <th class="num">Orders</th>
          <th class="num">Units</th>
          <th class="num">Gross Sales</th>
          <th class="num">Net Sales (Ex-VAT)</th>
          <th class="num">Fees (Ex-VAT)</th>
          <th class="num">Net Cash Payout</th>
          <th class="num">Unit Cost</th>
          <th class="num">COGS</th>
          <th class="num">Operating Profit</th>
          <th class="num">Margin %</th>
        </tr>
      </thead>
      <tbody>
        ${bySku.map((s) => `
          <tr>
            <td><strong>${escapeHtml(s.sku)}</strong></td>
            <td>${escapeHtml(s.productName)}</td>
            <td class="num">${s.orderCount}</td>
            <td class="num">${s.units}</td>
            <td class="num">${fmt(s.grossSales)}</td>
            <td class="num">${fmt(s.salesExVat)}</td>
            <td class="num">${fmt(s.feesExVat)}</td>
            <td class="num">${fmt(s.netPayout)}</td>
            <td class="num">${fmt(s.unitCost)}</td>
            <td class="num">${fmt(s.cogs)}</td>
            <td class="num"><strong>${fmt(s.netProfit)}</strong></td>
            <td class="num">${s.marginPct.toFixed(1)}%</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
  `;
}

function renderOrdersTable() {
  const platFilter = $('platformFilter').value;
  const query = $('searchOrderInput').value.trim().toLowerCase();

  const filtered = state.reconciled.orders.filter((o) => {
    if (platFilter !== 'ALL' && o.platform !== platFilter) return false;
    if (query) {
      const hay = `${o.orderId} ${o.sku} ${o.productName}`.toLowerCase();
      if (!hay.includes(query)) return false;
    }
    return true;
  });

  $('ordersTableWrap').innerHTML = `
    <table>
      <thead>
        <tr>
          <th>Order ID</th>
          <th>Platform</th>
          <th>Date</th>
          <th>SKU</th>
          <th class="num">Qty</th>
          <th class="num">Gross</th>
          <th class="num">Fees</th>
          <th class="num">WHT</th>
          <th class="num">Net Payout</th>
          <th class="num">Diff</th>
          <th class="num">Profit</th>
        </tr>
      </thead>
      <tbody>
        ${filtered.slice(0, 300).map((o) => `
          <tr>
            <td><strong>${escapeHtml(o.orderId)}</strong></td>
            <td>${escapeHtml(o.platform)}</td>
            <td>${escapeHtml(o.orderDate)}</td>
            <td>${escapeHtml(o.sku)}</td>
            <td class="num">${o.quantity}</td>
            <td class="num">${fmt(o.grossSales)}</td>
            <td class="num">${fmt(o.totalFees)}</td>
            <td class="num">${fmt(o.whtTax)}</td>
            <td class="num"><strong>${fmt(o.netPayout)}</strong></td>
            <td class="num" style="${Math.abs(o.discrepancy) >= 0.05 ? 'color:var(--danger);font-weight:700;' : ''}">${fmt(o.discrepancy)}</td>
            <td class="num">${fmt(o.netProfit)}</td>
          </tr>
        `).join('')}
      </tbody>
    </table>
  `;
}

function openMapperModal(idx) {
  state.editingDatasetIdx = idx;
  const ds = state.datasets[idx];
  const mapping = ds.mapping || ds.suggestedMapping || {};
  $('mapperTitle').textContent = `ตั้งค่าคอลัมน์: ${ds.fileName}`;

  $('mapperFields').innerHTML = CANONICAL_FIELDS.map((field) => `
    <div class="mapper-field">
      <label>${FIELD_LABELS[field] || field}</label>
      <select data-field="${field}">
        <option value="">-- ไม่เลือก / None --</option>
        ${ds.headers.map((h) => `<option value="${escapeHtml(h)}" ${mapping[field] === h ? 'selected' : ''}>${escapeHtml(h)}</option>`).join('')}
      </select>
    </div>
  `).join('');

  const previewCols = ds.headers.slice(0, 8);
  $('mapperPreview').innerHTML = `
    <table>
      <thead><tr>${previewCols.map((h) => `<th>${escapeHtml(h)}</th>`).join('')}</tr></thead>
      <tbody>
        ${ds.previewRows.map((r) => `<tr>${previewCols.map((h) => `<td>${escapeHtml(r[h] || '')}</td>`).join('')}</tr>`).join('')}
      </tbody>
    </table>
  `;

  $('mapperModal').classList.add('open');
}

function saveMapperModal() {
  if (state.editingDatasetIdx < 0) return;
  const ds = state.datasets[state.editingDatasetIdx];
  const newMap = {};
  $('mapperFields').querySelectorAll('select[data-field]').forEach((sel) => {
    newMap[sel.dataset.field] = sel.value;
  });
  ds.mapping = newMap;
  $('mapperModal').classList.remove('open');
  recomputeAndRender();
}

async function handleFilesUpload(fileList) {
  for (const file of fileList) {
    const lower = file.name.toLowerCase();
    const content = lower.endsWith('.xlsx') ? new Uint8Array(await file.arrayBuffer()) : await file.text();
    const parsed = parseTabularFile({ name: file.name, content });
    parsed.platform = parsed.detectedPlatform;
    parsed.mapping = { ...parsed.suggestedMapping };
    state.datasets.push(parsed);
  }
  recomputeAndRender();
}

async function handleSkuUpload(file) {
  if (!file) return;
  const lower = file.name.toLowerCase();
  const content = lower.endsWith('.xlsx') ? new Uint8Array(await file.arrayBuffer()) : await file.text();
  state.skuCosts = parseSkuCostMap(content, file.name);
  state.skuFileName = file.name;
  $('skuStatus').textContent = `✓ Loaded ${state.skuCosts.size} SKUs (${file.name})`;
  recomputeAndRender();
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function verifyLicenseKey() {
  const key = $('licenseKeyInput').value.trim();
  const msgEl = $('licenseMessage');
  if (!key) {
    msgEl.style.color = 'var(--danger)';
    msgEl.textContent = state.lang === 'th' ? 'กรุณากรอก License Key ก่อนกดยืนยัน' : 'Please enter your Gumroad License Key.';
    return;
  }

  $('verifyKeyBtn').disabled = true;
  msgEl.style.color = 'var(--muted)';
  msgEl.textContent = state.lang === 'th' ? 'กำลังตรวจสอบ License Key...' : 'Verifying license key...';

  try {
    const res = await fetch('/api/verify-license', {
      method: 'POST',
      headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ license_key: key })
    });
    const data = await res.json();
    if (data.valid) {
      state.isPro = true;
      state.licenseKey = key;
      localStorage.setItem('ecomtax_pro_unlocked', '1');
      localStorage.setItem('ecomtax_license_key', key);
      msgEl.style.color = 'var(--success)';
      msgEl.textContent = state.lang === 'th'
        ? '✓ ปลดล็อก EcomTax Local Pro สำเร็จ! ใช้งานไม่จำกัดออเดอร์และ Export Multi-Sheet Excel ได้ทันที'
        : '✓ EcomTax Local Pro unlocked! Unlimited orders and Multi-Sheet Excel export enabled.';
      applyLanguage();
      recomputeAndRender();
    } else {
      msgEl.style.color = 'var(--danger)';
      msgEl.textContent = data.message || 'License key invalid.';
    }
  } catch (err) {
    msgEl.style.color = 'var(--danger)';
    msgEl.textContent = `Verification error: ${err.message}`;
  } finally {
    $('verifyKeyBtn').disabled = false;
  }
}

// Bind Events
$('langToggle').addEventListener('click', () => {
  state.lang = state.lang === 'th' ? 'en' : 'th';
  applyLanguage();
  if (state.datasets.length > 0) recomputeAndRender();
});

$('openProModalBtn').addEventListener('click', () => {
  $('licenseSection').scrollIntoView({ behavior: 'smooth' });
  $('licenseKeyInput').focus();
});

$('loadSampleBtn').addEventListener('click', () => {
  const { files, skuCostsCsv } = getSampleDatasetFiles();
  state.datasets = files.map((f) => {
    const parsed = parseTabularFile(f);
    parsed.platform = parsed.detectedPlatform;
    parsed.mapping = { ...parsed.suggestedMapping };
    return parsed;
  });
  state.skuCosts = parseSkuCostMap(skuCostsCsv, 'sku-costs-sample.csv');
  $('skuStatus').textContent = `✓ Loaded ${state.skuCosts.size} sample SKUs`;
  recomputeAndRender();
});

$('chooseFilesBtn').addEventListener('click', () => $('fileInput').click());
$('dropzone').addEventListener('click', () => $('fileInput').click());
$('dropzone').addEventListener('dragover', (e) => {
  e.preventDefault();
  $('dropzone').classList.add('dragover');
});
$('dropzone').addEventListener('dragleave', () => $('dropzone').classList.remove('dragover'));
$('dropzone').addEventListener('drop', (e) => {
  e.preventDefault();
  $('dropzone').classList.remove('dragover');
  if (e.dataTransfer?.files?.length) handleFilesUpload(e.dataTransfer.files);
});
$('fileInput').addEventListener('change', (e) => {
  if (e.target.files?.length) handleFilesUpload(e.target.files);
  e.target.value = '';
});

$('skuFileBtn').addEventListener('click', () => $('skuInput').click());
$('skuInput').addEventListener('change', (e) => {
  if (e.target.files?.[0]) handleSkuUpload(e.target.files[0]);
  e.target.value = '';
});
$('sampleSkuBtn').addEventListener('click', () => {
  const { skuCostsCsv } = getSampleDatasetFiles();
  state.skuCosts = parseSkuCostMap(skuCostsCsv, 'sku-costs-sample.csv');
  $('skuStatus').textContent = `✓ Loaded ${state.skuCosts.size} sample SKUs`;
  recomputeAndRender();
});

$('vatToggle').addEventListener('change', (e) => {
  state.vatRegistered = e.target.checked;
  recomputeAndRender();
});

$('clearAllBtn').addEventListener('click', () => {
  state.datasets = [];
  state.reconciled = null;
  recomputeAndRender();
});

document.querySelectorAll('.tab-btn').forEach((btn) => {
  btn.addEventListener('click', () => {
    document.querySelectorAll('.tab-btn').forEach((b) => b.classList.remove('active'));
    btn.classList.add('active');
    const tab = btn.dataset.tab;
    ['platform', 'sku', 'orders'].forEach((t) => {
      $(`tab-${t}`).classList.toggle('hidden', t !== tab);
    });
  });
});

$('platformFilter').addEventListener('change', renderOrdersTable);
$('searchOrderInput').addEventListener('input', renderOrdersTable);

$('exportCsvBtn').addEventListener('click', () => {
  if (!state.reconciled) return;
  const csv = exportUtf8BomCsv(state.reconciled);
  downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), 'ecomtax-reconciled.csv');
});

$('exportXlsxBtn').addEventListener('click', () => {
  if (!state.reconciled) return;
  if (!state.isPro) {
    const msgEl = $('licenseMessage');
    msgEl.style.color = '#92400e';
    msgEl.textContent = state.lang === 'th'
      ? '🔒 Export Multi-Sheet .XLSX (4 ชีต FlowAccount/PEAK + กำไรต่อ SKU) และไม่จำกัดออเดอร์ อยู่ในเวอร์ชัน Pro ($15 ครั้งเดียว) — กรอก License Key ด้านล่างเพื่อปลดล็อก'
      : '🔒 Full Multi-Sheet .XLSX Export (FlowAccount/PEAK + SKU Profit) & Unlimited Orders are unlocked in Pro ($15 one-time). Enter your Gumroad License Key below.';
    $('licenseSection').scrollIntoView({ behavior: 'smooth' });
    $('licenseKeyInput').focus();
    return;
  }
  const bytes = exportMultiSheetXlsx(state.reconciled);
  downloadBlob(
    new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }),
    'ecomtax-flowaccount-peak.xlsx'
  );
});

$('closeMapperBtn').addEventListener('click', () => $('mapperModal').classList.remove('open'));
$('saveMapperBtn').addEventListener('click', saveMapperModal);
$('verifyKeyBtn').addEventListener('click', verifyLicenseKey);

function initPaymentOptions() {
  const cfg = window.PROMPTPAY_CONFIG || {
    priceThb: 490,
    qrImageUrl: '/promptpay-qr.png',
    bankAccountText: 'โอน PromptPay / ธนาคารไทย (฿490 จ่ายครั้งเดียวตลอดชีพ)',
    contactLabel: 'แจ้งสลิป / ขอรับ License Key',
    contactUrl: 'https://github.com/bugkerb/thai-ecom-reconciler/issues/new',
    instructions: 'โอนยอด ฿490 แล้วส่งสลิปเพื่อรับ License Key ปลดล็อกตลอดชีพ'
  };

  const tabPromptpay = $('payTabPromptpay');
  const tabGumroad = $('payTabGumroad');
  const panelPromptpay = $('payPanelPromptpay');
  const panelGumroad = $('payPanelGumroad');

  if (tabPromptpay && tabGumroad && panelPromptpay && panelGumroad) {
    tabPromptpay.textContent = `🇹🇭 โอน PromptPay / ธนาคารไทย (฿${cfg.priceThb} จ่ายครั้งเดียว)`;
    tabPromptpay.addEventListener('click', () => {
      tabPromptpay.classList.add('active');
      tabGumroad.classList.remove('active');
      panelPromptpay.classList.remove('hidden');
      panelGumroad.classList.add('hidden');
    });
    tabGumroad.addEventListener('click', () => {
      tabGumroad.classList.add('active');
      tabPromptpay.classList.remove('active');
      panelGumroad.classList.remove('hidden');
      panelPromptpay.classList.add('hidden');
    });
  }

  const titleEl = $('promptpayTitle');
  const instEl = $('promptpayInstructions');
  const contactEl = $('promptpayContactBtn');
  const qrImg = $('promptpayQrImg');
  const qrFallback = $('promptpayQrFallback');

  if (titleEl) titleEl.textContent = cfg.bankAccountText || `โอน PromptPay / ธนาคารไทย — ฿${cfg.priceThb}`;
  if (instEl) instEl.textContent = cfg.instructions || '';
  if (contactEl) {
    contactEl.textContent = cfg.contactLabel || 'แจ้งสลิป / ขอรับ License Key';
    contactEl.href = cfg.contactUrl || 'https://bugkerb.gumroad.com/l/thai-ecom-reconciler-pro';
  }
  if (qrImg) {
    qrImg.addEventListener('error', () => {
      qrImg.style.display = 'none';
      if (qrFallback) qrFallback.classList.remove('hidden');
    });
    if (IS_STANDALONE_PRO) {
      qrImg.style.display = 'none';
      if (qrFallback) qrFallback.classList.remove('hidden');
    } else {
      qrImg.src = cfg.qrImageUrl || '/promptpay-qr.png';
    }
  }
}

initPaymentOptions();
if (state.licenseKey) $('licenseKeyInput').value = state.licenseKey;
applyLanguage();
