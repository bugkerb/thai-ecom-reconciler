/**
 * EcomTax Local Core Engine — Shopee + Lazada + TikTok Shop Reconciler
 * 100% client-side deterministic parser, column mapper, WHT/fee/SKU reconciler & exporters.
 */

import { parseXlsxBuffer, buildXlsxBuffer } from './xlsx-codec.js';

export const FREE_ORDER_LIMIT = 50;

export const CANONICAL_FIELDS = [
  'orderId',
  'orderDate',
  'sku',
  'productName',
  'quantity',
  'grossSales',
  'sellerDiscount',
  'commissionFee',
  'transactionFee',
  'shippingFee',
  'serviceFee',
  'whtTax',
  'netPayout',
  'status'
];

export const HEADER_ALIASES = {
  orderId: [
    'หมายเลขคำสั่งซื้อ', 'เลขที่คำสั่งซื้อ', 'รหัสคำสั่งซื้อ', 'order id', 'order no',
    'order number', 'order/adjustment id', 'order_id', 'orderid', 'transaction id'
  ],
  orderDate: [
    'วันที่ทำการสั่งซื้อ', 'วันที่สั่งซื้อ', 'วันที่สร้างคำสั่งซื้อ', 'วันที่โอนเงิน', 'วันที่ชำระเงิน',
    'order creation date', 'order date', 'created time', 'create time', 'payout completed time',
    'order settled time', 'transaction date', 'date'
  ],
  sku: [
    'เลขอ้างอิง sku', 'รหัส sku', 'sku reference no.', 'sku reference no', 'seller sku',
    'sku id', 'sku', 'รหัสสินค้า'
  ],
  productName: [
    'ชื่อสินค้า', 'product name', 'item name', 'variation name', 'ชื่อตัวเลือกสินค้า'
  ],
  quantity: [
    'จำนวน', 'quantity', 'qty', 'item quantity', 'จำนวนสินค้า'
  ],
  grossSales: [
    'ราคาขายสุทธิ', 'ราคาสินค้า', 'ยอดรวมสินค้า', 'ยอดขาย', 'ยอดขายเต็ม', 'ยอดรวมคำสั่งซื้อ',
    'product subtotal', 'original price', 'gross sales', 'order amount',
    'subtotal before seller discounts', 'total product price', 'merchandise subtotal',
    'item price', 'gross revenue'
  ],
  sellerDiscount: [
    'ส่วนลดจากผู้ขาย', 'โค้ดส่วนลดจากร้านค้า', 'ส่วนลดร้านค้า', 'ส่วนลดผู้ขาย',
    'seller discount', 'seller voucher', 'seller absorbed voucher', 'voucher from seller',
    'seller rebate', 'seller funded discount'
  ],
  commissionFee: [
    'ค่าคอมมิชชั่น', 'ค่าธรรมเนียมการขาย', 'ค่าคอมมิชชัน', 'commission fee',
    'marketplace fee', 'platform commission', 'commission', 'lazada commission fee'
  ],
  transactionFee: [
    'ค่าธรรมเนียมการทำธุรกรรม', 'ค่าบริการธุรกรรม', 'ค่าธรรมเนียมชำระเงิน',
    'transaction fee', 'payment fee', 'payment processing fee'
  ],
  shippingFee: [
    'ค่าจัดส่งที่ผู้ขายออก', 'ค่าจัดส่งสุทธิ', 'ค่าส่งผู้ขาย', 'ค่าบริการโปรแกรมส่งฟรี',
    'shipping fee paid by seller', 'actual shipping fee', 'shipping fee', 'shipping charge',
    'free shipping max fee', 'shipping subsidy'
  ],
  serviceFee: [
    'ค่าบริการ', 'ค่าธรรมเนียมบริการ', 'ค่าธรรมเนียมแคมเปญ', 'ค่าคอมมิชชั่น affiliate',
    'service fee', 'campaign fee', 'affiliate commission', 'program fee', 'ams commission'
  ],
  whtTax: [
    'ภาษีหัก ณ ที่จ่าย', 'หัก ณ ที่จ่าย', 'ภาษี ณ ที่จ่าย 3%', 'wht', 'withholding tax',
    'wht 3%', 'tax withheld'
  ],
  netPayout: [
    'จำนวนเงินที่โอน', 'ยอดโอนสุทธิ', 'จำนวนเงินที่ได้รับ', 'ยอดเงินโอนเข้าบัญชี',
    'total released amount', 'settlement amount', 'net payout', 'payout amount',
    'net settlement', 'released amount', 'total settlement amount'
  ],
  status: [
    'สถานะการสั่งซื้อ', 'สถานะ', 'order status', 'status', 'settlement status'
  ]
};

export function normalizeHeader(h) {
  return String(h || '')
    .replace(/^\uFEFF/, '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

export function parseNumber(val) {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  let s = String(val ?? '').trim();
  if (!s || s === '-' || s === '--' || s.toLowerCase() === 'n/a') return 0;
  let neg = false;
  if (/^\(.*\)$/.test(s)) {
    neg = true;
    s = s.slice(1, -1);
  }
  s = s.replace(/[฿$,\s]/g, '').replace(/THB/gi, '');
  const n = parseFloat(s);
  if (!Number.isFinite(n)) return 0;
  return neg ? -Math.abs(n) : n;
}

export function round2(n) {
  return Math.round((Number(n || 0) + Number.EPSILON) * 100) / 100;
}

/**
 * RFC-4180 CSV parser supporting UTF-8 BOM, quoted multiline/commas, CRLF/LF.
 */
export function parseCsvText(csvText) {
  const text = String(csvText || '').replace(/^\uFEFF/, '');
  const rows = [];
  let row = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ',') {
        row.push(field);
        field = '';
      } else if (ch === '\r') {
        if (text[i + 1] === '\n') i++;
        row.push(field);
        if (row.some((c) => c.trim() !== '')) rows.push(row);
        row = [];
        field = '';
      } else if (ch === '\n') {
        row.push(field);
        if (row.some((c) => c.trim() !== '')) rows.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
  }
  row.push(field);
  if (row.some((c) => c.trim() !== '')) rows.push(row);
  return rows;
}

/**
 * Find the real header row (handles Shopee/Lazada/TikTok exports that have 1-6 title rows at top).
 */
export function detectHeaderRowIndex(rows) {
  const scanLimit = Math.min(rows.length, 15);
  let bestIdx = 0;
  let bestScore = -1;

  for (let r = 0; r < scanLimit; r++) {
    const row = rows[r];
    if (!row || row.length < 2) continue;
    let score = 0;
    for (const cell of row) {
      const norm = normalizeHeader(cell);
      if (!norm) continue;
      for (const aliases of Object.values(HEADER_ALIASES)) {
        if (aliases.some((a) => norm === a || norm.includes(a))) {
          score += 2;
          break;
        }
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestIdx = r;
    }
  }
  return bestIdx;
}

export function detectPlatform(headers, filename = '') {
  const joined = `${filename} ${headers.join(' ')}`.toLowerCase();
  if (joined.includes('shopee') || joined.includes('หมายเลขคำสั่งซื้อ') && joined.includes('จำนวนเงินที่โอน')) {
    return 'Shopee';
  }
  if (joined.includes('lazada') || joined.includes('order number') && joined.includes('seller sku')) {
    return 'Lazada';
  }
  if (joined.includes('tiktok') || joined.includes('order/adjustment id') || joined.includes('settlement amount')) {
    return 'TikTok Shop';
  }
  if (joined.includes('shopee')) return 'Shopee';
  if (joined.includes('lazada')) return 'Lazada';
  if (joined.includes('tiktok')) return 'TikTok Shop';
  return 'Other';
}

export function autoMapHeaders(headers) {
  const mapping = {};
  const normalized = headers.map((h) => normalizeHeader(h));

  for (const field of CANONICAL_FIELDS) {
    const aliases = HEADER_ALIASES[field];
    // 1. Exact match pass
    let foundIdx = normalized.findIndex((h) => aliases.includes(h));
    // 2. Partial match pass
    if (foundIdx === -1) {
      foundIdx = normalized.findIndex((h) => h && aliases.some((a) => h.includes(a) || (a.length >= 4 && a.includes(h))));
    }
    if (foundIdx !== -1) {
      mapping[field] = headers[foundIdx];
    } else {
      mapping[field] = '';
    }
  }
  return mapping;
}

/**
 * Parse raw CSV text or XLSX ArrayBuffer/Uint8Array into { headers, rows, headerRowIndex, detectedPlatform, suggestedMapping, previewRows }.
 */
export function parseTabularFile({ name = 'upload.csv', content }) {
  const lower = name.toLowerCase();
  let rawRows = [];
  if (lower.endsWith('.xlsx')) {
    const parsed = parseXlsxBuffer(content);
    const firstSheet = parsed.sheets.find((s) => s.rows.length > 0) || parsed.sheets[0];
    rawRows = firstSheet ? firstSheet.rows : [];
  } else {
    const text = typeof content === 'string' ? content : new TextDecoder('utf-8').decode(content);
    rawRows = parseCsvText(text);
  }

  if (rawRows.length === 0) {
    return {
      fileName: name,
      headers: [],
      dataRows: [],
      headerRowIndex: 0,
      detectedPlatform: detectPlatform([], name),
      suggestedMapping: autoMapHeaders([]),
      previewRows: []
    };
  }

  const headerIdx = detectHeaderRowIndex(rawRows);
  const headers = rawRows[headerIdx].map((h, i) => String(h || '').trim() || `Col_${i + 1}`);
  const dataRows = rawRows.slice(headerIdx + 1).map((r) => {
    const obj = {};
    headers.forEach((h, idx) => {
      obj[h] = r[idx] !== undefined ? String(r[idx]) : '';
    });
    return obj;
  });

  return {
    fileName: name,
    headers,
    dataRows,
    headerRowIndex: headerIdx,
    detectedPlatform: detectPlatform(headers, name),
    suggestedMapping: autoMapHeaders(headers),
    previewRows: dataRows.slice(0, 3)
  };
}

/**
 * Parse optional SKU unit cost CSV/XLSX ({ sku -> { unitCost, productName } }).
 */
export function parseSkuCostMap(content, fileName = 'sku-costs.csv') {
  const parsed = parseTabularFile({ name: fileName, content });
  const skuMap = new Map();
  if (!parsed.headers.length) return skuMap;

  const normHeaders = parsed.headers.map((h) => normalizeHeader(h));
  const skuColIdx = normHeaders.findIndex((h) => h.includes('sku') || h.includes('รหัส'));
  const costColIdx = normHeaders.findIndex((h) => h.includes('cost') || h.includes('ต้นทุน') || h.includes('cogs'));
  const nameColIdx = normHeaders.findIndex((h) => h.includes('name') || h.includes('ชื่อ'));

  const skuCol = parsed.headers[skuColIdx >= 0 ? skuColIdx : 0];
  const costCol = parsed.headers[costColIdx >= 0 ? costColIdx : Math.min(1, parsed.headers.length - 1)];
  const nameCol = nameColIdx >= 0 ? parsed.headers[nameColIdx] : '';

  for (const row of parsed.dataRows) {
    const sku = String(row[skuCol] || '').trim();
    if (!sku) continue;
    skuMap.set(sku.toUpperCase(), {
      sku,
      unitCost: Math.abs(parseNumber(row[costCol])),
      productName: nameCol ? String(row[nameCol] || '').trim() : ''
    });
  }
  return skuMap;
}

/**
 * Normalize & aggregate rows from one or more parsed files into reconciled orders + summaries.
 */
export function reconcileDatasets(datasets, options = {}) {
  const {
    isPro = false,
    freeLimit = FREE_ORDER_LIMIT,
    skuCosts = new Map(),
    vatRegistered = false,
    vatRate = 0.07
  } = options;

  const orderMap = new Map();
  let rawRowCount = 0;

  for (const ds of datasets) {
    const platform = ds.platform || ds.detectedPlatform || 'Other';
    const mapping = ds.mapping || ds.suggestedMapping || {};
    const rows = ds.dataRows || [];

    for (const row of rows) {
      rawRowCount++;
      const orderIdRaw = mapping.orderId ? String(row[mapping.orderId] || '').trim() : '';
      const orderId = orderIdRaw || `${platform}-ROW-${rawRowCount}`;
      const key = `${platform}::${orderId}`;

      const qtyVal = mapping.quantity ? parseNumber(row[mapping.quantity]) : 1;
      const qty = qtyVal > 0 ? qtyVal : 1;

      const gross = mapping.grossSales ? Math.abs(parseNumber(row[mapping.grossSales])) : 0;
      const sellerDiscount = mapping.sellerDiscount ? Math.abs(parseNumber(row[mapping.sellerDiscount])) : 0;
      const commissionFee = mapping.commissionFee ? Math.abs(parseNumber(row[mapping.commissionFee])) : 0;
      const transactionFee = mapping.transactionFee ? Math.abs(parseNumber(row[mapping.transactionFee])) : 0;
      const shippingFee = mapping.shippingFee ? Math.abs(parseNumber(row[mapping.shippingFee])) : 0;
      const serviceFee = mapping.serviceFee ? Math.abs(parseNumber(row[mapping.serviceFee])) : 0;
      const whtTax = mapping.whtTax ? Math.abs(parseNumber(row[mapping.whtTax])) : 0;
      const netPayout = mapping.netPayout ? parseNumber(row[mapping.netPayout]) : 0;

      const sku = mapping.sku ? String(row[mapping.sku] || '').trim() : '';
      const productName = mapping.productName ? String(row[mapping.productName] || '').trim() : '';
      const orderDate = mapping.orderDate ? String(row[mapping.orderDate] || '').trim() : '';
      const status = mapping.status ? String(row[mapping.status] || '').trim() : 'Completed';

      if (!orderMap.has(key)) {
        orderMap.set(key, {
          orderId,
          platform,
          orderDate,
          sku: sku || 'UNSPECIFIED',
          productName: productName || sku || '-',
          quantity: 0,
          grossSales: 0,
          sellerDiscount: 0,
          commissionFee: 0,
          transactionFee: 0,
          shippingFee: 0,
          serviceFee: 0,
          whtTax: 0,
          netPayout: 0,
          status
        });
      }

      const acc = orderMap.get(key);
      if (!acc.orderDate && orderDate) acc.orderDate = orderDate;
      if (acc.sku === 'UNSPECIFIED' && sku) acc.sku = sku;
      if ((acc.productName === '-' || !acc.productName) && productName) acc.productName = productName;

      acc.quantity += qty;
      acc.grossSales = round2(acc.grossSales + gross);
      acc.sellerDiscount = round2(acc.sellerDiscount + sellerDiscount);
      acc.commissionFee = round2(acc.commissionFee + commissionFee);
      acc.transactionFee = round2(acc.transactionFee + transactionFee);
      acc.shippingFee = round2(acc.shippingFee + shippingFee);
      acc.serviceFee = round2(acc.serviceFee + serviceFee);
      acc.whtTax = round2(acc.whtTax + whtTax);
      acc.netPayout = round2(acc.netPayout + netPayout);
    }
  }

  const allOrders = Array.from(orderMap.values()).map((o) => {
    const totalFees = round2(o.commissionFee + o.transactionFee + o.shippingFee + o.serviceFee);
    const revenueAfterDiscount = round2(o.grossSales - o.sellerDiscount);
    const expectedNet = round2(revenueAfterDiscount - totalFees - o.whtTax);
    const netPayout = o.netPayout !== 0 ? o.netPayout : expectedNet;
    const discrepancy = round2(netPayout - expectedNet);

    const costEntry = skuCosts.get(String(o.sku || '').toUpperCase());
    const unitCost = costEntry ? costEntry.unitCost : 0;
    const cogs = round2(unitCost * o.quantity);
    const netProfit = round2(netPayout - cogs);
    const vatOutput = vatRegistered ? round2(revenueAfterDiscount - revenueAfterDiscount / (1 + vatRate)) : 0;

    return {
      ...o,
      totalFees,
      revenueAfterDiscount,
      expectedNet,
      netPayout,
      discrepancy,
      unitCost,
      cogs,
      netProfit,
      vatOutput
    };
  });

  const totalOrderCount = allOrders.length;
  const truncated = !isPro && totalOrderCount > freeLimit;
  const processedOrders = truncated ? allOrders.slice(0, freeLimit) : allOrders;

  const platformBuckets = new Map();
  const skuBuckets = new Map();

  const totals = {
    orderCount: processedOrders.length,
    totalUploadedOrders: totalOrderCount,
    truncated,
    freeLimit,
    units: 0,
    grossSales: 0,
    sellerDiscount: 0,
    revenueAfterDiscount: 0,
    commissionFee: 0,
    transactionFee: 0,
    shippingFee: 0,
    serviceFee: 0,
    totalFees: 0,
    whtTax: 0,
    netPayout: 0,
    discrepancy: 0,
    cogs: 0,
    netProfit: 0,
    vatOutput: 0
  };

  for (const o of processedOrders) {
    totals.units += o.quantity;
    totals.grossSales = round2(totals.grossSales + o.grossSales);
    totals.sellerDiscount = round2(totals.sellerDiscount + o.sellerDiscount);
    totals.revenueAfterDiscount = round2(totals.revenueAfterDiscount + o.revenueAfterDiscount);
    totals.commissionFee = round2(totals.commissionFee + o.commissionFee);
    totals.transactionFee = round2(totals.transactionFee + o.transactionFee);
    totals.shippingFee = round2(totals.shippingFee + o.shippingFee);
    totals.serviceFee = round2(totals.serviceFee + o.serviceFee);
    totals.totalFees = round2(totals.totalFees + o.totalFees);
    totals.whtTax = round2(totals.whtTax + o.whtTax);
    totals.netPayout = round2(totals.netPayout + o.netPayout);
    totals.discrepancy = round2(totals.discrepancy + o.discrepancy);
    totals.cogs = round2(totals.cogs + o.cogs);
    totals.netProfit = round2(totals.netProfit + o.netProfit);
    totals.vatOutput = round2(totals.vatOutput + o.vatOutput);

    if (!platformBuckets.has(o.platform)) {
      platformBuckets.set(o.platform, {
        platform: o.platform,
        orderCount: 0,
        units: 0,
        grossSales: 0,
        sellerDiscount: 0,
        revenueAfterDiscount: 0,
        commissionFee: 0,
        transactionFee: 0,
        shippingFee: 0,
        serviceFee: 0,
        totalFees: 0,
        whtTax: 0,
        netPayout: 0,
        cogs: 0,
        netProfit: 0
      });
    }
    const pb = platformBuckets.get(o.platform);
    pb.orderCount += 1;
    pb.units += o.quantity;
    pb.grossSales = round2(pb.grossSales + o.grossSales);
    pb.sellerDiscount = round2(pb.sellerDiscount + o.sellerDiscount);
    pb.revenueAfterDiscount = round2(pb.revenueAfterDiscount + o.revenueAfterDiscount);
    pb.commissionFee = round2(pb.commissionFee + o.commissionFee);
    pb.transactionFee = round2(pb.transactionFee + o.transactionFee);
    pb.shippingFee = round2(pb.shippingFee + o.shippingFee);
    pb.serviceFee = round2(pb.serviceFee + o.serviceFee);
    pb.totalFees = round2(pb.totalFees + o.totalFees);
    pb.whtTax = round2(pb.whtTax + o.whtTax);
    pb.netPayout = round2(pb.netPayout + o.netPayout);
    pb.cogs = round2(pb.cogs + o.cogs);
    pb.netProfit = round2(pb.netProfit + o.netProfit);

    const skuKey = o.sku || 'UNSPECIFIED';
    if (!skuBuckets.has(skuKey)) {
      skuBuckets.set(skuKey, {
        sku: skuKey,
        productName: o.productName || skuKey,
        orderCount: 0,
        units: 0,
        grossSales: 0,
        totalFees: 0,
        whtTax: 0,
        netPayout: 0,
        unitCost: o.unitCost,
        cogs: 0,
        netProfit: 0,
        marginPct: 0
      });
    }
    const sb = skuBuckets.get(skuKey);
    sb.orderCount += 1;
    sb.units += o.quantity;
    sb.grossSales = round2(sb.grossSales + o.grossSales);
    sb.totalFees = round2(sb.totalFees + o.totalFees);
    sb.whtTax = round2(sb.whtTax + o.whtTax);
    sb.netPayout = round2(sb.netPayout + o.netPayout);
    sb.cogs = round2(sb.cogs + o.cogs);
    sb.netProfit = round2(sb.netProfit + o.netProfit);
    sb.marginPct = sb.netPayout > 0 ? round2((sb.netProfit / sb.netPayout) * 100) : 0;
  }

  return {
    orders: processedOrders,
    totals,
    byPlatform: Array.from(platformBuckets.values()),
    bySku: Array.from(skuBuckets.values()).sort((a, b) => b.netPayout - a.netPayout)
  };
}

// ============================================================================
// Exporters: UTF-8 BOM CSV (Thai Excel safe) + Multi-sheet XLSX
// ============================================================================

function csvCell(val) {
  const s = String(val ?? '');
  if (/[",\r\n]/.test(s)) {
    return `"${s.replace(/"/g, '""')}"`;
  }
  return s;
}

export function exportUtf8BomCsv(reconciled) {
  const headers = [
    'Order ID',
    'Platform',
    'Order Date',
    'SKU',
    'Product Name',
    'Qty',
    'Gross Sales (THB)',
    'Seller Discount (THB)',
    'Net Revenue Base (THB)',
    'Commission Fee (THB)',
    'Transaction Fee (THB)',
    'Shipping Fee (THB)',
    'Service Fee (THB)',
    'Total Platform Fees (THB)',
    'WHT 3% (THB)',
    'Net Bank Payout (THB)',
    'Diff (THB)',
    'COGS (THB)',
    'Net Profit (THB)',
    'Status'
  ];

  const lines = [headers.map(csvCell).join(',')];
  for (const o of reconciled.orders) {
    lines.push([
      o.orderId,
      o.platform,
      o.orderDate,
      o.sku,
      o.productName,
      o.quantity,
      o.grossSales.toFixed(2),
      o.sellerDiscount.toFixed(2),
      o.revenueAfterDiscount.toFixed(2),
      o.commissionFee.toFixed(2),
      o.transactionFee.toFixed(2),
      o.shippingFee.toFixed(2),
      o.serviceFee.toFixed(2),
      o.totalFees.toFixed(2),
      o.whtTax.toFixed(2),
      o.netPayout.toFixed(2),
      o.discrepancy.toFixed(2),
      o.cogs.toFixed(2),
      o.netProfit.toFixed(2),
      o.status
    ].map(csvCell).join(','));
  }

  return '\uFEFF' + lines.join('\r\n');
}

export function exportMultiSheetXlsx(reconciled) {
  const summaryRows = [
    [
      'แพลตฟอร์ม (Platform)',
      'จำนวนออเดอร์ (Orders)',
      'จำนวนชิ้น (Units)',
      'ยอดขายเต็ม (Gross Sales)',
      'ส่วนลดร้านค้า (Seller Discount)',
      'รายได้สุทธิฐานภาษี (Net Revenue Base)',
      'ค่าคอมมิชชั่น (Commission)',
      'ค่าธรรมเนียมธุรกรรม (Transaction Fee)',
      'ค่าจัดส่งผู้ขาย (Shipping Fee)',
      'ค่าบริการอื่น (Service Fee)',
      'รวมค่าธรรมเนียม (Total Fees)',
      'ภาษีหัก ณ ที่จ่าย (WHT 3%)',
      'ยอดโอนสุทธิเข้าธนาคาร (Net Payout)',
      'ต้นทุนสินค้า (COGS)',
      'กำไรสุทธิ (Net Profit)'
    ]
  ];

  for (const p of reconciled.byPlatform) {
    summaryRows.push([
      p.platform, p.orderCount, p.units, p.grossSales, p.sellerDiscount,
      p.revenueAfterDiscount, p.commissionFee, p.transactionFee, p.shippingFee,
      p.serviceFee, p.totalFees, p.whtTax, p.netPayout, p.cogs, p.netProfit
    ]);
  }
  const t = reconciled.totals;
  summaryRows.push([
    'TOTAL (รวมทุกแพลตฟอร์ม)', t.orderCount, t.units, t.grossSales, t.sellerDiscount,
    t.revenueAfterDiscount, t.commissionFee, t.transactionFee, t.shippingFee,
    t.serviceFee, t.totalFees, t.whtTax, t.netPayout, t.cogs, t.netProfit
  ]);

  const orderRows = [
    [
      'Order ID', 'Platform', 'Order Date', 'SKU', 'Product Name', 'Qty',
      'Gross Sales', 'Seller Discount', 'Net Revenue Base',
      'Commission Fee', 'Transaction Fee', 'Shipping Fee', 'Service Fee',
      'Total Fees', 'WHT 3%', 'Net Payout', 'Discrepancy', 'COGS', 'Net Profit', 'Status'
    ],
    ...reconciled.orders.map((o) => [
      o.orderId, o.platform, o.orderDate, o.sku, o.productName, o.quantity,
      o.grossSales, o.sellerDiscount, o.revenueAfterDiscount,
      o.commissionFee, o.transactionFee, o.shippingFee, o.serviceFee,
      o.totalFees, o.whtTax, o.netPayout, o.discrepancy, o.cogs, o.netProfit, o.status
    ])
  ];

  const skuRows = [
    ['SKU', 'Product Name', 'Orders', 'Units', 'Gross Sales', 'Total Fees', 'WHT 3%', 'Net Payout', 'Unit Cost', 'COGS', 'Net Profit', 'Margin (%)'],
    ...reconciled.bySku.map((s) => [
      s.sku, s.productName, s.orderCount, s.units, s.grossSales,
      s.totalFees, s.whtTax, s.netPayout, s.unitCost, s.cogs, s.netProfit, s.marginPct
    ])
  ];

  const flowAccountRows = [
    [
      'วันที่เอกสาร (Doc Date)',
      'เลขที่อ้างอิง (Order ID)',
      'ช่องทางขาย (Platform)',
      'รหัสสินค้า (SKU)',
      'รายละเอียด (Description)',
      'ยอดขายฐานภาษี (Taxable Sales)',
      'ภาษีขาย VAT 7% (Output VAT)',
      'ค่าธรรมเนียมแพลตฟอร์ม (Platform Expense)',
      'ภาษีหัก ณ ที่จ่าย 3% (WHT Receivable)',
      'ยอดรับเงินเข้าบัญชี (Net Cash Received)'
    ],
    ...reconciled.orders.map((o) => [
      o.orderDate,
      o.orderId,
      o.platform,
      o.sku,
      `ขายสินค้าออนไลน์ ${o.platform} - ${o.productName}`,
      o.revenueAfterDiscount,
      o.vatOutput,
      o.totalFees,
      o.whtTax,
      o.netPayout
    ])
  ];

  return buildXlsxBuffer([
    { name: 'Summary_Tax_TH', rows: summaryRows },
    { name: 'Orders_Reconciled', rows: orderRows },
    { name: 'SKU_Profit', rows: skuRows },
    { name: 'FlowAccount_PEAK_Import', rows: flowAccountRows }
  ]);
}

// ============================================================================
// Built-in 1-Click Realistic 3-Platform Sample Dataset (Shopee + Lazada + TikTok)
// ============================================================================

export function getSampleDatasetFiles() {
  const shopeeCsv = `\uFEFFหมายเลขคำสั่งซื้อ,วันที่ทำการสั่งซื้อ,เลขอ้างอิง SKU,ชื่อสินค้า,จำนวน,ราคาขายสุทธิ,โค้ดส่วนลดจากร้านค้า,ค่าคอมมิชชั่น,ค่าธรรมเนียมการทำธุรกรรม,ค่าจัดส่งที่ผู้ขายออก,ค่าบริการ,ภาษีหัก ณ ที่จ่าย,จำนวนเงินที่โอน,สถานะการสั่งซื้อ
261201SP88901,2026-12-01,SERUM-VITC-30,เซรั่มวิตามินซี 30ml,2,1180.00,50.00,79.10,36.27,0.00,45.20,3.73,965.70,สำเร็จ
261202SP88902,2026-12-02,SUN-SPF50-50,กันแดดเนื้อเจล SPF50+,1,450.00,0.00,31.50,14.45,22.00,18.00,1.49,362.56,สำเร็จ
261203SP88903,2026-12-03,CREAM-NIGHT-50,ไนท์ครีมฟื้นฟูผิว,1,790.00,40.00,52.50,24.08,0.00,30.00,2.48,640.94,สำเร็จ
261204SP88904,2026-12-04,SERUM-VITC-30,เซรั่มวิตามินซี 30ml,3,1770.00,100.00,116.90,53.61,0.00,66.80,5.51,1427.18,สำเร็จ
261205SP88905,2026-12-05,CLEANSER-100,เจลล้างหน้าสูตรอ่อนโยน,2,580.00,0.00,40.60,18.62,25.00,23.20,1.92,470.66,สำเร็จ
261206SP88906,2026-12-06,SUN-SPF50-50,กันแดดเนื้อเจล SPF50+,2,900.00,50.00,59.50,27.29,0.00,34.00,2.81,726.40,สำเร็จ`;

  const lazadaCsv = `Order Number,Create Time,Seller SKU,Product Name,Quantity,Item Price,Seller Voucher,Commission Fee,Payment Fee,Shipping Fee,Service Fee,Withholding Tax,Payout Amount,Order Status
LZ20261201001,2026-12-01,SERUM-VITC-30,เซรั่มวิตามินซี 30ml,1,590.00,20.00,39.90,18.30,15.00,17.10,1.71,477.99,Delivered
LZ20261202002,2026-12-02,CREAM-NIGHT-50,ไนท์ครีมฟื้นฟูผิว,2,1580.00,80.00,105.00,48.15,0.00,45.00,4.50,1297.35,Delivered
LZ20261203003,2026-12-03,CLEANSER-100,เจลล้างหน้าสูตรอ่อนโยน,1,290.00,0.00,20.30,9.31,20.00,8.70,0.87,230.82,Delivered
LZ20261204004,2026-12-04,SUN-SPF50-50,กันแดดเนื้อเจล SPF50+,2,900.00,30.00,60.90,27.93,0.00,26.10,2.61,752.46,Delivered
LZ20261205005,2026-12-05,SERUM-VITC-30,เซรั่มวิตามินซี 30ml,1,590.00,0.00,41.30,18.94,15.00,17.70,1.77,495.29,Delivered`;

  const tiktokCsv = `Order/adjustment ID,Order settled time,Seller SKU,Product Name,Quantity,Subtotal before seller discounts,Seller discount,Platform commission,Transaction fee,Actual shipping fee,Affiliate commission,WHT 3%,Settlement amount,Status
TT778899001,2026-12-01,SERUM-VITC-30,เซรั่มวิตามินซี 30ml,2,1180.00,60.00,67.20,35.95,0.00,112.00,3.36,901.49,Settled
TT778899002,2026-12-02,SUN-SPF50-50,กันแดดเนื้อเจล SPF50+,3,1350.00,50.00,78.00,41.73,0.00,130.00,3.90,1046.37,Settled
TT778899003,2026-12-03,CREAM-NIGHT-50,ไนท์ครีมฟื้นฟูผิว,1,790.00,0.00,47.40,25.36,24.00,79.00,2.37,611.87,Settled
TT778899004,2026-12-04,CLEANSER-100,เจลล้างหน้าสูตรอ่อนโยน,2,580.00,20.00,33.60,17.98,0.00,56.00,1.68,450.74,Settled
TT778899005,2026-12-05,SERUM-VITC-30,เซรั่มวิตามินซี 30ml,1,590.00,0.00,35.40,18.94,20.00,59.00,1.77,454.89,Settled`;

  const skuCostsCsv = `SKU,Product Name,Unit Cost
SERUM-VITC-30,เซรั่มวิตามินซี 30ml,185.00
SUN-SPF50-50,กันแดดเนื้อเจล SPF50+,135.00
CREAM-NIGHT-50,ไนท์ครีมฟื้นฟูผิว,240.00
CLEANSER-100,เจลล้างหน้าสูตรอ่อนโยน,88.00`;

  return {
    files: [
      { name: 'shopee-income-sample.csv', content: shopeeCsv },
      { name: 'lazada-payout-sample.csv', content: lazadaCsv },
      { name: 'tiktok-settlement-sample.csv', content: tiktokCsv }
    ],
    skuCostsCsv
  };
}
