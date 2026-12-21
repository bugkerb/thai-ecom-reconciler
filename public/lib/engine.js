/**
 * EcomTax Local Core Engine — Shopee + Lazada + TikTok Shop Reconciler
 * 100% client-side deterministic parser, column mapper, WHT/VAT/fee/SKU reconciler & exporters.
 */

import { parseXlsxBuffer, buildXlsxBuffer } from './xlsx-codec.js';

export const FREE_ORDER_LIMIT = 50;

export const ACCOUNTING_DISCLAIMER_TH =
  'ใช้สำหรับสรุปและกระทบยอดเบื้องต้น กรุณาตรวจสอบใบกำกับภาษีและ 50 ทวิ ร่วมกับนักบัญชีก่อนยื่น ภ.พ.30 / ภ.ง.ด.';

export const ACCOUNTING_DISCLAIMER_EN =
  'For preliminary reconciliation only. Verify tax invoices and 50 Tawi / PND.53 certificates with your accountant before filing VAT (P.P.30) or income tax.';

export const WHT_LABEL_TH = 'WHT (ตามรายงานแพลตฟอร์ม — ตรวจสอบ 50 ทวิ / ภ.ง.ด.53 กับนักบัญชี)';
export const WHT_LABEL_EN = 'WHT (Per Platform Report — Verify 50 Tawi / PND.53)';

export const EXCLUDED_STATUS_PATTERNS = [
  'ยกเลิก',
  'cancelled',
  'canceled',
  'unpaid',
  'ที่ต้องชำระ',
  'failed',
  'ไม่สำเร็จ'
];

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
  'status',
  'viewBy'
];

export const EXPENSE_FIELDS = [
  'sellerDiscount',
  'commissionFee',
  'transactionFee',
  'shippingFee',
  'serviceFee',
  'whtTax'
];

export const HEADER_ALIASES = {
  orderId: [
    'หมายเลขคำสั่งซื้อ', 'เลขที่คำสั่งซื้อ', 'รหัสคำสั่งซื้อ', 'order id', 'order no.', 'order no',
    'order number', 'order/adjustment id', 'order_id', 'orderid', 'transaction id'
  ],
  orderDate: [
    'วันที่ทำการสั่งซื้อ', 'วันที่สั่งซื้อ', 'วันที่สร้างคำสั่งซื้อ', 'วันที่โอนเงิน', 'วันที่ชำระเงิน',
    'order creation date', 'order date', 'order created date', 'order shipment date',
    'order delivery date', 'statement date', 'created time', 'create time',
    'payout completed time', 'order settled time', 'transaction date', 'date'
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
    'subtotal before seller discounts', 'subtotal before discounts', 'subtotal after seller discounts',
    'total product price', 'merchandise subtotal', 'item price', 'gross revenue',
    'total revenue', 'net sales'
  ],
  sellerDiscount: [
    'ส่วนลดจากผู้ขาย', 'โค้ดส่วนลดจากร้านค้า', 'ส่วนลดร้านค้า', 'ส่วนลดผู้ขาย',
    'seller discount', 'seller discounts', 'seller voucher', 'seller absorbed voucher',
    'voucher from seller', 'seller rebate', 'seller funded discount'
  ],
  commissionFee: [
    'ค่าคอมมิชชั่น', 'ค่าธรรมเนียมการขาย', 'ค่าคอมมิชชัน', 'commission fee',
    'tiktok shop commission fee', 'marketplace fee', 'platform commission',
    'commission', 'lazada commission fee'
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
    'จำนวนเงินที่โอน', 'รายรับทั้งหมด', 'ยอดโอนสุทธิ', 'จำนวนเงินที่ได้รับ', 'ยอดเงินโอนเข้าบัญชี',
    'total released amount', 'total settlement amount', 'total income', 'escrow amount',
    'settlement amount', 'net payout', 'payout amount', 'net settlement', 'released amount'
  ],
  status: [
    'สถานะการสั่งซื้อ', 'สถานะ', 'order status', 'order item status', 'status', 'settlement status'
  ],
  viewBy: [
    'ดูตาม', 'เรียงตาม', 'view by', 'row type', 'record type'
  ]
};

export function normalizeHeader(h) {
  return String(h || '')
    .replace(/^\uFEFF/, '')
    .trim()
    .toLowerCase()
    .replace(/\s+/g, ' ');
}

export function isExcludedStatus(status) {
  const s = String(status || '').trim().toLowerCase();
  if (!s) return false;
  return EXCLUDED_STATUS_PATTERNS.some((pat) => s.includes(pat));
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

function scoreHeaderRow(row) {
  if (!row || row.length < 2) return -1;
  let score = 0;
  for (const cell of row) {
    const norm = normalizeHeader(cell);
    if (!norm) continue;
    let matched = false;
    for (const aliases of Object.values(HEADER_ALIASES)) {
      if (aliases.some((a) => norm === a || norm.includes(a))) {
        score += 2;
        matched = true;
        break;
      }
    }
    if (!matched && ['fee name', 'transaction type', 'fee type', 'amount', 'amount (include tax)'].includes(norm)) {
      score += 2;
    }
  }
  return score;
}

/**
 * Find the real header row (handles Shopee/Lazada/TikTok exports with metadata rows above headers).
 */
export function detectHeaderRowIndex(rows) {
  const scanLimit = Math.min(rows.length, 20);
  let bestIdx = 0;
  let bestScore = -1;

  for (let r = 0; r < scanLimit; r++) {
    const score = scoreHeaderRow(rows[r]);
    if (score > bestScore) {
      bestScore = score;
      bestIdx = r;
    }
  }
  return bestIdx;
}

function selectBestXlsxSheet(sheets) {
  const nonEmpty = sheets.filter((s) => s.rows && s.rows.length > 0);
  if (nonEmpty.length === 0) return sheets[0] || { name: 'Sheet1', rows: [] };
  if (nonEmpty.length === 1) return nonEmpty[0];

  let best = nonEmpty[0];
  let bestTotal = -Infinity;

  for (const sheet of nonEmpty) {
    const hIdx = detectHeaderRowIndex(sheet.rows);
    const headerScore = scoreHeaderRow(sheet.rows[hIdx]);
    const nameLower = String(sheet.name || '').toLowerCase();
    let nameBonus = 0;
    if (/(income|order|detail|transaction|settlement|statement|รายการ|คำสั่งซื้อ)/.test(nameLower)) {
      nameBonus += 6;
    }
    if (/^(summary|overview|readme|guide|สรุป)$/.test(nameLower.trim())) {
      nameBonus -= 4;
    }
    const rowBonus = Math.min(sheet.rows.length, 25) * 0.2;
    const total = headerScore + nameBonus + rowBonus;
    if (total > bestTotal) {
      bestTotal = total;
      best = sheet;
    }
  }
  return best;
}

export function detectPlatform(headers, filename = '') {
  const joined = `${filename} ${headers.join(' ')}`.toLowerCase();
  if (
    joined.includes('shopee') ||
    (joined.includes('หมายเลขคำสั่งซื้อ') && (joined.includes('จำนวนเงินที่โอน') || joined.includes('รายรับทั้งหมด'))) ||
    joined.includes('เรียงตาม')
  ) {
    return 'Shopee';
  }
  if (joined.includes('lazada') || (joined.includes('order number') && joined.includes('seller sku')) || (joined.includes('fee name') && joined.includes('order no'))) {
    return 'Lazada';
  }
  if (
    joined.includes('tiktok') ||
    joined.includes('order/adjustment id') ||
    joined.includes('total settlement amount') ||
    joined.includes('settlement amount') ||
    joined.includes('statement id')
  ) {
    return 'TikTok Shop';
  }
  return 'Other';
}

export function autoMapHeaders(headers) {
  const mapping = {};
  const normalized = headers.map((h) => normalizeHeader(h));
  const usedCols = new Set();

  // Pass 1: exact alias matches across all fields first
  for (const field of CANONICAL_FIELDS) {
    const aliases = HEADER_ALIASES[field];
    const foundIdx = normalized.findIndex((h, idx) => !usedCols.has(idx) && aliases.includes(h));
    if (foundIdx !== -1) {
      mapping[field] = headers[foundIdx];
      usedCols.add(foundIdx);
    } else {
      mapping[field] = '';
    }
  }

  // Pass 2: header-contains-alias partial matches for any unmapped fields
  for (const field of CANONICAL_FIELDS) {
    if (mapping[field]) continue;
    const aliases = HEADER_ALIASES[field];
    const foundIdx = normalized.findIndex((h, idx) => !usedCols.has(idx) && h && aliases.some((a) => h.includes(a)));
    if (foundIdx !== -1) {
      mapping[field] = headers[foundIdx];
      usedCols.add(foundIdx);
    }
  }

  return mapping;
}

function classifyVerticalFeeName(feeNameRaw) {
  const f = normalizeHeader(feeNameRaw);
  if (!f) return 'serviceFee';
  if (/(withholding|wht|tax withheld|ภาษีหัก ณ ที่จ่าย|หัก ณ ที่จ่าย)/.test(f)) return 'whtTax';
  if (/(item price credit|reversal item price|item price|product price|order amount|merchandise|gross sales|sales revenue|ราคาสินค้า|ยอดขาย)/.test(f)) return 'grossSales';
  if (/(promotional charges flexi|flexi-combo|flexi combo|seller voucher|seller discount|voucher|rebate|ส่วนลดผู้ขาย|ส่วนลดร้านค้า)/.test(f)) return 'sellerDiscount';
  if (/(commission|marketplace fee|ค่าคอมมิชชั|ค่าธรรมเนียมการขาย)/.test(f)) return 'commissionFee';
  if (/(payment fee|transaction fee|payment processing|ค่าธรรมเนียมการทำธุรกรรม|ค่าบริการธุรกรรม)/.test(f)) return 'transactionFee';
  if (/(free shipping max fee|shipping fee paid by seller|shipping fee credit|shipping|ค่าจัดส่ง|ค่าส่ง)/.test(f)) return 'shippingFee';
  if (/(sponsored discovery|lazada programs)/.test(f)) return 'serviceFee';
  if (/(payout|settlement|released amount|ยอดโอน)/.test(f)) return 'netPayout';
  return 'serviceFee';
}

function tryPivotVerticalLedger(headers, dataRows, fileName) {
  const norm = headers.map((h) => normalizeHeader(h));
  // Prefer granular `Fee Name` / `Fee Type` over broad `Transaction Type` (real Lazada CSV puts Transaction Type before Fee Name!)
  let feeNameIdx = norm.findIndex((h) =>
    ['fee name', 'fee type', 'charge type', 'รายการค่าธรรมเนียม', 'ประเภทค่าธรรมเนียม'].includes(h) ||
    h.includes('fee name')
  );
  if (feeNameIdx === -1) {
    feeNameIdx = norm.findIndex((h) => h === 'transaction type' || h.includes('transaction type'));
  }
  const amountIdx = norm.findIndex((h) =>
    ['amount', 'amount (include tax)', 'amount(include tax)', 'total amount', 'จำนวนเงิน', 'ยอดเงิน'].includes(h) ||
    /^amount\b/.test(h)
  );
  const whtColIdx = norm.findIndex((h) =>
    ['wht amount', 'withholding tax', 'wht', 'ภาษีหัก ณ ที่จ่าย'].includes(h) ||
    h.includes('wht amount')
  );
  const whtIncludedColIdx = norm.findIndex((h) => h.includes('wht included'));
  const vatColIdx = norm.findIndex((h) => h.includes('vat in amount'));

  // Only trigger if Fee Name + single Amount column exist and horizontal gross/commission columns are absent
  const autoMap = autoMapHeaders(headers);
  if (feeNameIdx === -1 || amountIdx === -1 || (autoMap.grossSales && autoMap.commissionFee)) {
    return null;
  }

  const feeNameCol = headers[feeNameIdx];
  const amountCol = headers[amountIdx];
  const whtCol = whtColIdx !== -1 ? headers[whtColIdx] : '';
  const whtIncludedCol = whtIncludedColIdx !== -1 ? headers[whtIncludedColIdx] : '';
  const vatCol = vatColIdx !== -1 ? headers[vatColIdx] : '';
  const orderCol = autoMap.orderId || headers[0];
  const dateCol = autoMap.orderDate || '';
  const skuCol = autoMap.sku || '';
  const productCol = autoMap.productName || '';
  const qtyCol = autoMap.quantity || '';
  const statusCol = autoMap.status || '';

  const orderMap = new Map();
  let fallbackCounter = 0;

  for (const row of dataRows) {
    const orderId = String(row[orderCol] || '').trim() || `LEDGER-${++fallbackCounter}`;
    const feeName = String(row[feeNameCol] || '').trim();
    const amt = parseNumber(row[amountCol]);
    const separateWht = whtCol ? parseNumber(row[whtCol]) : 0;
    const whtIncludedRaw = whtIncludedCol ? String(row[whtIncludedCol] || '').trim().toLowerCase() : '';
    const whtNotIncluded = whtIncludedRaw === 'no' || whtIncludedRaw === 'false' || whtIncludedRaw === '0';
    const vatInAmt = vatCol ? parseNumber(row[vatCol]) : 0;
    const status = statusCol ? String(row[statusCol] || '').trim() : 'Completed';
    const orderDate = dateCol ? String(row[dateCol] || '').trim() : '';
    const sku = skuCol ? String(row[skuCol] || '').trim() : '';
    const productName = productCol ? String(row[productCol] || '').trim() : '';
    const qty = qtyCol ? parseNumber(row[qtyCol]) : 0;

    if (!orderMap.has(orderId)) {
      orderMap.set(orderId, {
        'Order No.': orderId,
        'Order Date': orderDate,
        'Seller SKU': sku,
        'Product Name': productName,
        'Quantity': 0,
        'Gross Sales': 0,
        'Seller Discount': 0,
        'Commission Fee': 0,
        'Transaction Fee': 0,
        'Shipping Fee': 0,
        'Service Fee': 0,
        'WHT': 0,
        'Net Payout': 0,
        'Status': status,
        _signedSum: 0,
        _vatInAmountSum: 0,
        _hasExplicitPayout: false
      });
    }

    const rec = orderMap.get(orderId);
    if (!rec['Order Date'] && orderDate) rec['Order Date'] = orderDate;
    if (!rec['Seller SKU'] && sku) rec['Seller SKU'] = sku;
    if (!rec['Product Name'] && productName) rec['Product Name'] = productName;
    if (status && isExcludedStatus(status)) rec['Status'] = status;
    if (qty > 0 && rec['Quantity'] === 0) rec['Quantity'] = qty;
    if (vatInAmt !== 0) rec._vatInAmountSum = round2(rec._vatInAmountSum + vatInAmt);

    if (separateWht !== 0) {
      // Accumulate explicit WHT Amount column (normalize negative-is-deduction sign)
      rec['WHT'] = round2(rec['WHT'] - Math.abs(separateWht));
      if (whtNotIncluded) {
        rec._signedSum = round2(rec._signedSum - Math.abs(separateWht));
      }
    }

    const bucket = classifyVerticalFeeName(feeName);
    if (bucket === 'grossSales') {
      rec['Gross Sales'] = round2(rec['Gross Sales'] + amt);
      rec._signedSum = round2(rec._signedSum + amt);
    } else if (bucket === 'netPayout') {
      rec['Net Payout'] = round2(rec['Net Payout'] + amt);
      rec._hasExplicitPayout = true;
    } else {
      const colKey = {
        sellerDiscount: 'Seller Discount',
        commissionFee: 'Commission Fee',
        transactionFee: 'Transaction Fee',
        shippingFee: 'Shipping Fee',
        serviceFee: 'Service Fee',
        whtTax: 'WHT'
      }[bucket];
      rec[colKey] = round2(rec[colKey] + amt);
      rec._signedSum = round2(rec._signedSum + amt);
    }
  }

  const wideHeaders = [
    'Order No.', 'Order Date', 'Seller SKU', 'Product Name', 'Quantity',
    'Gross Sales', 'Seller Discount', 'Commission Fee', 'Transaction Fee',
    'Shipping Fee', 'Service Fee', 'WHT', 'Net Payout', 'Status'
  ];

  const wideRows = Array.from(orderMap.values()).map((r) => {
    const out = {};
    for (const h of wideHeaders) {
      if (h === 'Net Payout') {
        out[h] = String(r._hasExplicitPayout ? r['Net Payout'] : r._signedSum);
      } else if (h === 'Quantity') {
        out[h] = String(r['Quantity'] > 0 ? r['Quantity'] : 1);
      } else {
        out[h] = String(r[h] ?? '');
      }
    }
    return out;
  });

  const detectedPlatform = detectPlatform(headers, fileName);
  return {
    fileName,
    headers: wideHeaders,
    dataRows: wideRows,
    headerRowIndex: 0,
    selectedSheetName: null,
    isVerticalLedger: true,
    detectedPlatform: detectedPlatform === 'Other' ? 'Lazada' : detectedPlatform,
    suggestedMapping: autoMapHeaders(wideHeaders),
    previewRows: wideRows.slice(0, 3)
  };
}

/**
 * Parse raw CSV text or XLSX ArrayBuffer/Uint8Array into structured tabular data.
 */
export function parseTabularFile({ name = 'upload.csv', content }) {
  const lower = name.toLowerCase();
  let rawRows = [];
  let selectedSheetName = null;
  let sheetNames = [];

  if (lower.endsWith('.xlsx')) {
    const parsed = parseXlsxBuffer(content);
    sheetNames = parsed.sheets.map((s) => s.name);
    const chosen = selectBestXlsxSheet(parsed.sheets);
    selectedSheetName = chosen ? chosen.name : null;
    rawRows = chosen ? chosen.rows : [];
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
      selectedSheetName,
      sheetNames,
      isVerticalLedger: false,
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

  const pivoted = tryPivotVerticalLedger(headers, dataRows, name);
  if (pivoted) {
    pivoted.selectedSheetName = selectedSheetName;
    pivoted.sheetNames = sheetNames;
    return pivoted;
  }

  return {
    fileName: name,
    headers,
    dataRows,
    headerRowIndex: headerIdx,
    selectedSheetName,
    sheetNames,
    isVerticalLedger: false,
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
      unitCost: Math.max(0, parseNumber(row[costCol])),
      productName: nameCol ? String(row[nameCol] || '').trim() : ''
    });
  }
  return skuMap;
}

/**
 * Determine whether each expense column in a dataset uses negative-is-expense convention
 * (e.g. -39.90 commission fee, +39.90 fee refund) so signs normalize consistently.
 */
function detectExpenseSignMultipliers(rows, mapping) {
  const mult = {};
  for (const field of EXPENSE_FIELDS) {
    const col = mapping[field];
    if (!col) {
      mult[field] = 1;
      continue;
    }
    let sum = 0;
    let negCount = 0;
    let posCount = 0;
    for (const r of rows) {
      const v = parseNumber(r[col]);
      if (v === 0) continue;
      sum += v;
      if (v < 0) negCount++;
      else posCount++;
    }
    // Negative-is-expense convention when sum < 0 or equal-opposite pair starting negative
    if (sum < 0 || (sum === 0 && negCount > 0 && negCount >= posCount)) {
      mult[field] = -1;
    } else {
      mult[field] = 1;
    }
  }
  return mult;
}

function allSameNonZero(values) {
  const nonZero = values.filter((v) => v !== 0);
  if (nonZero.length < 2) return false;
  return nonZero.every((v) => Math.abs(v - nonZero[0]) < 0.005);
}

function aggregateOrderRows(rowsForOrder) {
  const first = rowsForOrder[0];
  if (rowsForOrder.length === 1) {
    return {
      ...first,
      items: [{
        sku: first.sku || 'UNSPECIFIED',
        productName: first.productName || first.sku || '-',
        quantity: first.quantity,
        grossSales: first.grossSales
      }]
    };
  }

  // Real Shopee My Income multi-level export: contains BOTH Order-level row(s) and SKU-level row(s) under `View By` / `เรียงตาม` / `ดูตาม`
  const isOrderLevelRow = (r) => /^(order|คำสั่งซื้อ)$/.test(normalizeHeader(r.viewBy));
  const isSkuLevelRow = (r) => /^(sku|item|สินค้า)$/.test(normalizeHeader(r.viewBy));
  const orderLevelRows = rowsForOrder.filter(isOrderLevelRow);
  const skuLevelRows = rowsForOrder.filter(isSkuLevelRow);

  if (orderLevelRows.length > 0 && skuLevelRows.length > 0) {
    const base = orderLevelRows[0];
    const itemsMap = new Map();
    let totalQty = 0;

    for (const r of skuLevelRows) {
      totalQty += r.quantity;
      const itemSku = r.sku || 'UNSPECIFIED';
      if (!itemsMap.has(itemSku)) {
        itemsMap.set(itemSku, {
          sku: itemSku,
          productName: r.productName || itemSku,
          quantity: 0,
          grossSales: 0
        });
      }
      const it = itemsMap.get(itemSku);
      it.quantity += r.quantity;
      it.grossSales = round2(it.grossSales + r.grossSales);
    }

    const items = Array.from(itemsMap.values());
    const skus = items.map((i) => i.sku).filter((s) => s !== 'UNSPECIFIED');
    const displaySku = skus.length > 1 ? skus.join(', ') : (skus[0] || base.sku || 'UNSPECIFIED');
    const displayName = items.length > 1
      ? items.map((i) => i.productName).filter(Boolean).join(', ')
      : (items[0]?.productName || base.productName || '-');

    const sumOrderField = (field) => round2(orderLevelRows.reduce((s, r) => s + (r[field] || 0), 0));
    const hasNetPayout = orderLevelRows.some((r) => r.hasNetPayout);

    return {
      orderId: base.orderId,
      platform: base.platform,
      orderDate: base.orderDate || rowsForOrder.find((r) => r.orderDate)?.orderDate || '',
      sku: displaySku,
      productName: displayName,
      quantity: totalQty > 0 ? totalQty : sumOrderField('quantity'),
      grossSales: sumOrderField('grossSales'),
      sellerDiscount: sumOrderField('sellerDiscount'),
      commissionFee: sumOrderField('commissionFee'),
      transactionFee: sumOrderField('transactionFee'),
      shippingFee: sumOrderField('shippingFee'),
      serviceFee: sumOrderField('serviceFee'),
      whtTax: sumOrderField('whtTax'),
      netPayout: sumOrderField('netPayout'),
      hasNetPayout,
      status: base.status,
      items
    };
  }

  // Detect Shopee multi-item order deduplication: multiple lines share same Order ID with repeated identical non-zero netPayout
  const netValues = rowsForOrder.map((r) => r.netPayout);
  const isRepeatedOrderLevel = allSameNonZero(netValues);

  const itemsMap = new Map();
  let quantity = 0;
  let grossSales = 0;
  let sellerDiscount = 0;
  let commissionFee = 0;
  let transactionFee = 0;
  let shippingFee = 0;
  let serviceFee = 0;
  let whtTax = 0;
  let netPayout = 0;
  let hasNetPayout = false;

  for (const r of rowsForOrder) {
    quantity += r.quantity;
    grossSales = round2(grossSales + r.grossSales);
    if (r.hasNetPayout) hasNetPayout = true;

    const itemSku = r.sku || 'UNSPECIFIED';
    if (!itemsMap.has(itemSku)) {
      itemsMap.set(itemSku, {
        sku: itemSku,
        productName: r.productName || itemSku,
        quantity: 0,
        grossSales: 0
      });
    }
    const it = itemsMap.get(itemSku);
    it.quantity += r.quantity;
    it.grossSales = round2(it.grossSales + r.grossSales);
  }

  const pickOrderField = (field) => {
    const vals = rowsForOrder.map((r) => r[field]);
    if (isRepeatedOrderLevel && allSameNonZero(vals)) {
      return round2(vals.find((v) => v !== 0) || 0);
    }
    return round2(vals.reduce((a, b) => a + b, 0));
  };

  if (isRepeatedOrderLevel) {
    sellerDiscount = pickOrderField('sellerDiscount');
    commissionFee = pickOrderField('commissionFee');
    transactionFee = pickOrderField('transactionFee');
    shippingFee = pickOrderField('shippingFee');
    serviceFee = pickOrderField('serviceFee');
    whtTax = pickOrderField('whtTax');
    netPayout = pickOrderField('netPayout');
  } else {
    for (const r of rowsForOrder) {
      sellerDiscount = round2(sellerDiscount + r.sellerDiscount);
      commissionFee = round2(commissionFee + r.commissionFee);
      transactionFee = round2(transactionFee + r.transactionFee);
      shippingFee = round2(shippingFee + r.shippingFee);
      serviceFee = round2(serviceFee + r.serviceFee);
      whtTax = round2(whtTax + r.whtTax);
      netPayout = round2(netPayout + r.netPayout);
    }
  }

  const items = Array.from(itemsMap.values());
  const skus = items.map((i) => i.sku).filter((s) => s !== 'UNSPECIFIED');
  const displaySku = skus.length > 1 ? skus.join(', ') : (skus[0] || 'UNSPECIFIED');
  const displayName = items.length > 1
    ? items.map((i) => i.productName).filter(Boolean).join(', ')
    : (items[0]?.productName || '-');

  return {
    orderId: first.orderId,
    platform: first.platform,
    orderDate: rowsForOrder.find((r) => r.orderDate)?.orderDate || '',
    sku: displaySku,
    productName: displayName,
    quantity,
    grossSales,
    sellerDiscount,
    commissionFee,
    transactionFee,
    shippingFee,
    serviceFee,
    whtTax,
    netPayout,
    hasNetPayout,
    status: first.status,
    items
  };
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

  const orderRowsMap = new Map();
  const excludedMap = new Map();
  let rawRowCount = 0;

  for (const ds of datasets) {
    const platform = ds.platform || ds.detectedPlatform || 'Other';
    const mapping = ds.mapping || ds.suggestedMapping || {};
    const rows = ds.dataRows || [];
    const expMult = detectExpenseSignMultipliers(rows, mapping);

    for (const row of rows) {
      rawRowCount++;
      const orderIdRaw = mapping.orderId ? String(row[mapping.orderId] || '').trim() : '';
      const orderId = orderIdRaw || `${platform}-ROW-${rawRowCount}`;
      const key = `${platform}::${orderId}`;
      const status = mapping.status ? String(row[mapping.status] || '').trim() : 'Completed';

      const qtyVal = mapping.quantity ? parseNumber(row[mapping.quantity]) : 1;
      const qty = qtyVal !== 0 ? qtyVal : 1;
      const gross = mapping.grossSales ? parseNumber(row[mapping.grossSales]) : 0;

      const netRawStr = mapping.netPayout ? String(row[mapping.netPayout] ?? '').trim() : '';
      const hasNetPayout = Boolean(mapping.netPayout && netRawStr !== '');
      const netPayout = hasNetPayout ? parseNumber(netRawStr) : 0;

      if (isExcludedStatus(status)) {
        if (!excludedMap.has(key)) {
          excludedMap.set(key, {
            orderId,
            platform,
            orderDate: mapping.orderDate ? String(row[mapping.orderDate] || '').trim() : '',
            sku: mapping.sku ? String(row[mapping.sku] || '').trim() : '',
            status,
            grossSales: round2(gross),
            netPayout: round2(netPayout)
          });
        }
        continue;
      }

      const sellerDiscount = mapping.sellerDiscount ? round2(parseNumber(row[mapping.sellerDiscount]) * expMult.sellerDiscount) : 0;
      const commissionFee = mapping.commissionFee ? round2(parseNumber(row[mapping.commissionFee]) * expMult.commissionFee) : 0;
      const transactionFee = mapping.transactionFee ? round2(parseNumber(row[mapping.transactionFee]) * expMult.transactionFee) : 0;
      const shippingFee = mapping.shippingFee ? round2(parseNumber(row[mapping.shippingFee]) * expMult.shippingFee) : 0;
      const serviceFee = mapping.serviceFee ? round2(parseNumber(row[mapping.serviceFee]) * expMult.serviceFee) : 0;
      const whtTax = mapping.whtTax ? round2(parseNumber(row[mapping.whtTax]) * expMult.whtTax) : 0;

      const sku = mapping.sku ? String(row[mapping.sku] || '').trim() : '';
      const productName = mapping.productName ? String(row[mapping.productName] || '').trim() : '';
      const orderDate = mapping.orderDate ? String(row[mapping.orderDate] || '').trim() : '';
      const viewBy = mapping.viewBy ? String(row[mapping.viewBy] || '').trim() : '';

      if (!orderRowsMap.has(key)) orderRowsMap.set(key, []);
      orderRowsMap.get(key).push({
        orderId,
        platform,
        orderDate,
        sku: sku || 'UNSPECIFIED',
        productName: productName || sku || '-',
        quantity: qty,
        grossSales: round2(gross),
        sellerDiscount,
        commissionFee,
        transactionFee,
        shippingFee,
        serviceFee,
        whtTax,
        netPayout: round2(netPayout),
        hasNetPayout,
        status: status || 'Completed',
        viewBy
      });
    }
  }

  const allOrders = Array.from(orderRowsMap.values()).map((rowsForOrder) => {
    const o = aggregateOrderRows(rowsForOrder);
    const totalFees = round2(o.commissionFee + o.transactionFee + o.shippingFee + o.serviceFee);
    const revenueAfterDiscount = round2(o.grossSales - o.sellerDiscount);
    const expectedNet = round2(revenueAfterDiscount - totalFees - o.whtTax);
    const netPayout = o.hasNetPayout ? o.netPayout : expectedNet;
    const discrepancy = round2(netPayout - expectedNet);

    const salesExVat = vatRegistered ? round2(revenueAfterDiscount / (1 + vatRate)) : revenueAfterDiscount;
    const vatOutput = vatRegistered ? round2(revenueAfterDiscount - salesExVat) : 0;
    // Domestic shipping fees in Thailand are VAT-exempt (0% VAT) — only divide vatable platform fees by (1 + vatRate)
    const vatableFees = round2(o.commissionFee + o.transactionFee + o.serviceFee);
    const vatableFeesExVat = vatRegistered ? round2(vatableFees / (1 + vatRate)) : vatableFees;
    const inputVatOnFees = vatRegistered ? round2(vatableFees - vatableFeesExVat) : 0;
    const feesExVat = round2(vatableFeesExVat + o.shippingFee);

    let cogs = 0;
    const itemsWithCost = o.items.map((item) => {
      const costEntry = skuCosts.get(String(item.sku || '').toUpperCase());
      const unitCost = costEntry ? costEntry.unitCost : 0;
      const itemCogs = round2(unitCost * item.quantity);
      cogs = round2(cogs + itemCogs);
      return { ...item, unitCost, cogs: itemCogs };
    });

    const unitCost = itemsWithCost.length === 1 ? itemsWithCost[0].unitCost : 0;
    const netProfit = round2(salesExVat - feesExVat - cogs);

    return {
      ...o,
      items: itemsWithCost,
      totalFees,
      revenueAfterDiscount,
      salesExVat,
      vatOutput,
      feesExVat,
      inputVatOnFees,
      expectedNet,
      netPayout,
      discrepancy,
      unitCost,
      cogs,
      netProfit
    };
  });

  const excludedOrders = Array.from(excludedMap.values());
  const totalOrderCount = allOrders.length;
  const truncated = !isPro && totalOrderCount > freeLimit;
  const processedOrders = truncated ? allOrders.slice(0, freeLimit) : allOrders;

  const platformBuckets = new Map();
  const skuBuckets = new Map();

  const totals = {
    orderCount: processedOrders.length,
    totalUploadedOrders: totalOrderCount,
    excludedOrderCount: excludedOrders.length,
    truncated,
    freeLimit,
    vatRegistered,
    units: 0,
    grossSales: 0,
    sellerDiscount: 0,
    revenueAfterDiscount: 0,
    salesExVat: 0,
    vatOutput: 0,
    commissionFee: 0,
    transactionFee: 0,
    shippingFee: 0,
    serviceFee: 0,
    totalFees: 0,
    feesExVat: 0,
    inputVatOnFees: 0,
    whtTax: 0,
    netPayout: 0,
    discrepancy: 0,
    cogs: 0,
    netProfit: 0,
    marginPct: 0
  };

  for (const o of processedOrders) {
    totals.units += o.quantity;
    totals.grossSales = round2(totals.grossSales + o.grossSales);
    totals.sellerDiscount = round2(totals.sellerDiscount + o.sellerDiscount);
    totals.revenueAfterDiscount = round2(totals.revenueAfterDiscount + o.revenueAfterDiscount);
    totals.salesExVat = round2(totals.salesExVat + o.salesExVat);
    totals.vatOutput = round2(totals.vatOutput + o.vatOutput);
    totals.commissionFee = round2(totals.commissionFee + o.commissionFee);
    totals.transactionFee = round2(totals.transactionFee + o.transactionFee);
    totals.shippingFee = round2(totals.shippingFee + o.shippingFee);
    totals.serviceFee = round2(totals.serviceFee + o.serviceFee);
    totals.totalFees = round2(totals.totalFees + o.totalFees);
    totals.feesExVat = round2(totals.feesExVat + o.feesExVat);
    totals.inputVatOnFees = round2(totals.inputVatOnFees + o.inputVatOnFees);
    totals.whtTax = round2(totals.whtTax + o.whtTax);
    totals.netPayout = round2(totals.netPayout + o.netPayout);
    totals.discrepancy = round2(totals.discrepancy + o.discrepancy);
    totals.cogs = round2(totals.cogs + o.cogs);
    totals.netProfit = round2(totals.netProfit + o.netProfit);

    if (!platformBuckets.has(o.platform)) {
      platformBuckets.set(o.platform, {
        platform: o.platform,
        orderCount: 0,
        units: 0,
        grossSales: 0,
        sellerDiscount: 0,
        revenueAfterDiscount: 0,
        salesExVat: 0,
        vatOutput: 0,
        commissionFee: 0,
        transactionFee: 0,
        shippingFee: 0,
        serviceFee: 0,
        totalFees: 0,
        feesExVat: 0,
        inputVatOnFees: 0,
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
    pb.salesExVat = round2(pb.salesExVat + o.salesExVat);
    pb.vatOutput = round2(pb.vatOutput + o.vatOutput);
    pb.commissionFee = round2(pb.commissionFee + o.commissionFee);
    pb.transactionFee = round2(pb.transactionFee + o.transactionFee);
    pb.shippingFee = round2(pb.shippingFee + o.shippingFee);
    pb.serviceFee = round2(pb.serviceFee + o.serviceFee);
    pb.totalFees = round2(pb.totalFees + o.totalFees);
    pb.feesExVat = round2(pb.feesExVat + o.feesExVat);
    pb.inputVatOnFees = round2(pb.inputVatOnFees + o.inputVatOnFees);
    pb.whtTax = round2(pb.whtTax + o.whtTax);
    pb.netPayout = round2(pb.netPayout + o.netPayout);
    pb.cogs = round2(pb.cogs + o.cogs);
    pb.netProfit = round2(pb.netProfit + o.netProfit);

    // Allocate order-level salesExVat, feesExVat, and netPayout across SKU items proportionally
    const totalItemGross = o.items.reduce((acc, it) => acc + it.grossSales, 0);
    o.items.forEach((item, idx) => {
      const share = totalItemGross !== 0 ? item.grossSales / totalItemGross : (1 / o.items.length);
      const isLast = idx === o.items.length - 1;
      const itemSalesExVat = isLast ? round2(o.salesExVat - o.items.slice(0, idx).reduce((a, _, i) => a + round2(o.salesExVat * (totalItemGross !== 0 ? o.items[i].grossSales / totalItemGross : 1 / o.items.length)), 0)) : round2(o.salesExVat * share);
      const itemFeesExVat = isLast ? round2(o.feesExVat - o.items.slice(0, idx).reduce((a, _, i) => a + round2(o.feesExVat * (totalItemGross !== 0 ? o.items[i].grossSales / totalItemGross : 1 / o.items.length)), 0)) : round2(o.feesExVat * share);
      const itemTotalFees = isLast ? round2(o.totalFees - o.items.slice(0, idx).reduce((a, _, i) => a + round2(o.totalFees * (totalItemGross !== 0 ? o.items[i].grossSales / totalItemGross : 1 / o.items.length)), 0)) : round2(o.totalFees * share);
      const itemWht = isLast ? round2(o.whtTax - o.items.slice(0, idx).reduce((a, _, i) => a + round2(o.whtTax * (totalItemGross !== 0 ? o.items[i].grossSales / totalItemGross : 1 / o.items.length)), 0)) : round2(o.whtTax * share);
      const itemNetPayout = isLast ? round2(o.netPayout - o.items.slice(0, idx).reduce((a, _, i) => a + round2(o.netPayout * (totalItemGross !== 0 ? o.items[i].grossSales / totalItemGross : 1 / o.items.length)), 0)) : round2(o.netPayout * share);
      const itemProfit = round2(itemSalesExVat - itemFeesExVat - item.cogs);

      const skuKey = item.sku || 'UNSPECIFIED';
      if (!skuBuckets.has(skuKey)) {
        skuBuckets.set(skuKey, {
          sku: skuKey,
          productName: item.productName || skuKey,
          orderCount: 0,
          units: 0,
          grossSales: 0,
          salesExVat: 0,
          totalFees: 0,
          feesExVat: 0,
          whtTax: 0,
          netPayout: 0,
          unitCost: item.unitCost,
          cogs: 0,
          netProfit: 0,
          marginPct: 0
        });
      }
      const sb = skuBuckets.get(skuKey);
      sb.orderCount += 1;
      sb.units += item.quantity;
      sb.grossSales = round2(sb.grossSales + item.grossSales);
      sb.salesExVat = round2(sb.salesExVat + itemSalesExVat);
      sb.totalFees = round2(sb.totalFees + itemTotalFees);
      sb.feesExVat = round2(sb.feesExVat + itemFeesExVat);
      sb.whtTax = round2(sb.whtTax + itemWht);
      sb.netPayout = round2(sb.netPayout + itemNetPayout);
      sb.cogs = round2(sb.cogs + item.cogs);
      sb.netProfit = round2(sb.netProfit + itemProfit);
      sb.marginPct = sb.salesExVat > 0 ? round2((sb.netProfit / sb.salesExVat) * 100) : 0;
    });
  }

  totals.marginPct = totals.salesExVat > 0 ? round2((totals.netProfit / totals.salesExVat) * 100) : 0;

  return {
    orders: processedOrders,
    excludedOrders,
    totals,
    byPlatform: Array.from(platformBuckets.values()),
    bySku: Array.from(skuBuckets.values()).sort((a, b) => b.salesExVat - a.salesExVat)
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
    'Total Incl. VAT (THB)',
    'Pre-VAT Base (THB)',
    'Output VAT 7% (THB)',
    'Commission Fee (THB)',
    'Transaction Fee (THB)',
    'Shipping Fee (THB)',
    'Service Fee (THB)',
    'Total Platform Fees (THB)',
    'Fees Ex-VAT (THB)',
    WHT_LABEL_EN,
    'Net Cash Payout (THB)',
    'Diff (THB)',
    'COGS (THB)',
    'Operating Net Profit (THB)',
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
      o.salesExVat.toFixed(2),
      o.vatOutput.toFixed(2),
      o.commissionFee.toFixed(2),
      o.transactionFee.toFixed(2),
      o.shippingFee.toFixed(2),
      o.serviceFee.toFixed(2),
      o.totalFees.toFixed(2),
      o.feesExVat.toFixed(2),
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
      'ยอดขายรวม VAT (Total Incl. VAT)',
      'ยอดขายก่อน VAT (Pre-VAT Base)',
      'ภาษีขาย 7% (Output VAT)',
      'ค่าคอมมิชชั่น (Commission)',
      'ค่าธรรมเนียมธุรกรรม (Transaction Fee)',
      'ค่าจัดส่งผู้ขาย (Shipping Fee)',
      'ค่าบริการอื่น (Service Fee)',
      'รวมค่าธรรมเนียม (Total Fees)',
      'ค่าธรรมเนียมก่อน VAT (Fees Ex-VAT)',
      WHT_LABEL_TH,
      'ยอดโอนสุทธิเข้าธนาคาร (Net Cash Payout)',
      'ต้นทุนสินค้า (COGS)',
      'กำไรจากการดำเนินงาน (Operating Net Profit)'
    ]
  ];

  for (const p of reconciled.byPlatform) {
    summaryRows.push([
      p.platform, p.orderCount, p.units, p.grossSales, p.sellerDiscount,
      p.revenueAfterDiscount, p.salesExVat, p.vatOutput,
      p.commissionFee, p.transactionFee, p.shippingFee, p.serviceFee,
      p.totalFees, p.feesExVat, p.whtTax, p.netPayout, p.cogs, p.netProfit
    ]);
  }
  const t = reconciled.totals;
  summaryRows.push([
    'TOTAL (รวมทุกแพลตฟอร์ม)', t.orderCount, t.units, t.grossSales, t.sellerDiscount,
    t.revenueAfterDiscount, t.salesExVat, t.vatOutput,
    t.commissionFee, t.transactionFee, t.shippingFee, t.serviceFee,
    t.totalFees, t.feesExVat, t.whtTax, t.netPayout, t.cogs, t.netProfit
  ]);
  summaryRows.push([]);
  summaryRows.push([`หมายเหตุ: ${ACCOUNTING_DISCLAIMER_TH}`]);
  if (t.excludedOrderCount > 0) {
    summaryRows.push([`รายการที่ถูกคัดออก (ยกเลิก / ยังไม่ชำระ / ไม่สำเร็จ): ${t.excludedOrderCount} ออเดอร์ (ดูรายละเอียดในชีต Excluded_Cancelled)`]);
  }

  const orderRows = [
    [
      'Order ID', 'Platform', 'Order Date', 'SKU', 'Product Name', 'Qty',
      'Gross Sales', 'Seller Discount', 'Total Incl. VAT', 'Pre-VAT Base', 'Output VAT 7%',
      'Commission Fee', 'Transaction Fee', 'Shipping Fee', 'Service Fee',
      'Total Fees', 'Fees Ex-VAT', WHT_LABEL_TH, 'Net Cash Payout', 'Discrepancy', 'COGS', 'Operating Net Profit', 'Status'
    ],
    ...reconciled.orders.map((o) => [
      o.orderId, o.platform, o.orderDate, o.sku, o.productName, o.quantity,
      o.grossSales, o.sellerDiscount, o.revenueAfterDiscount, o.salesExVat, o.vatOutput,
      o.commissionFee, o.transactionFee, o.shippingFee, o.serviceFee,
      o.totalFees, o.feesExVat, o.whtTax, o.netPayout, o.discrepancy, o.cogs, o.netProfit, o.status
    ])
  ];

  const skuRows = [
    ['SKU', 'Product Name', 'Orders', 'Units', 'Gross Sales', 'Pre-VAT Base (Net Sales)', 'Fees Ex-VAT', WHT_LABEL_TH, 'Net Cash Payout', 'Unit Cost', 'COGS', 'Operating Net Profit', 'Margin % (Profit / Net Sales)'],
    ...reconciled.bySku.map((s) => [
      s.sku, s.productName, s.orderCount, s.units, s.grossSales,
      s.salesExVat, s.feesExVat, s.whtTax, s.netPayout, s.unitCost, s.cogs, s.netProfit, s.marginPct
    ])
  ];

  const flowAccountRows = [
    [
      'วันที่เอกสาร (Doc Date)',
      'เลขที่อ้างอิง (Order ID)',
      'ช่องทางขาย (Platform)',
      'รหัสสินค้า (SKU)',
      'รายละเอียด (Description)',
      'ยอดขายก่อน VAT (Pre-VAT Base)',
      'ภาษีขาย 7% (Output VAT)',
      'ยอดขายรวม VAT (Total Incl. VAT)',
      'ค่าธรรมเนียมก่อน VAT (Fees Ex-VAT)',
      'ภาษีซื้อค่าธรรมเนียม (Input VAT)',
      'ค่าธรรมเนียมรวม (Total Platform Expense)',
      WHT_LABEL_TH,
      'ยอดรับเงินสุทธิเข้าบัญชี (Net Cash Payout)'
    ],
    ...reconciled.orders.map((o) => [
      o.orderDate,
      o.orderId,
      o.platform,
      o.sku,
      `ขายสินค้าออนไลน์ ${o.platform} - ${o.productName}`,
      o.salesExVat,
      o.vatOutput,
      o.revenueAfterDiscount,
      o.feesExVat,
      o.inputVatOnFees,
      o.totalFees,
      o.whtTax,
      o.netPayout
    ])
  ];

  const sheets = [
    { name: 'Summary_Tax_TH', rows: summaryRows },
    { name: 'Orders_Reconciled', rows: orderRows },
    { name: 'SKU_Profit', rows: skuRows },
    { name: 'FlowAccount_PEAK_Import', rows: flowAccountRows }
  ];

  if (reconciled.excludedOrders && reconciled.excludedOrders.length > 0) {
    sheets.push({
      name: 'Excluded_Cancelled',
      rows: [
        ['Order ID', 'Platform', 'Order Date', 'SKU', 'Status', 'Gross Sales (Excluded)', 'Net Payout (Excluded)'],
        ...reconciled.excludedOrders.map((e) => [e.orderId, e.platform, e.orderDate, e.sku, e.status, e.grossSales, e.netPayout])
      ]
    });
  }

  return buildXlsxBuffer(sheets);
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
