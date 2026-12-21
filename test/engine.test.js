import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';

import { inflateRaw, unzipEntries, buildXlsxBuffer, parseXlsxBuffer } from '../src/xlsx-codec.js';
import {
  FREE_ORDER_LIMIT,
  ACCOUNTING_DISCLAIMER_TH,
  WHT_LABEL_TH,
  parseCsvText,
  parseTabularFile,
  parseSkuCostMap,
  reconcileDatasets,
  exportUtf8BomCsv,
  exportMultiSheetXlsx,
  getSampleDatasetFiles
} from '../src/engine.js';
import { onRequestGet, onRequestPost } from '../functions/api/verify-license.js';

test('pure-JS inflateRaw decodes zlib deflateRaw payloads (dynamic & fixed Huffman)', () => {
  const sampleText = 'สวัสดี Shopee Lazada TikTok Shop! ยอดขายสุทธิ 12,345.67 บาท — '.repeat(40);
  const input = new TextEncoder().encode(sampleText);
  const deflated = zlib.deflateRawSync(input);
  const inflated = inflateRaw(deflated);
  assert.equal(new TextDecoder().decode(inflated), sampleText);
});

test('XLSX round-trip preserves Thai strings, numbers, and multiple sheets + parses DEFLATE zips', () => {
  const sheets = [
    {
      name: 'Summary_TH',
      rows: [
        ['แพลตฟอร์ม', 'ออเดอร์', 'ยอดขายเต็ม', 'ยอดโอนสุทธิ'],
        ['Shopee', 6, 5670.0, 4593.44],
        ['Lazada', 5, 3950.0, 3253.91]
      ]
    },
    {
      name: 'Orders',
      rows: [
        ['Order ID', 'SKU', 'Net'],
        ['SP-001', 'SERUM-30', 965.70]
      ]
    }
  ];

  const xlsxBytes = buildXlsxBuffer(sheets);
  const parsed = parseXlsxBuffer(xlsxBytes);
  assert.equal(parsed.sheets.length, 2);
  assert.equal(parsed.sheets[0].name, 'Summary_TH');
  assert.equal(parsed.sheets[0].rows[1][0], 'Shopee');
  assert.equal(Number(parsed.sheets[0].rows[1][2]), 5670);
  assert.equal(parsed.sheets[1].rows[1][1], 'SERUM-30');

  const entries = unzipEntries(xlsxBytes);
  assert.ok(entries.has('xl/worksheets/sheet1.xml'));
});

test('Sample 3-platform dataset reconciles Shopee + Lazada + TikTok Shop accurately with SKU costs', () => {
  const { files, skuCostsCsv } = getSampleDatasetFiles();
  const parsedFiles = files.map((f) => parseTabularFile(f));
  assert.equal(parsedFiles[0].detectedPlatform, 'Shopee');
  assert.equal(parsedFiles[1].detectedPlatform, 'Lazada');
  assert.equal(parsedFiles[2].detectedPlatform, 'TikTok Shop');

  const skuCosts = parseSkuCostMap(skuCostsCsv);
  assert.equal(skuCosts.get('SERUM-VITC-30').unitCost, 185);

  const result = reconcileDatasets(parsedFiles, { skuCosts, vatRegistered: true });
  assert.equal(result.totals.orderCount, 16);
  assert.equal(result.byPlatform.length, 3);
  assert.ok(result.totals.grossSales > result.totals.netPayout);
  assert.ok(result.totals.whtTax > 0);
  assert.ok(result.totals.vatOutput > 0);
  assert.equal(result.totals.discrepancy, 0);
  assert.equal(result.bySku.length, 4);
  assert.ok(result.totals.cogs > 0);
  assert.ok(result.totals.netProfit > 0);
});

test('Fix 1: Cancelled, unpaid, and failed orders are excluded from revenue, VAT, fees & profit and exposed in excludedOrders', () => {
  const csv = [
    'หมายเลขคำสั่งซื้อ,ราคาขายสุทธิ,ค่าคอมมิชชั่น,ภาษีหัก ณ ที่จ่าย,จำนวนเงินที่โอน,สถานะการสั่งซื้อ',
    'SP-OK-1,1000,70,3,927,สำเร็จ',
    'SP-CAN-1,500,35,0,0,ยกเลิกแล้ว',
    'SP-CAN-2,400,28,0,0,Cancelled',
    'SP-UNPAID,300,21,0,0,ที่ต้องชำระ',
    'SP-FAIL,200,14,0,0,Failed'
  ].join('\n');

  const parsed = parseTabularFile({ name: 'shopee-status.csv', content: csv });
  const rec = reconcileDatasets([parsed]);
  assert.equal(rec.totals.orderCount, 1);
  assert.equal(rec.totals.grossSales, 1000);
  assert.equal(rec.totals.excludedOrderCount, 4);
  assert.equal(rec.excludedOrders.length, 4);
  assert.deepEqual(
    rec.excludedOrders.map((o) => o.orderId),
    ['SP-CAN-1', 'SP-CAN-2', 'SP-UNPAID', 'SP-FAIL']
  );
});

test('Fix 2: Negative refunds subtract from grossSales and negative-convention fee credits reduce totalFees', () => {
  // Negative-is-expense report where fees are negative (-70) and fee credit is positive (+20)
  // Plus a negative grossSales refund row (-500)
  const csv = [
    'Order Number,Seller SKU,Item Price,Commission Fee,Payment Fee,Payout Amount,Order Status',
    'LZ-1,SKU-1,1000,-70,-30,900,Delivered',
    'LZ-2-REFUND,SKU-1,-500,20,10,-470,Delivered'
  ].join('\n');

  const parsed = parseTabularFile({ name: 'lazada-refund.csv', content: csv });
  const rec = reconcileDatasets([parsed]);

  assert.equal(rec.totals.grossSales, 500);
  // Expenses normalized: (+70 - 20) + (+30 - 10) = 50 + 20 = 70
  assert.equal(rec.totals.commissionFee, 50);
  assert.equal(rec.totals.transactionFee, 20);
  assert.equal(rec.totals.totalFees, 70);
  assert.equal(rec.totals.netPayout, 430);
  assert.equal(rec.totals.discrepancy, 0);
});

test('Fix 3, 4 & 6: Thai VAT 7% operating netProfit, FlowAccount pre-VAT columns, WHT non-deduction & Margin % denominator', () => {
  // Revenue incl. VAT = 1070 -> Pre-VAT = 1000, Output VAT = 70
  // Fees incl. VAT = 107 -> Fees Ex-VAT = 100, Input VAT = 7
  // COGS = 600 -> Operating Net Profit = 1000 - 100 - 600 = 300
  // No WHT column in file -> WHT must stay 0 (never auto-deducted)
  // Margin % = (300 / 1000) * 100 = 30.00%
  const csv = [
    'Order ID,Order Date,SKU,Product Name,Quantity,Gross Sales,Commission Fee,Net Payout',
    'ORD-VAT-1,2026-12-15,SKU-X,สินค้าทดสอบ,1,1070,107,963'
  ].join('\n');
  const skuCosts = parseSkuCostMap('SKU,Unit Cost\nSKU-X,600');
  const parsed = parseTabularFile({ name: 'shopee-vat.csv', content: csv });
  const rec = reconcileDatasets([parsed], { skuCosts, vatRegistered: true });

  assert.equal(rec.totals.whtTax, 0);
  assert.equal(rec.totals.salesExVat, 1000);
  assert.equal(rec.totals.vatOutput, 70);
  assert.equal(rec.totals.feesExVat, 100);
  assert.equal(rec.totals.inputVatOnFees, 7);
  assert.equal(rec.totals.netPayout, 963);
  assert.equal(rec.totals.netProfit, 300);
  assert.equal(rec.totals.marginPct, 30);
  assert.equal(rec.bySku[0].marginPct, 30);

  // Verify FlowAccount_PEAK_Import sheet & Summary disclaimer
  const xlsxOut = exportMultiSheetXlsx(rec);
  const parsedOut = parseXlsxBuffer(xlsxOut);
  const flowSheet = parsedOut.sheets.find((s) => s.name === 'FlowAccount_PEAK_Import');
  assert.ok(flowSheet);
  assert.ok(flowSheet.rows[0].includes('ยอดขายก่อน VAT (Pre-VAT Base)'));
  assert.ok(flowSheet.rows[0].includes('ภาษีขาย 7% (Output VAT)'));
  assert.ok(flowSheet.rows[0].includes('ยอดขายรวม VAT (Total Incl. VAT)'));
  assert.ok(flowSheet.rows[0].includes(WHT_LABEL_TH));
  assert.equal(Number(flowSheet.rows[1][5]), 1000); // Pre-VAT Base
  assert.equal(Number(flowSheet.rows[1][6]), 70);   // Output VAT
  assert.equal(Number(flowSheet.rows[1][7]), 1070); // Total Incl. VAT

  const summarySheet = parsedOut.sheets.find((s) => s.name === 'Summary_Tax_TH');
  assert.ok(summarySheet.rows.some((r) => String(r[0] || '').includes(ACCOUNTING_DISCLAIMER_TH)));
});

test('Fix 5A: Shopee My Income multi-sheet XLSX selects transaction Income sheet over Summary sheet 1', () => {
  const xlsxBytes = buildXlsxBuffer([
    {
      name: 'Summary',
      rows: [
        ['Report Summary', 'Value'],
        ['Total Released', 5000]
      ]
    },
    {
      name: 'Income',
      rows: [
        ['Shopee My Income Report'],
        ['หมายเลขคำสั่งซื้อ', 'วันที่ทำการสั่งซื้อ', 'เลขอ้างอิง SKU', 'จำนวน', 'ราคาขายสุทธิ', 'ค่าคอมมิชชั่น', 'จำนวนเงินที่โอน', 'สถานะการสั่งซื้อ'],
        ['SP-XLSX-1', '2026-12-10', 'SKU-A', 2, 1000, 70, 930, 'สำเร็จ'],
        ['SP-XLSX-2', '2026-12-11', 'SKU-B', 1, 500, 35, 465, 'สำเร็จ']
      ]
    }
  ]);

  const parsed = parseTabularFile({ name: 'shopee-my-income.xlsx', content: xlsxBytes });
  assert.equal(parsed.selectedSheetName, 'Income');
  assert.equal(parsed.detectedPlatform, 'Shopee');
  assert.equal(parsed.dataRows.length, 2);

  const rec = reconcileDatasets([parsed]);
  assert.equal(rec.totals.orderCount, 2);
  assert.equal(rec.totals.grossSales, 1500);
  assert.equal(rec.totals.netPayout, 1395);
});

test('Fix 5B: Lazada vertical ledger (Fee Name + Amount) pivots cleanly per Order No.', () => {
  const verticalCsv = [
    'Order No.,Transaction Date,Seller SKU,Fee Name,Amount,Order Item Status',
    'LZ-VERT-1,2026-12-12,SKU-10,Item Price Credit,1000.00,Delivered',
    'LZ-VERT-1,2026-12-12,SKU-10,Seller Voucher,-50.00,Delivered',
    'LZ-VERT-1,2026-12-12,SKU-10,Commission,-70.00,Delivered',
    'LZ-VERT-1,2026-12-12,SKU-10,Payment Fee,-30.00,Delivered',
    'LZ-VERT-1,2026-12-12,SKU-10,Shipping Fee Paid by Seller,-20.00,Delivered',
    'LZ-VERT-1,2026-12-12,SKU-10,Withholding Tax,-3.00,Delivered',
    'LZ-VERT-2,2026-12-13,SKU-20,Item Price Credit,500.00,Cancelled'
  ].join('\n');

  const parsed = parseTabularFile({ name: 'lazada-statement.csv', content: verticalCsv });
  assert.equal(parsed.isVerticalLedger, true);
  assert.equal(parsed.detectedPlatform, 'Lazada');

  const rec = reconcileDatasets([parsed]);
  assert.equal(rec.totals.orderCount, 1);
  assert.equal(rec.totals.excludedOrderCount, 1);
  assert.equal(rec.totals.grossSales, 1000);
  assert.equal(rec.totals.sellerDiscount, 50);
  assert.equal(rec.totals.commissionFee, 70);
  assert.equal(rec.totals.transactionFee, 30);
  assert.equal(rec.totals.shippingFee, 20);
  assert.equal(rec.totals.whtTax, 3);
  assert.equal(rec.totals.netPayout, 827);
  assert.equal(rec.totals.discrepancy, 0);
});

test('Fix 5C: Shopee multi-item order deduplicates repeated order-level netPayout & sellerDiscount while summing SKU gross & COGS', () => {
  const multiSkuCsv = [
    'หมายเลขคำสั่งซื้อ,วันที่ทำการสั่งซื้อ,เลขอ้างอิง SKU,ชื่อสินค้า,จำนวน,ราคาขายสุทธิ,โค้ดส่วนลดจากร้านค้า,ค่าคอมมิชชั่น,ค่าจัดส่งที่ผู้ขายออก,จำนวนเงินที่โอน,สถานะการสั่งซื้อ',
    'SP-MULTI-1,2026-12-14,SKU-A,สินค้า A,1,300,50,49,20,581,สำเร็จ',
    'SP-MULTI-1,2026-12-14,SKU-B,สินค้า B,2,400,50,49,20,581,สำเร็จ'
  ].join('\n');

  const skuCosts = parseSkuCostMap('SKU,Unit Cost\nSKU-A,100\nSKU-B,120');
  const parsed = parseTabularFile({ name: 'shopee-multi-sku.csv', content: multiSkuCsv });
  const rec = reconcileDatasets([parsed], { skuCosts });

  assert.equal(rec.totals.orderCount, 1);
  assert.equal(rec.totals.units, 3);
  assert.equal(rec.totals.grossSales, 700);       // 300 + 400 summed
  assert.equal(rec.totals.sellerDiscount, 50);    // repeated order-level kept once
  assert.equal(rec.totals.commissionFee, 49);     // repeated order-level kept once
  assert.equal(rec.totals.shippingFee, 20);       // repeated order-level kept once
  assert.equal(rec.totals.netPayout, 581);        // repeated order-level kept once
  assert.equal(rec.totals.discrepancy, 0);
  assert.equal(rec.totals.cogs, 340);             // 1*100 + 2*120
  assert.equal(rec.bySku.length, 2);
});

test('Metadata rows above header & custom Column Mapper fallback work cleanly', () => {
  const messyShopeeCsv = [
    'Shopee Seller Income Report',
    'Exported At: 2026-12-20',
    'หมายเลขคำสั่งซื้อ,ราคาสินค้า,ส่วนลดจากผู้ขาย,ค่าคอมมิชชั่น,ภาษีหัก ณ ที่จ่าย,จำนวนเงินที่โอน',
    'SP-1001,"1,200.00",100.00,84.00,3.30,"1,012.70"',
    'SP-1002,"500.00",0,35.00,1.50,"463.50"'
  ].join('\n');

  const parsed = parseTabularFile({ name: 'shopee-messy.csv', content: messyShopeeCsv });
  assert.equal(parsed.headerRowIndex, 2);
  assert.equal(parsed.dataRows.length, 2);

  const unknownCsv = `ref_code,amt_gross,fee_mkt,payout_bank\nORD-99,1000,90,910`;
  const parsedUnknown = parseTabularFile({ name: 'custom-export.csv', content: unknownCsv });
  parsedUnknown.mapping = {
    orderId: 'ref_code',
    grossSales: 'amt_gross',
    commissionFee: 'fee_mkt',
    netPayout: 'payout_bank'
  };
  const rec = reconcileDatasets([parsedUnknown]);
  assert.equal(rec.totals.grossSales, 1000);
  assert.equal(rec.totals.totalFees, 90);
  assert.equal(rec.totals.netPayout, 910);
  assert.equal(rec.totals.discrepancy, 0);
});

test('Multi-row aggregation merges duplicate orderId rows (TikTok/Lazada split fee lines)', () => {
  const splitRowsCsv = `Order/adjustment ID,Order settled time,Seller SKU,Subtotal before seller discounts,Platform commission,WHT 3%,Settlement amount
TT-555,2026-12-10,SKU-A,500,0,0,500
TT-555,2026-12-10,SKU-A,0,-35,-1.5,-36.5`;
  const parsed = parseTabularFile({ name: 'tiktok-split.csv', content: splitRowsCsv });
  const rec = reconcileDatasets([parsed]);
  assert.equal(rec.totals.orderCount, 1);
  assert.equal(rec.orders[0].grossSales, 500);
  assert.equal(rec.orders[0].commissionFee, 35);
  assert.equal(rec.orders[0].whtTax, 1.5);
  assert.equal(rec.orders[0].netPayout, 463.5);
});

test('UTF-8 BOM CSV export & Multi-sheet XLSX export work end-to-end', () => {
  const { files, skuCostsCsv } = getSampleDatasetFiles();
  const parsedFiles = files.map((f) => parseTabularFile(f));
  const rec = reconcileDatasets(parsedFiles, { skuCosts: parseSkuCostMap(skuCostsCsv) });

  const csvOut = exportUtf8BomCsv(rec);
  assert.ok(csvOut.startsWith('\uFEFFOrder ID,Platform'));
  assert.ok(csvOut.includes('เซรั่มวิตามินซี 30ml'));
  assert.equal(parseCsvText(csvOut).length, 17);

  const xlsxOut = exportMultiSheetXlsx(rec);
  const parsedOut = parseXlsxBuffer(xlsxOut);
  assert.deepEqual(
    parsedOut.sheets.map((s) => s.name),
    ['Summary_Tax_TH', 'Orders_Reconciled', 'SKU_Profit', 'FlowAccount_PEAK_Import']
  );
  assert.equal(parsedOut.sheets[1].rows.length, 17);
});

test('Freemium gate limits Free tier to 50 orders and Pro unlocks unlimited', () => {
  const rows = ['Order ID,Gross Sales,Commission Fee,Net Payout'];
  for (let i = 1; i <= 75; i++) {
    rows.push(`ORD-${i},100,10,90`);
  }
  const parsed = parseTabularFile({ name: 'shopee-75.csv', content: rows.join('\n') });

  const freeRec = reconcileDatasets([parsed], { isPro: false });
  assert.equal(freeRec.totals.truncated, true);
  assert.equal(freeRec.totals.totalUploadedOrders, 75);
  assert.equal(freeRec.totals.orderCount, FREE_ORDER_LIMIT);

  const proRec = reconcileDatasets([parsed], { isPro: true });
  assert.equal(proRec.totals.truncated, false);
  assert.equal(proRec.totals.orderCount, 75);
  assert.equal(proRec.totals.grossSales, 7500);
});

test('verify-license Cloudflare Pages Function handles GET health, placeholder config, and Gumroad API verification', async () => {
  const healthRes = await onRequestGet({ env: {} });
  assert.equal(healthRes.status, 200);
  const healthJson = await healthRes.json();
  assert.equal(healthJson.ok, true);
  assert.equal(healthJson.configured, false);

  const badReq = new Request('https://example.com/api/verify-license', {
    method: 'POST',
    body: JSON.stringify({ license_key: '' })
  });
  const badRes = await onRequestPost({ request: badReq, env: {} });
  assert.equal(badRes.status, 400);

  const placeholderReq = new Request('https://example.com/api/verify-license', {
    method: 'POST',
    body: JSON.stringify({ license_key: 'ABCD-1234-EFGH-5678' })
  });
  const placeholderRes = await onRequestPost({ request: placeholderReq, env: { GUMROAD_PRODUCT_ID: 'GUMROAD_PRODUCT_ID_PLACEHOLDER' } });
  assert.equal(placeholderRes.status, 503);

  const originalFetch = globalThis.fetch;
  globalThis.fetch = async (url, init) => {
    assert.equal(url, 'https://api.gumroad.com/v2/licenses/verify');
    assert.equal(init.method, 'POST');
    return new Response(JSON.stringify({
      success: true,
      uses: 1,
      purchase: { email: 'seller@example.com', refunded: false, chargebacked: false }
    }), { status: 200 });
  };
  try {
    const validReq = new Request('https://example.com/api/verify-license', {
      method: 'POST',
      body: JSON.stringify({ license_key: 'VALID-KEY-123456' })
    });
    const validRes = await onRequestPost({ request: validReq, env: { GUMROAD_PRODUCT_ID: 'prod_real_123' } });
    assert.equal(validRes.status, 200);
    const validJson = await validRes.json();
    assert.equal(validJson.valid, true);
    assert.equal(validJson.tier, 'PRO');
  } finally {
    globalThis.fetch = originalFetch;
  }
});

test('Real-Schema 1: Thai domestic shipping fee is VAT-exempt (0% VAT) when computing feesExVat & netProfit', () => {
  // grossSales = 1070 -> salesExVat = 1000, vatOutput = 70
  // commissionFee = 107 (7% VAT) -> 100 ex-VAT + 7 input VAT
  // shippingFee = 50 (0% VAT exempt) -> stays 50.00 (NOT 46.73)
  // feesExVat = 100 + 50 = 150, cogs = 600 -> netProfit = 1000 - 150 - 600 = 250
  const csv = [
    'Order ID,Order Date,SKU,Product Name,Quantity,Gross Sales,Commission Fee,Shipping Fee,Net Payout',
    'ORD-SHIP-1,2026-12-20,SKU-SHIP,สินค้าทดสอบค่าส่ง,1,1070,107,50,913'
  ].join('\n');
  const skuCosts = parseSkuCostMap('SKU,Unit Cost\nSKU-SHIP,600');
  const parsed = parseTabularFile({ name: 'shopee-ship-vat.csv', content: csv });
  const rec = reconcileDatasets([parsed], { skuCosts, vatRegistered: true });

  assert.equal(rec.totals.salesExVat, 1000);
  assert.equal(rec.totals.vatOutput, 70);
  assert.equal(rec.totals.inputVatOnFees, 7);
  assert.equal(rec.totals.feesExVat, 150);
  assert.equal(rec.totals.netProfit, 250);
  assert.equal(rec.totals.marginPct, 25);
  assert.equal(rec.totals.discrepancy, 0);
});

test('Real-Schema 2: Shopee TH My Income XLSX with เรียงตาม (Order + SKU rows) & รายรับทั้งหมด prevents double-counting', () => {
  const xlsxBytes = buildXlsxBuffer([
    {
      name: 'Summary',
      rows: [
        ['สรุปผล', 'จำนวนเงิน'],
        ['รายรับทั้งหมด', 880]
      ]
    },
    {
      name: 'Income',
      rows: [
        ['รายงานรายรับ Shopee'],
        ['เรียงตาม', 'หมายเลขคำสั่งซื้อ', 'วันที่ทำการสั่งซื้อ', 'เลขอ้างอิง SKU', 'ชื่อสินค้า', 'จำนวน', 'ราคาขายสุทธิ', 'โค้ดส่วนลดจากร้านค้า', 'ค่าคอมมิชชั่น', 'ค่าจัดส่งที่ผู้ขายออก', 'รายรับทั้งหมด', 'สถานะการสั่งซื้อ'],
        ['Order', '261220SP001', '2026-12-20', '', '', 3, 1000, 50, 50, 20, 880, 'สำเร็จ'],
        ['SKU', '261220SP001', '2026-12-20', 'SKU-A', 'สินค้า A', 1, 400, 0, 0, 0, 0, 'สำเร็จ'],
        ['SKU', '261220SP001', '2026-12-20', 'SKU-B', 'สินค้า B', 2, 600, 0, 0, 0, 0, 'สำเร็จ']
      ]
    }
  ]);

  const skuCosts = parseSkuCostMap('SKU,Unit Cost\nSKU-A,100\nSKU-B,150');
  const parsed = parseTabularFile({ name: 'shopee-my-income-real.xlsx', content: xlsxBytes });
  assert.equal(parsed.selectedSheetName, 'Income');
  assert.equal(parsed.detectedPlatform, 'Shopee');

  const rec = reconcileDatasets([parsed], { skuCosts });
  assert.equal(rec.totals.orderCount, 1);
  assert.equal(rec.totals.units, 3);
  assert.equal(rec.totals.grossSales, 1000); // Must NOT double-count Order + SKU rows (would be 2000)
  assert.equal(rec.totals.sellerDiscount, 50);
  assert.equal(rec.totals.commissionFee, 50);
  assert.equal(rec.totals.shippingFee, 20);
  assert.equal(rec.totals.netPayout, 880);
  assert.equal(rec.totals.cogs, 400); // 1*100 + 2*150 from SKU rows
  assert.equal(rec.totals.netProfit, 480); // (1000 - 50) - (50 + 20) - 400
  assert.equal(rec.totals.discrepancy, 0);
});

test('Real-Schema 3: Lazada TH Account Statement CSV with VAT in Amount, WHT Amount & WHT Included in Amount', () => {
  const csv = [
    'Transaction Date,Transaction Type,Fee Name,Amount,VAT in Amount,WHT Amount,WHT Included in Amount,Paid Status,Order No.,Seller SKU',
    '2026-12-18,Orders-Sales,Item Price Credit,1000.00,0.00,0.00,No,paid,LZ-REAL-1,SKU-LZ-1',
    '2026-12-18,Orders-Marketing Fees,Promotional Charges Flexi-Combo,-50.00,0.00,0.00,No,paid,LZ-REAL-1,SKU-LZ-1',
    '2026-12-18,Orders-Lazada Fees,Commission,-70.00,-4.58,-2.10,No,paid,LZ-REAL-1,SKU-LZ-1',
    '2026-12-18,Orders-Lazada Fees,Payment Fee,-30.00,-1.96,-0.90,No,paid,LZ-REAL-1,SKU-LZ-1',
    '2026-12-18,Orders-Lazada Fees,Free Shipping Max Fee,-20.00,0.00,0.00,No,paid,LZ-REAL-1,SKU-LZ-1',
    '2026-12-19,Orders-Sales,Item Price Credit,500.00,0.00,0.00,Yes,paid,LZ-REAL-2,SKU-LZ-2',
    '2026-12-19,Orders-Lazada Fees,Commission,-35.00,-2.29,-1.05,Yes,paid,LZ-REAL-2,SKU-LZ-2'
  ].join('\n');

  const parsed = parseTabularFile({ name: 'lazada-account-statement.csv', content: csv });
  assert.equal(parsed.isVerticalLedger, true);
  assert.equal(parsed.detectedPlatform, 'Lazada');

  const rec = reconcileDatasets([parsed]);
  assert.equal(rec.totals.orderCount, 2);

  const ord1 = rec.orders.find((o) => o.orderId === 'LZ-REAL-1');
  assert.equal(ord1.grossSales, 1000);
  assert.equal(ord1.sellerDiscount, 50);
  assert.equal(ord1.commissionFee, 70);
  assert.equal(ord1.transactionFee, 30);
  assert.equal(ord1.shippingFee, 20);
  assert.equal(ord1.whtTax, 3); // 2.10 + 0.90
  assert.equal(ord1.netPayout, 827); // 1000 - 50 - 70 - 30 - 20 - 3 (WHT Included = No)
  assert.equal(ord1.discrepancy, 0);

  const ord2 = rec.orders.find((o) => o.orderId === 'LZ-REAL-2');
  assert.equal(ord2.grossSales, 500);
  assert.equal(ord2.commissionFee, 35);
  assert.equal(ord2.whtTax, 1.05);
  assert.equal(ord2.netPayout, 465); // WHT Included = Yes -> not subtracted again from Amount sum
});

test('Real-Schema 4: TikTok Shop TH Settlement XLSX selects Order details sheet & maps exact headers', () => {
  const xlsxBytes = buildXlsxBuffer([
    {
      name: 'Reports',
      rows: [
        ['Statement Summary', 'THB'],
        ['Total payout', 920]
      ]
    },
    {
      name: 'Order details',
      rows: [
        ['Statement Date', 'Statement ID', 'Order/adjustment ID', 'Seller SKU', 'Product Name', 'Quantity', 'Subtotal before discounts', 'Seller discounts', 'TikTok Shop commission fee', 'Payment fee', 'Affiliate commission', 'Shipping fee', 'Total settlement amount', 'Status'],
        ['2026-12-20', 'ST-001', 'TT-REAL-1', 'SKU-TT-1', 'สินค้า TikTok', 2, 1200, -100, -66, -34, -50, -30, 920, 'Settled']
      ]
    }
  ]);

  const parsed = parseTabularFile({ name: 'tiktok-settlement.xlsx', content: xlsxBytes });
  assert.equal(parsed.selectedSheetName, 'Order details');
  assert.equal(parsed.detectedPlatform, 'TikTok Shop');

  const rec = reconcileDatasets([parsed]);
  assert.equal(rec.totals.orderCount, 1);
  assert.equal(rec.totals.grossSales, 1200);
  assert.equal(rec.totals.sellerDiscount, 100);
  assert.equal(rec.totals.commissionFee, 66);
  assert.equal(rec.totals.transactionFee, 34);
  assert.equal(rec.totals.serviceFee, 50);
  assert.equal(rec.totals.shippingFee, 30);
  assert.equal(rec.totals.netPayout, 920);
  assert.equal(rec.totals.discrepancy, 0);
});
