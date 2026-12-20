import test from 'node:test';
import assert from 'node:assert/strict';
import zlib from 'node:zlib';

import { inflateRaw, createZip, unzipEntries, buildXlsxBuffer, parseXlsxBuffer } from '../src/xlsx-codec.js';
import {
  FREE_ORDER_LIMIT,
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

  // Verify sharedStrings + DEFLATE compressed XLSX also parses cleanly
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
  assert.ok(result.bySku.length === 4);
  assert.ok(result.totals.cogs > 0);
  assert.ok(result.totals.netProfit > 0);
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

  // Unknown headers with explicit interactive column mapping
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

test('Multi-row aggregation merges duplicate orderId rows (Lazada/TikTok fee lines)', () => {
  const splitRowsCsv = `Order/adjustment ID,Order settled time,Seller SKU,Subtotal before seller discounts,Platform commission,WHT 3%,Settlement amount
TT-555,2026-12-10,SKU-A,500,0,0,500
TT-555,2026-12-10,SKU-A,0,35,1.5,-36.5`;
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
