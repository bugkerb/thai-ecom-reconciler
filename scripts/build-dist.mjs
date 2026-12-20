import fs from 'node:fs';
import path from 'node:path';
import { execSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { getSampleDatasetFiles } from '../src/engine.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(__dirname, '..');

const xlsxSrc = fs.readFileSync(path.join(root, 'src/xlsx-codec.js'), 'utf8');
const engineSrc = fs.readFileSync(path.join(root, 'src/engine.js'), 'utf8');
const appSrc = fs.readFileSync(path.join(root, 'public/app.js'), 'utf8');
const promptpaySrc = fs.readFileSync(path.join(root, 'public/promptpay-config.js'), 'utf8');
const cssSrc = fs.readFileSync(path.join(root, 'public/styles.css'), 'utf8');
const htmlSrc = fs.readFileSync(path.join(root, 'public/index.html'), 'utf8');

// Sync src -> public/lib
fs.mkdirSync(path.join(root, 'public/lib'), { recursive: true });
fs.writeFileSync(path.join(root, 'public/lib/xlsx-codec.js'), xlsxSrc);
fs.writeFileSync(path.join(root, 'public/lib/engine.js'), engineSrc);

// Build standalone file://-compatible offline HTML bundle (no ES module CORS issues on file://)
function stripModuleSyntax(code) {
  return code
    .replace(/^import\s+[\s\S]*?from\s+['"][^'"]+['"];\s*$/gm, '')
    .replace(/^export\s+(?=(?:async\s+)?function|const|let|var|class)/gm, '');
}

const combinedJs = `
window.__ECOMTAX_STANDALONE_PRO__ = true;
(function () {
  'use strict';
${stripModuleSyntax(xlsxSrc)}
${stripModuleSyntax(engineSrc)}
${stripModuleSyntax(appSrc)}
})();
`;

let offlineHtml = htmlSrc
  .replace('<link rel="stylesheet" href="./styles.css" />', `<style>\n${cssSrc}\n</style>`)
  .replace('<script src="./promptpay-config.js"></script>', `<script>\n${promptpaySrc}\n</script>`)
  .replace('<script type="module" src="./app.js"></script>', `<script>\n${combinedJs}\n</script>`);

const stageDir = path.join(root, '.dist-stage');
const distDir = path.join(root, 'dist');
fs.rmSync(stageDir, { recursive: true, force: true });
fs.mkdirSync(path.join(stageDir, 'sample-data'), { recursive: true });
fs.mkdirSync(distDir, { recursive: true });

fs.writeFileSync(path.join(stageDir, 'EcomTax-Local-Pro.html'), offlineHtml, 'utf8');

const thaiGuide = `====================================================================
EcomTax Local Pro v1.0.0 — คู่มือการใช้งานแบบ Offline 100%
====================================================================

1. วิธีเปิดใช้งาน (ไม่ต้องต่ออินเทอร์เน็ต / ข้อมูลไม่ออกจากเครื่อง)
   - ดับเบิลคลิกไฟล์ "EcomTax-Local-Pro.html" เพื่อเปิดใน Chrome, Edge หรือ Safari
   - เวอร์ชันในชุดนี้ปลดล็อก Pro ตลอดชีพเรียบร้อยแล้ว (รองรับไม่จำกัดออเดอร์ + Multi-Sheet Excel)

2. วิธี Export ไฟล์จากแต่ละแพลตฟอร์ม
   - Shopee Seller Centre:
     เมนู "การเงิน" -> "รายรับของฉัน (My Income)" -> กดส่งออกเป็น .CSV หรือ .XLSX
   - Lazada Seller Center:
     เมนู "Finance" -> "Account Statements" / "Order Overview" -> Export .CSV/.XLSX
   - TikTok Shop Seller Center:
     เมนู "Finance" -> "Statements" / "Settled Orders" -> Export .CSV/.XLSX

3. วิธีรวมยอด & คำนวณภาษี
   - ลากวางไฟล์ทั้ง 3 แพลตฟอร์มลงในหน้าโปรแกรมพร้อมกันได้เลย
   - หากแพลตฟอร์มเปลี่ยนชื่อคอลัมน์ กดปุ่ม "⚙ ตั้งค่าคอลัมน์" เพื่อจับคู่คอลัมน์ได้ทันที
   - อัปโหลดไฟล์ต้นทุนสินค้าต่อ SKU (ดูตัวอย่างใน sample-data/sku-costs-sample.csv) เพื่อคำนวณกำไรสุทธิ
   - เปิดสวิตช์ VAT 7% หากร้านค้าจดทะเบียนภาษีมูลค่าเพิ่ม

4. การส่งออกเข้าโปรแกรมบัญชี (FlowAccount / PEAK / Excel)
   - กด "Export UTF-8 BOM .CSV" เพื่อเปิดใน Excel ภาษาไทยโดยไม่เป็นภาษาต่างดาว
   - กด "Export Multi-Sheet .XLSX" เพื่อรับไฟล์ Excel 4 ชีต:
     1) Summary_Tax_TH (สรุปยอดขายเต็ม-ค่าธรรมเนียม-WHT 3% แยกแพลตฟอร์ม)
     2) Orders_Reconciled (รายการทุกออเดอร์พร้อมเช็กส่วนต่าง Diff)
     3) SKU_Profit (กำไรสุทธิและ Margin % ต่อ SKU)
     4) FlowAccount_PEAK_Import (คอลัมน์พร้อมลงบัญชีรายรับ-ค่าใช้จ่าย-WHT)

ซัพพอร์ต / อัปเดต: https://github.com/bugkerb/thai-ecom-reconciler
`;

fs.writeFileSync(path.join(stageDir, 'คู่มือการใช้งาน-TH.txt'), thaiGuide, 'utf8');
fs.writeFileSync(path.join(stageDir, 'README-TH.md'), thaiGuide, 'utf8');

const { files, skuCostsCsv } = getSampleDatasetFiles();
for (const f of files) {
  fs.writeFileSync(path.join(stageDir, 'sample-data', f.name), f.content, 'utf8');
}
fs.writeFileSync(path.join(stageDir, 'sample-data', 'sku-costs-sample.csv'), skuCostsCsv, 'utf8');

const zipPath = path.join(distDir, 'thai-ecom-reconciler-pro-v1.0.0.zip');
if (fs.existsSync(zipPath)) fs.unlinkSync(zipPath);
execSync(`cd "${stageDir}" && zip -r "${zipPath}" .`, { stdio: 'inherit' });
fs.rmSync(stageDir, { recursive: true, force: true });

const sizeKb = (fs.statSync(zipPath).size / 1024).toFixed(1);
console.log(`Built ${zipPath} (${sizeKb} KB)`);
