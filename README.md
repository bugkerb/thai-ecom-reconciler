# EcomTax Local (`thai-ecom-reconciler`)

> **100% Client-Side Shopee + Lazada + TikTok Shop Order, Fee, WHT 3% & SKU Profit Reconciler for Thai Sellers**
> ข้อมูลยอดขายร้านประมวลผลในเบราว์เซอร์ 100% ไม่มีการอัปโหลดไฟล์ขึ้นเซิร์ฟเวอร์

[![License: MIT](https://img.shields.io/badge/License-MIT-teal.svg)](./LICENSE)

- **Live Web App:** `https://thai-ecom-reconciler.pages.dev`
- **Pro Offline Bundle ($15 One-Time / Lifetime):** https://bugkerb.gumroad.com/l/thai-ecom-reconciler-pro ([Direct Checkout](https://gumroad.com/checkout?product=kgnwnn&quantity=1))

---

## Why This Exists (แก้ปัญหาอะไร?)

1. **ลดค่าซอฟต์แวร์รายเดือน (Zero Monthly Subscription):** แทนที่การจ่าย FlowAccount / PEAK / ZORT / BigSeller เดือนละหลายร้อย–หลายพันบาท หรือเสียเวลาทำ Excel เอง 4–8 ชม./เดือน
2. **ลงบัญชีถูกต้องตามหลักสรรพากร:** แยก **ยอดขายเต็ม (Gross Sales)** ออกจาก **ส่วนลดร้านค้า**, **ค่าคอมมิชชัน**, **ค่าธรรมเนียมธุรกรรม**, **ค่าจัดส่ง**, **ภาษีหัก ณ ที่จ่าย (WHT 3%)** และ **ยอดโอนสุทธิเข้าธนาคาร (Net Payout)** ชัดเจน ลดความเสี่ยงภาษีย้อนหลังจากการลงยอดโอนสุทธิเป็นรายได้
3. **100% Privacy (ข้อมูลไม่ออกนอกเครื่อง):** อ่าน `.csv` และ `.xlsx` ด้วย pure-JS engine ในเบราว์เซอร์โดยตรง ไม่มี backend เก็บข้อมูลยอดขายร้านของคุณ

## Core Features

- **Multi-Platform Parser (`.csv` & `.xlsx`):** รองรับไฟล์ Export จาก **Shopee**, **Lazada**, และ **TikTok Shop** ทั้งหัวคอลัมน์ภาษาไทยและภาษาอังกฤษ
- **Interactive Column-Mapper Fallback:** ปรับจับคู่คอลัมน์ได้เองทันทีหากแพลตฟอร์มเปลี่ยนเทมเพลตไฟล์
- **1-Click 3-Platform Sample Dataset:** กดทดสอบได้ทันทีใน 1 คลิก
- **SKU Net Profit Calculator:** อัปโหลดไฟล์ต้นทุนสินค้า (`SKU`, `Unit Cost`) เพื่อคำนวณ COGS, กำไรสุทธิ และ Margin % ต่อ SKU
- **Thai-Safe Exports:**
  - UTF-8 BOM `.csv` เปิดใน Microsoft Excel ภาษาไทยได้ทันทีโดยไม่เป็นภาษาต่างดาว
  - Multi-Sheet `.xlsx` (4 ชีต: `Summary_Tax_TH`, `Orders_Reconciled`, `SKU_Profit`, `FlowAccount_PEAK_Import`)

## Local Development & Tests

```bash
npm test
npm run build:dist
```

## Open-Core Model (MIT Lite + $15 Pro)

- **Free Tier:** Reconcile up to **50 orders**, interactive column mapper, 3-platform sample dataset, and UTF-8 BOM `.csv` export.
- **EcomTax Local Pro ($15 / ~฿490 One-Time):** Unlocks unlimited orders, multi-month / 3-platform merge, full SKU profit analysis, Multi-Sheet `.xlsx` export, and standalone offline HTML bundle (`EcomTax-Local-Pro.html`).

## License

MIT — see [LICENSE](./LICENSE).
