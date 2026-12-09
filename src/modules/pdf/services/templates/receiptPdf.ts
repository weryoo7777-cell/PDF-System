/**
 * แม่แบบ "ใบเสร็จรับเงิน / ใบสำคัญรับเงิน" (A4) — เลย์เอาต์ตามแบบฟอร์มที่ผู้ใช้ส่ง โทนสีฟ้า + โลโก้บริษัท (เหมือนใบเสนอราคา)
 * ถ้าส่ง data มา จะพิมพ์ค่าลงช่อง (สีน้ำเงินเข้ม) และคำนวณยอดให้ — ช่องที่ว่างยังเป็นเส้นจุดให้เขียนเอง
 * เลย์เอาต์: หัว (โลโก้/บริษัท | ต้นฉบับ-สำเนา, ชื่อเอกสาร) → กล่องลูกค้า → แถวข้อมูลการขาย
 * → ตารางรายการ → หมายเหตุ | ยอดรวม → การชำระเงิน + ผู้รับเงิน | ผู้มีอำนาจลงนาม
 */
import { rgb, type PDFImage, type PDFPage } from 'pdf-lib';
import { createFormKit, dots, text, widthOf, type FormKit } from './formKit';
import { thaiBahtText } from '../thaiBahtText';
import { formatThaiShortDate } from '../quotationPdf';

export type ReceiptKind = 'receipt' | 'voucher';

export interface ReceiptItem { desc: string; qty: number; unit?: string; price: number; discount?: number }

/** ข้อมูลที่พิมพ์ลงแบบฟอร์ม (ทุกช่องไม่บังคับ — ว่าง = เส้นจุดให้เขียนเอง) */
export interface ReceiptData {
  docNo?: string;
  /** YYYY-MM-DD */
  date?: string;
  customer?: { code?: string; name?: string; address?: string; phone?: string; fax?: string; deliveryTo?: string };
  info?: { poNo?: string; terms?: string; dueDate?: string; customerLevel?: string; salesRep?: string };
  items?: ReceiptItem[];
  /** เงินมัดจำที่หัก (บาท) */
  deposit?: number;
  /** อัตราภาษีมูลค่าเพิ่ม (%) — 0 = ไม่คิด VAT */
  vatRate?: number;
  payment?: { method?: 'cash' | 'transfer' | 'cheque' | ''; bank?: string; branch?: string; chequeNo?: string; chequeDate?: string; amount?: string };
}

/** จำนวนแถวรายการที่ตารางรับได้ (ตามเลย์เอาต์ A4 นี้) */
export const RECEIPT_MAX_ITEMS = 9;

export interface ReceiptTotals { grossSatang: number; discountSatang: number; totalSatang: number; depositSatang: number; vatSatang: number; netSatang: number; lines: number[] }

/** ยอดเป็นสตางค์: จำนวนเงินต่อแถว = จำนวน × ราคา; หักส่วนลด (รวมทุกแถว) → รวมสุทธิ; หักมัดจำ; VAT คิดจากยอดหลังหักมัดจำ */
export function computeReceiptTotals(items: ReceiptItem[], deposit = 0, vatRate = 0): ReceiptTotals {
  const lines = items.map(it => Math.round(Math.round((Number(it.price) || 0) * 100) * (Number(it.qty) || 0)));
  const grossSatang = lines.reduce((a, b) => a + b, 0);
  const discountSatang = items.reduce((a, it) => a + Math.max(0, Math.round((Number(it.discount) || 0) * 100)), 0);
  const totalSatang = grossSatang - discountSatang;
  const depositSatang = Math.max(0, Math.round((Number(deposit) || 0) * 100));
  const base = totalSatang - depositSatang;
  const vatSatang = Math.round((base * (Number(vatRate) || 0)) / 100);
  return { grossSatang, discountSatang, totalSatang, depositSatang, vatSatang, netSatang: base + vatSatang, lines };
}

const fmtMoney = (satang: number) => (satang / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export interface ReceiptOptions {
  kind?: ReceiptKind;
  data?: ReceiptData;
  /** ต้นฉบับ / สำเนา */
  copy?: 'original' | 'copy';
  company: { name: string; address?: string; taxId?: string; phone?: string; email?: string; website?: string };
  logoBytes?: Uint8Array;
  fontBytes?: Uint8Array | ArrayBuffer;
}

const C = {
  primary: rgb(0.118, 0.533, 0.784), // #1E88C8
  navy: rgb(0.09, 0.29, 0.4), //       #174A66
  tint: rgb(0.918, 0.965, 0.988), //   #EAF6FC
  border: rgb(0.55, 0.75, 0.88), //    เส้นกรอบฟ้า
  rule: rgb(0.80, 0.89, 0.95), //      เส้นแบ่งในตาราง
  muted: rgb(0.36, 0.40, 0.45),
  white: rgb(1, 1, 1),
};

const ML = 36, MR = 595.28 - 36;

/** สี่เหลี่ยมมุมโค้ง (x, yTop = มุมซ้ายบน) */
function roundRect(page: PDFPage, x: number, yTop: number, w: number, h: number, r: number, o: { fill?: ReturnType<typeof rgb>; border?: ReturnType<typeof rgb>; width?: number }) {
  const p = `M ${r} 0 H ${w - r} Q ${w} 0 ${w} ${r} V ${h - r} Q ${w} ${h} ${w - r} ${h} H ${r} Q 0 ${h} 0 ${h - r} V ${r} Q 0 0 ${r} 0 Z`;
  page.drawSvgPath(p, { x, y: yTop, color: o.fill, borderColor: o.border, borderWidth: o.border ? (o.width ?? 0.9) : 0 });
}

const line = (k: FormKit, x1: number, y1: number, x2: number, y2: number, color = C.rule, t = 0.6) =>
  k.page.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: t, color });

/** พิมพ์ค่าที่กรอกลงบนเส้น (สีน้ำเงินเข้ม) ระหว่าง x1–x2 — ยาวเกินย่อขนาดให้พอดี */
function val(k: FormKit, s: string | undefined, x1: number, x2: number, y: number, align: 'left' | 'center' | 'right' = 'left', size = 9) {
  const v = (s ?? '').trim();
  if (!v || x2 - x1 < 6) return;
  const w0 = widthOf(k, v, size);
  const fs = w0 > x2 - x1 - 4 ? Math.max(5.5, size * ((x2 - x1 - 4) / w0)) : size;
  const w = widthOf(k, v, fs);
  const x = align === 'right' ? x2 - 2 - w : align === 'center' ? (x1 + x2) / 2 - w / 2 : x1 + 2;
  try { k.page.drawText(v, { x, y: y + 1, size: fs, font: k.font, color: C.navy }); } catch { /* ข้าม */ }
}

/** เครื่องหมายถูกในช่องติ๊ก */
function tick(k: FormKit, x: number, y: number) {
  k.page.drawLine({ start: { x: x + 1.5, y: y + 2.5 }, end: { x: x + 3.5, y: y + 0.2 }, thickness: 1.2, color: C.navy });
  k.page.drawLine({ start: { x: x + 3.5, y: y + 0.2 }, end: { x: x + 7.5, y: y + 6 }, thickness: 1.2, color: C.navy });
}

/** ป้ายสองภาษา: ไทย (ตัวหนา) + อังกฤษ (เล็ก) ต่อกันบรรทัดเดียว คืน x ท้ายป้าย */
function biLabel(k: FormKit, th: string, en: string, x: number, y: number, size = 8.5): number {
  text(k, th, x, y, { size, bold: true });
  const x2 = x + widthOf(k, th, size) + 3;
  text(k, `/ ${en}`, x2, y, { size: size - 1 });
  return x2 + widthOf(k, `/ ${en}`, size - 1);
}

/** หัวคอลัมน์สองบรรทัด (ไทย/อังกฤษ) กึ่งกลางช่อง สีขาวบนพื้นฟ้า */
function headCell(k: FormKit, th: string, en: string, x1: number, x2: number, yTop: number, h: number) {
  const cx = (x1 + x2) / 2;
  k.page.drawText(th, { x: cx - widthOf(k, th, 8) / 2, y: yTop - h / 2 + 1.5, size: 8, font: k.font, color: C.white });
  k.page.drawText(en, { x: cx - widthOf(k, en, 6.8) / 2, y: yTop - h / 2 - 7.5, size: 6.8, font: k.font, color: C.white });
}

function checkbox(k: FormKit, x: number, y: number) {
  k.page.drawRectangle({ x, y: y - 1.5, width: 8, height: 8, borderColor: C.navy, borderWidth: 0.7 });
}

async function embedImage(k: FormKit, bytes?: Uint8Array): Promise<PDFImage | null> {
  if (!bytes?.length) return null;
  const png = bytes[0] === 0x89 && bytes[1] === 0x50;
  try { return png ? await k.doc.embedPng(bytes) : await k.doc.embedJpg(bytes); } catch { return null; }
}

export async function generateReceiptPdf(o: ReceiptOptions): Promise<Uint8Array> {
  const kind = o.kind ?? 'receipt';
  const d = o.data ?? {};
  const items = (d.items ?? []).filter(it => (it.desc ?? '').trim() || Number(it.price) || Number(it.qty));
  const totals = items.length ? computeReceiptTotals(items, d.deposit, d.vatRate) : null;
  const title = kind === 'receipt' ? { th: 'ใบเสร็จรับเงิน', en: 'RECEIPT' } : { th: 'ใบสำคัญรับเงิน', en: 'RECEIPT VOUCHER' };
  const k = await createFormKit({ title: title.th, size: 8.5, gap: 17, margin: ML, fontBytes: o.fontBytes });
  const page = k.page;
  const logo = await embedImage(k, o.logoBytes);

  // ---------------- หัวเอกสาร ----------------
  const top = 806;
  if (logo) {
    const s = Math.min(60 / logo.width, 60 / logo.height);
    page.drawImage(logo, { x: ML, y: top - 60, width: logo.width * s, height: logo.height * s });
  }
  const cx = logo ? ML + 70 : ML;
  text(k, o.company.name, cx, top - 14, { size: 12.5, bold: true });
  let iy = top - 28;
  const info = [
    o.company.address || '',
    [o.company.phone ? `โทร ${o.company.phone}` : '', o.company.email ? `อีเมล ${o.company.email}` : ''].filter(Boolean).join('   '),
    o.company.website || '',
  ].filter(Boolean);
  for (const l of info) { text(k, l, cx, iy, { size: 8 }); iy -= 11; }

  // ต้นฉบับ/สำเนา + ชื่อเอกสาร
  const bx = 418, bw = MR - bx;
  roundRect(page, bx, top + 2, bw, 18, 4, { fill: C.primary });
  const copyLabel = o.copy === 'copy' ? 'สำเนา / COPY' : 'ต้นฉบับ / ORIGINAL';
  page.drawText(copyLabel, { x: bx + bw / 2 - widthOf(k, copyLabel, 8.5) / 2, y: top - 10.5, size: 8.5, font: k.font, color: C.white });
  roundRect(page, bx, top - 20, bw, 40, 4, { fill: C.white, border: C.primary, width: 1.1 });
  text(k, title.th, bx + bw / 2, top - 37, { size: 14, bold: true, align: 'center' });
  page.drawText(title.en, { x: bx + bw / 2 - widthOf(k, title.en, 8) / 2, y: top - 52, size: 8, font: k.font, color: C.primary });
  text(k, '(เอกสารออกเป็นชุด)  (ไม่ใช่ใบกำกับภาษี)', MR, top - 70, { size: 7.5, align: 'right' });
  if (o.company.taxId) text(k, `เลขประจำตัวผู้เสียภาษีอากร / Company Tax No. ${o.company.taxId}`, MR, top - 81, { size: 7.5, align: 'right' });

  // ---------------- กล่องลูกค้า ----------------
  const custTop = 712, custH = 112;
  roundRect(page, ML, custTop, MR - ML, custH, 6, { border: C.border });
  const rowsL: [string, string][] = [
    ['รหัสลูกค้า', 'Customer Code'], ['ชื่อลูกค้า', 'Customer Name'], ['ที่อยู่', 'Address'], ['', ''],
    ['โทรศัพท์', 'Telephone'], ['สถานที่ส่งของ', 'Delivery to'],
  ];
  const dotsEnd = 390;
  const c = d.customer ?? {};
  // ที่อยู่ 2 บรรทัด: แยกตามขึ้นบรรทัดใหม่ (ถ้ามี) ไม่งั้นทั้งหมดอยู่บรรทัดแรก
  const addr = (c.address ?? '').split(/\r?\n/);
  const addrLines = [addr[0] ?? '', addr.slice(1).join(' ')];
  const rowVals = [c.code, c.name, addrLines[0], addrLines[1], c.phone, c.deliveryTo];
  rowsL.forEach(([th, en], i) => {
    const y = custTop - 18 - i * 17;
    if (!th) { dots(k, ML + 70, dotsEnd, y); val(k, rowVals[i], ML + 70, dotsEnd, y); return; }
    const x = biLabel(k, th, en, ML + 8, y);
    if (th === 'โทรศัพท์') {
      dots(k, x + 4, 230, y);
      val(k, c.phone, x + 4, 230, y);
      const fx = biLabel(k, 'แฟกซ์', 'Fax', 236, y);
      dots(k, fx + 4, dotsEnd, y);
      val(k, c.fax, fx + 4, dotsEnd, y);
    } else { dots(k, x + 4, dotsEnd, y); val(k, rowVals[i], x + 4, dotsEnd, y); }
  });
  line(k, 402, custTop - 6, 402, custTop - custH + 6, C.rule);
  [['เลขที่', 'No.', d.docNo], ['วันที่', 'Date', d.date ? formatThaiShortDate(d.date) : '']].forEach(([th, en, v], i) => {
    const y = custTop - 18 - i * 17;
    const x = biLabel(k, th!, en!, 410, y);
    dots(k, x + 4, MR - 8, y);
    val(k, v, x + 4, MR - 8, y, 'left', i === 0 ? 10 : 9);
  });

  // ---------------- แถวข้อมูลการขาย ----------------
  const infoTop = custTop - custH - 8, headH = 24, valH = 20;
  const infoCols: [string, string][] = [
    ['เลขที่ใบสั่งซื้อลูกค้า', 'P.O. No.'], ['เงื่อนไขการชำระเงิน', 'Terms of Payment'], ['วันครบกำหนด', 'Due Date'],
    ['ระดับลูกค้า', 'Customer Level'], ['พนักงานขาย', 'Sales Representative'],
  ];
  const iw = (MR - ML) / infoCols.length;
  roundRect(page, ML, infoTop, MR - ML, headH + valH, 4, { border: C.border });
  page.drawRectangle({ x: ML + 0.5, y: infoTop - headH, width: MR - ML - 1, height: headH - 0.5, color: C.primary });
  infoCols.forEach(([th, en], i) => {
    headCell(k, th, en, ML + i * iw, ML + (i + 1) * iw, infoTop, headH);
    if (i > 0) line(k, ML + i * iw, infoTop - headH, ML + i * iw, infoTop - headH - valH, C.rule);
  });
  const inf = d.info ?? {};
  [inf.poNo, inf.terms, inf.dueDate ? formatThaiShortDate(inf.dueDate) : '', inf.customerLevel, inf.salesRep]
    .forEach((v, i) => val(k, v, ML + i * iw, ML + (i + 1) * iw, infoTop - headH - valH / 2 - 4, 'center'));

  // ---------------- ตารางรายการ ----------------
  const tTop = infoTop - headH - valH - 8, tHead = 26, tBottom = 300;
  const cols: [string, string, number][] = [
    ['ลำดับ', 'Item', 30], ['รายละเอียด', 'Description', 220], ['จำนวน', 'Quantity', 44], ['หน่วย', 'Unit', 40],
    ['ราคา/หน่วย', 'Unit Price', 62], ['ส่วนลด', 'Discount', 50], ['จำนวนเงิน', 'Amount', 0],
  ];
  const used = cols.reduce((s, c) => s + c[2], 0);
  cols[cols.length - 1][2] = MR - ML - used;
  roundRect(page, ML, tTop, MR - ML, tTop - tBottom, 4, { border: C.border });
  page.drawRectangle({ x: ML + 0.5, y: tTop - tHead, width: MR - ML - 1, height: tHead - 0.5, color: C.primary });
  let x = ML;
  cols.forEach(([th, en, w], i) => {
    headCell(k, th, en, x, x + w, tTop, tHead);
    if (i > 0) line(k, x, tTop - tHead, x, tBottom, C.rule);
    x += w;
  });
  // เส้นบรรทัดจาง ๆ ให้เขียนรายการ
  const rowYs: number[] = [];
  for (let y = tTop - tHead - 20; y > tBottom + 22; y -= 20) { line(k, ML + 4, y, MR - 4, y, rgb(0.93, 0.96, 0.98), 0.5); rowYs.push(y); }
  // รายการที่กรอก: 1 แถวต่อรายการ (เกินจำนวนแถวที่มี ตัดออก — ฟอร์มแจ้งเตือนผู้ใช้แล้ว)
  const colX: number[] = [];
  { let cx2 = ML; for (const cdef of cols) { colX.push(cx2); cx2 += cdef[2]; } colX.push(MR); }
  items.slice(0, rowYs.length).forEach((it, i) => {
    const y = rowYs[i] + 6;
    const cell = (ci: number, v: string, align: 'left' | 'center' | 'right') => val(k, v, colX[ci] + 2, colX[ci + 1] - 2, y, align);
    cell(0, String(i + 1), 'center');
    cell(1, it.desc, 'left');
    cell(2, Number(it.qty) ? String(it.qty) : '', 'center');
    cell(3, it.unit ?? '', 'center');
    cell(4, Number(it.price) ? fmtMoney(Math.round(Number(it.price) * 100)) : '', 'right');
    cell(5, Number(it.discount) ? fmtMoney(Math.round(Number(it.discount) * 100)) : '', 'right');
    cell(6, totals ? fmtMoney(totals.lines[i]) : '', 'right');
  });
  text(k, 'ผิด ตก ยกเว้น  E. & O.E.', ML + cols[0][2] + 8, tBottom + 8, { size: 7.5 });

  // ---------------- หมายเหตุ | ยอดรวม ----------------
  const rTop = tBottom - 8, rH = 92, sumX = 370;
  roundRect(page, ML, rTop, sumX - ML - 6, rH, 4, { border: C.border });
  text(k, 'หมายเหตุ', ML + 8, rTop - 14, { size: 8.5, bold: true });
  text(k, 'Remark', ML + 8, rTop - 25, { size: 7 });
  const payee = o.company.name || 'บริษัท';
  const notes = [
    '1. สินค้าได้รับไว้ถูกต้องในสภาพเรียบร้อย หากมีปัญหาโปรดแจ้งภายใน 7 วัน',
    `2. ${title.th}นี้จะสมบูรณ์เมื่อมีลายมือชื่อผู้รับเงินและผู้มีอำนาจลงนาม`,
    `3. การชำระด้วยเช็ค โปรดสั่งจ่าย "${payee}"`,
    '    ขีดคร่อม "A/C PAYEE ONLY" และขีดฆ่า "หรือผู้ถือ"',
  ];
  notes.forEach((n, i) => text(k, n, ML + 52, rTop - 14 - i * 12, { size: 7 }));
  const sumRows: [string, string][] = [
    ['หัก ส่วนลด', 'Discount'], ['รวมเงินสุทธิ', 'Total Amount'], ['หัก เงินมัดจำ', 'Deposit'],
    ['ภาษีมูลค่าเพิ่ม', 'VAT'], ['รวมทั้งสิ้น', 'Net Total'],
  ];
  const sh = rH / sumRows.length, labW = 96;
  roundRect(page, sumX, rTop, MR - sumX, rH, 4, { border: C.border });
  sumRows.forEach(([th, en], i) => {
    const y = rTop - i * sh;
    const last = i === sumRows.length - 1;
    page.drawRectangle({ x: sumX + 0.5, y: y - sh + 0.5, width: labW, height: sh - 1, color: last ? C.primary : C.tint });
    if (last) {
      page.drawText(th, { x: sumX + 6, y: y - sh / 2 - 2.5, size: 8.5, font: k.font, color: C.white });
      page.drawText(`/ ${en}`, { x: sumX + 8 + widthOf(k, th, 8.5), y: y - sh / 2 - 2.5, size: 7.5, font: k.font, color: C.white });
    } else biLabel(k, th, en, sumX + 6, y - sh / 2 - 2.5, 8);
    if (i > 0) line(k, sumX, y, MR, y, C.rule);
  });
  line(k, sumX + labW, rTop, sumX + labW, rTop - rH, C.rule);
  if (totals) {
    [totals.discountSatang, totals.totalSatang, totals.depositSatang, totals.vatSatang, totals.netSatang].forEach((v, i) =>
      val(k, fmtMoney(v), sumX + labW, MR - 4, rTop - i * sh - sh / 2 - 3.5, 'right', i === 4 ? 10 : 9));
    // จำนวนเงินเป็นตัวอักษร (ล่างกล่องหมายเหตุ)
    const wy = rTop - rH + 9;
    page.drawRectangle({ x: ML + 4, y: wy - 5, width: sumX - ML - 14, height: 16, color: C.tint });
    text(k, 'ตัวอักษร', ML + 8, wy, { size: 7.5, bold: true });
    val(k, `(${thaiBahtText(totals.netSatang)})`, ML + 46, sumX - 12, wy - 1, 'center', 9);
  }

  // ---------------- การชำระเงิน | ผู้มีอำนาจลงนาม ----------------
  const bTop = rTop - rH - 8, bBottom = 52;
  roundRect(page, ML, bTop, sumX - ML - 6, bTop - bBottom, 4, { border: C.border });
  biLabel(k, 'ได้รับชำระเงินโดย', 'Payment by', ML + 8, bTop - 15);
  let py = bTop - 32;
  const pm = d.payment ?? {};
  checkbox(k, ML + 10, py); biLabel(k, 'เงินสด', 'Cash', ML + 23, py, 8);
  if (pm.method === 'cash') tick(k, ML + 10, py);
  checkbox(k, ML + 120, py); biLabel(k, 'โอนเงิน', 'Transfer', ML + 133, py, 8);
  if (pm.method === 'transfer') tick(k, ML + 120, py);
  py -= 17;
  checkbox(k, ML + 10, py);
  if (pm.method === 'cheque') tick(k, ML + 10, py);
  let px = biLabel(k, 'เช็คธนาคาร', 'Cheque Bank', ML + 23, py, 8);
  dots(k, px + 4, ML + 200, py);
  val(k, pm.bank, px + 4, ML + 200, py, 'left', 8.5);
  px = biLabel(k, 'สาขา', 'Branch', ML + 206, py, 8);
  dots(k, px + 4, sumX - 16, py);
  val(k, pm.branch, px + 4, sumX - 16, py, 'left', 8.5);
  py -= 17;
  px = biLabel(k, 'เลขที่', 'No.', ML + 23, py, 8);
  dots(k, px + 4, ML + 150, py);
  val(k, pm.chequeNo, px + 4, ML + 150, py, 'left', 8.5);
  px = biLabel(k, 'ลงวันที่', 'Date', ML + 156, py, 8);
  dots(k, px + 4, sumX - 16, py);
  val(k, pm.chequeDate ? formatThaiShortDate(pm.chequeDate) : '', px + 4, sumX - 16, py, 'left', 8.5);
  py -= 17;
  px = biLabel(k, 'จำนวนเงิน', 'Amount', ML + 23, py, 8);
  dots(k, px + 4, sumX - 40, py);
  val(k, pm.amount, px + 4, sumX - 40, py, 'right', 9);
  text(k, 'บาท', sumX - 34, py, { size: 8 });
  py -= 14;
  text(k, `${title.th}นี้จะสมบูรณ์ต่อเมื่อเรียกเก็บเงินตามเช็คได้แล้ว และมีลายมือชื่อผู้รับเงินและผู้มีอำนาจลงนาม`, ML + 8, py, { size: 6.5 });
  py -= 9;
  page.drawText('This receipt is valid only after the cheque has been honoured and signed by the collector and authorized person.', { x: ML + 8, y: py, size: 6, font: k.font, color: C.muted });
  // ผู้รับเงิน / วันที่
  const sy = bBottom + 22;
  dots(k, ML + 14, ML + 150, sy);
  text(k, 'ผู้รับเงิน / COLLECTOR', ML + 82, sy - 12, { size: 7.5, align: 'center' });
  dots(k, ML + 184, sumX - 20, sy);
  text(k, 'วันที่ / DATE', (ML + 184 + sumX - 20) / 2, sy - 12, { size: 7.5, align: 'center' });

  roundRect(page, sumX, bTop, MR - sumX, bTop - bBottom, 4, { border: C.border });
  const rcx = (sumX + MR) / 2;
  text(k, 'ในนาม', rcx, bTop - 16, { size: 8, align: 'center' });
  const nameSize = widthOf(k, payee, 9) > MR - sumX - 16 ? 7.5 : 9;
  text(k, payee, rcx, bTop - 29, { size: nameSize, bold: true, align: 'center' });
  dots(k, sumX + 18, MR - 18, sy);
  text(k, 'ผู้มีอำนาจลงนาม', rcx, sy - 12, { size: 7.5, align: 'center' });
  page.drawText('AUTHORIZED SIGNATURE', { x: rcx - widthOf(k, 'AUTHORIZED SIGNATURE', 6.5) / 2, y: sy - 21, size: 6.5, font: k.font, color: C.muted });

  return await k.doc.save();
}
