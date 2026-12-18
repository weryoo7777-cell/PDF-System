/**
 * แม่แบบ "ใบแจ้งหนี้ / Payment statement" (A4) — เลย์เอาต์ตามแบบที่ผู้ใช้ส่ง (Excel) โทนสีฟ้า + โลโก้บริษัท
 * หัว: โลโก้ | ชื่อบริษัท ไทย/อังกฤษ, ที่อยู่ ไทย/อังกฤษ, โทร → เส้นคั่น → ชื่อเอกสาร → เลขที่/วันที่ → ลูกค้า
 * → ตาราง NO. | list | amount (แถวว่างให้เขียนเพิ่ม) → TOTAL (+ จำนวนเงินตัวอักษร) → ผู้แจ้ง / ผู้จัดทำ / ผู้ตรวจ
 * ค่าที่กรอกพิมพ์เป็นสีน้ำเงินเข้ม — ช่องที่ว่างยังเป็นเส้น/แถวว่างให้เขียนเอง
 */
import { rgb, type PDFImage } from 'pdf-lib';
import { createFormKit, dots, text, widthOf, type FormKit } from './formKit';
import { thaiBahtText } from '../thaiBahtText';
import { formatThaiShortDate } from '../quotationPdf';
import { embedAnyImageInPdf } from '../pdfToolsCore';

export interface BillingItem { desc: string; amount: number }

export interface BillingNoteData {
  docNo?: string;
  /** YYYY-MM-DD */
  date?: string;
  /** YYYY-MM-DD — กำหนดชำระ (ไม่บังคับ) */
  dueDate?: string;
  customer?: { name?: string; address?: string; taxId?: string };
  items?: BillingItem[];
  note?: string;
}

/** ข้อมูลหัวเอกสารเพิ่มเติม (ภาษาอังกฤษ / โทร) — แก้ได้ในฟอร์ม */
/** หัวเอกสาร — ชื่อ/ที่อยู่ไทย/เลขผู้เสียภาษี ว่าง = ใช้ข้อมูลบริษัท (company) */
export interface BillingHeader { name?: string; address?: string; taxId?: string; nameEn?: string; addressEn?: string; phone?: string }

export const DEFAULT_BILLING_HEADER: Required<Pick<BillingHeader, 'nameEn' | 'addressEn' | 'phone'>> = {
  nameEn: 'QI SHENG CONSULTING CO.,LTD.',
  addressEn: '888/11 Moo.4, Mabyangporn, Pluakdaeng, Rayong 21140',
  phone: '083-8300888, 083-5595891',
};

/** จำนวนแถวรายการในตาราง (A4 หน้าเดียว) */
export const BILLING_MAX_ITEMS = 18;

export const billingTotalSatang = (items: BillingItem[]) =>
  items.reduce((s, it) => s + Math.round((Number(it.amount) || 0) * 100), 0);

const fmtMoney = (satang: number) => (satang / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

const C = {
  primary: rgb(0.118, 0.533, 0.784), // #1E88C8
  navy: rgb(0.09, 0.29, 0.4), //       #174A66
  tint: rgb(0.918, 0.965, 0.988), //   #EAF6FC
  border: rgb(0.55, 0.75, 0.88),
  rule: rgb(0.80, 0.89, 0.95),
  muted: rgb(0.36, 0.40, 0.45),
  white: rgb(1, 1, 1),
};

const ML = 40, MR = 595.28 - 40;

const line = (k: FormKit, x1: number, y1: number, x2: number, y2: number, color = C.rule, t = 0.6) =>
  k.page.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: t, color });

/** ค่าที่กรอก (สีน้ำเงินเข้ม) ระหว่าง x1–x2 — ยาวเกินย่อให้พอดี */
function val(k: FormKit, s: string | undefined, x1: number, x2: number, y: number, align: 'left' | 'center' | 'right' = 'left', size = 9.5) {
  const v = (s ?? '').trim();
  if (!v || x2 - x1 < 6) return;
  const w0 = widthOf(k, v, size);
  const fs = w0 > x2 - x1 - 4 ? Math.max(5.5, size * ((x2 - x1 - 4) / w0)) : size;
  const w = widthOf(k, v, fs);
  const x = align === 'right' ? x2 - 2 - w : align === 'center' ? (x1 + x2) / 2 - w / 2 : x1 + 2;
  try { k.page.drawText(v, { x, y: y + 1, size: fs, font: k.font, color: C.navy }); } catch { /* ข้าม */ }
}

async function embedImage(k: FormKit, bytes?: Uint8Array): Promise<PDFImage | null> {
  if (!bytes?.length) return null;
  try { return await embedAnyImageInPdf(k.doc, bytes); } catch { return null; }
}

export interface BillingNoteOptions {
  data?: BillingNoteData;
  company: { name: string; address?: string; taxId?: string };
  header?: BillingHeader;
  logoBytes?: Uint8Array;
  fontBytes?: Uint8Array | ArrayBuffer;
}

export async function generateBillingNotePdf(o: BillingNoteOptions): Promise<Uint8Array> {
  const d = o.data ?? {};
  const h: BillingHeader = { ...DEFAULT_BILLING_HEADER, ...Object.fromEntries(Object.entries(o.header ?? {}).filter(([, v]) => v !== undefined)) };
  const items = (d.items ?? []).filter(it => (it.desc ?? '').trim() || Number(it.amount));
  const total = billingTotalSatang(items);
  const k = await createFormKit({ title: 'ใบแจ้งหนี้ (Payment statement)', size: 9, gap: 17, margin: ML, fontBytes: o.fontBytes });
  const page = k.page;
  const logo = await embedImage(k, o.logoBytes);

  // ---------------- หัวเอกสาร ----------------
  const top = 800;
  if (logo) {
    const s = Math.min(78 / logo.width, 78 / logo.height);
    page.drawImage(logo, { x: ML, y: top - 78, width: logo.width * s, height: logo.height * s });
  }
  const cx = logo ? ML + 90 : ML;
  const coName = h.name?.trim() || o.company.name;
  const coAddr = (h.address?.trim() || o.company.address || '').replace(/\s*\n\s*/g, ' ');
  const coTax = h.taxId?.trim() || o.company.taxId || '';
  text(k, coName, cx, top - 12, { size: 13, bold: true });
  let iy = top - 27;
  const hdr: [string, number, boolean][] = [
    [h.nameEn ?? '', 10.5, true],
    [coAddr, 8.5, false],
    [h.addressEn ?? '', 8.5, false],
    [[h.phone ? `Tel : ${h.phone}` : '', coTax ? `เลขประจำตัวผู้เสียภาษี ${coTax}` : ''].filter(Boolean).join('     '), 8.5, false],
  ];
  for (const [s, size, bold] of hdr) {
    if (!s.trim()) continue;
    text(k, s, cx, iy, { size, bold });
    iy -= size + 5;
  }
  const ruleY = Math.min(top - 88, iy - 2);
  page.drawRectangle({ x: ML, y: ruleY - 1.6, width: MR - ML, height: 1.6, color: C.primary });

  // ---------------- ชื่อเอกสาร + เลขที่ / วันที่ ----------------
  let y = ruleY - 30;
  text(k, 'ใบแจ้งหนี้', (ML + MR) / 2, y, { size: 17, bold: true, align: 'center' });
  const en = 'PAYMENT STATEMENT';
  page.drawText(en, { x: (ML + MR) / 2 - widthOf(k, en, 9) / 2, y: y - 14, size: 9, font: k.font, color: C.primary });

  const rx = 400;
  const rightRow = (label: string, v: string | undefined, yy: number, size = 9.5) => {
    text(k, label, rx, yy, { size: 9, bold: true });
    const x1 = rx + 52;
    dots(k, x1, MR, yy);
    val(k, v, x1, MR, yy, 'left', size);
  };
  y -= 36;
  rightRow('เลขที่ No.', d.docNo, y, 10);
  rightRow('วันที่ Date', d.date ? formatThaiShortDate(d.date) : '', y - 17);
  if (d.dueDate) rightRow('ครบกำหนด', formatThaiShortDate(d.dueDate), y - 34);

  // ---------------- ลูกค้า ----------------
  const c = d.customer ?? {};
  text(k, 'ลูกค้า', ML, y, { size: 9.5, bold: true });
  page.drawText('Customer', { x: ML, y: y - 10, size: 7, font: k.font, color: C.muted });
  const lx1 = ML + 52, lx2 = rx - 14;
  dots(k, lx1, lx2, y); val(k, c.name, lx1, lx2, y, 'left', 10);
  const addr = (c.address ?? '').split(/\r?\n/);
  const a1 = addr[0] ?? '', a2 = addr.slice(1).join(' ');
  dots(k, lx1, lx2, y - 17); val(k, a1, lx1, lx2, y - 17, 'left', 8.5);
  dots(k, lx1, lx2, y - 34); val(k, a2 || (c.taxId ? `เลขประจำตัวผู้เสียภาษี ${c.taxId}` : ''), lx1, lx2, y - 34, 'left', 8.5);
  y -= 34;
  if (a2 && c.taxId) { y -= 17; dots(k, lx1, lx2, y); val(k, `เลขประจำตัวผู้เสียภาษี ${c.taxId}`, lx1, lx2, y, 'left', 8.5); }

  // ---------------- ตาราง NO. | list | amount ----------------
  const tTop = y - 16, headH = 22, totalH = 24;
  // คำนวณความสูงแถวอัตโนมัติให้มีพื้นที่ว่างด้านล่างพอสำหรับแถวตัวอักษร + หมายเหตุ + ลายเซ็น (ไม่ทับกันเด็ดขาด)
  const sy = 86;
  const minBelowTable = 14 + (items.length && total ? 22 : 0) + (d.note?.trim() ? 18 : 0) + 18;
  const maxTableBodyH = Math.max(180, tTop - headH - totalH - (sy + minBelowTable) - 8);
  const rowH = Math.min(19.5, maxTableBodyH / BILLING_MAX_ITEMS);
  const noW = 46, amtW = 110;
  const xNo = ML, xList = ML + noW, xAmt = MR - amtW;
  const bodyTop = tTop - headH;
  const bodyBottom = bodyTop - rowH * BILLING_MAX_ITEMS - 8;
  // กรอบ + หัวตาราง
  page.drawRectangle({ x: ML, y: tTop - headH, width: MR - ML, height: headH, color: C.primary });
  const head = (s: string, x1: number, x2: number) => {
    text(k, s, (x1 + x2) / 2, tTop - headH / 2 - 3.5, { size: 10, align: 'center', color: C.white });
  };
  head('NO.', xNo, xList); head('รายการ  /  list', xList, xAmt); head('จำนวนเงิน  /  amount', xAmt, MR);
  page.drawRectangle({ x: ML, y: bodyBottom - totalH, width: MR - ML, height: tTop - (bodyBottom - totalH), borderColor: C.border, borderWidth: 0.9 });
  line(k, xList, bodyTop, xList, bodyBottom, C.border, 0.8);
  line(k, xAmt, bodyTop, xAmt, bodyBottom - totalH, C.border, 0.8);
  // แถวจาง ๆ ให้เขียนเพิ่ม
  const rowYs: number[] = [];
  for (let i = 0; i < BILLING_MAX_ITEMS; i++) {
    const yy = bodyTop - 4 - rowH * (i + 1);
    rowYs.push(yy + 6);
    if (i < BILLING_MAX_ITEMS - 1) line(k, ML + 3, yy, MR - 3, yy, rgb(0.93, 0.96, 0.98), 0.5);
  }
  items.slice(0, BILLING_MAX_ITEMS).forEach((it, i) => {
    const yy = rowYs[i];
    val(k, String(i + 1), xNo, xList, yy, 'center');
    val(k, it.desc, xList + 4, xAmt - 4, yy, 'left');
    val(k, Number(it.amount) ? fmtMoney(Math.round(Number(it.amount) * 100)) : '', xAmt + 2, MR - 6, yy, 'right');
  });
  // TOTAL
  const tY = bodyBottom - totalH;
  line(k, ML, bodyBottom, MR, bodyBottom, C.border, 0.9);
  page.drawRectangle({ x: xAmt, y: tY + 0.5, width: MR - xAmt - 0.5, height: totalH - 1, color: C.tint });
  text(k, 'รวมทั้งสิ้น  TOTAL', (xList + xAmt) / 2, tY + totalH / 2 - 4, { size: 10.5, bold: true, align: 'center' });
  if (items.length) val(k, fmtMoney(total), xAmt + 2, MR - 6, tY + totalH / 2 - 5, 'right', 11);

  // จำนวนเงินตัวอักษร + หมายเหตุ
  let by = tY - 18;
  if (items.length && total) {
    page.drawRectangle({ x: ML, y: by - 5, width: MR - ML, height: 17, color: C.tint });
    text(k, 'ตัวอักษร', ML + 6, by, { size: 8.5, bold: true });
    val(k, `(${thaiBahtText(total)})`, ML + 50, MR - 6, by - 1, 'center', 9.5);
    by -= 22;
  }
  if (d.note?.trim()) {
    text(k, 'หมายเหตุ', ML, by, { size: 8.5, bold: true });
    val(k, d.note.replace(/\s*\n\s*/g, ' '), ML + 46, MR, by - 1, 'left', 8.5);
  }

  // ---------------- ลายมือชื่อ: ผู้แจ้ง / ผู้จัดทำ / ผู้ตรวจ ----------------
  const colW = (MR - ML) / 3;
  ['ผู้แจ้ง', 'ผู้จัดทำ', 'ผู้ตรวจ'].forEach((label, i) => {
    const x1 = ML + i * colW + 18, x2 = ML + (i + 1) * colW - 18, mid = (x1 + x2) / 2;
    dots(k, x1, x2, sy);
    text(k, '(', x1 - 4, sy - 16, { size: 9 });
    dots(k, x1 + 2, x2 - 2, sy - 16);
    text(k, ')', x2 - 1, sy - 16, { size: 9 });
    text(k, label, mid, sy - 32, { size: 9.5, bold: true, align: 'center' });
    text(k, 'วันที่ ......../......../........', mid, sy - 46, { size: 8, align: 'center' });
  });

  return await k.doc.save();
}
