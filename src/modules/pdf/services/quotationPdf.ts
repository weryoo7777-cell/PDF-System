/**
 * สร้างใบเสนอราคา (A4) — รูปแบบตามแบบฟอร์มที่ผู้ใช้ส่งมา โทนสีฟ้าตามโลโก้ QISHENG
 *
 * ส่วนของเอกสาร: หัว (โลโก้ + ข้อมูลบริษัท | ต้นฉบับ/ใบเสนอราคา/เลขที่) → ข้อมูลลูกค้า | ผู้ขาย/วันที่
 * → ตารางรายการ (ชื่อ + รายละเอียดหลายบรรทัด, จำนวน, หน่วย, ราคา/หน่วย, ส่วนลด, ยอดรวม)
 * → ช่องทางชำระเงิน (QR พร้อมเพย์) | สรุปยอด → หมายเหตุ → ลายเซ็นผู้สั่งซื้อ/ผู้อนุมัติ → เลขหน้า
 * รายการยาวเกินหน้าจะขึ้นหน้าใหม่ (ยึดหัวเอกสาร + ข้อมูลลูกค้า/ผู้ขาย + หัวตาราง ซ้ำทุกหน้า) ส่วนสรุป/ลายเซ็นอยู่ท้ายหน้าสุดท้าย
 * เงินคำนวณเป็นสตางค์ (จำนวนเต็ม) ทั้งหมด
 */
import {
  PDFDocument, rgb, pushGraphicsState, popGraphicsState, setTextRenderingMode, TextRenderingMode, setLineWidth, setStrokingColor,
  type PDFFont, type PDFPage, type PDFImage,
} from 'pdf-lib';
import QRCode from 'qrcode';
import { loadSarabunFontBytes } from './pdfToolsCore';

// ---------------------------------------------------------------------------
// ข้อมูล
// ---------------------------------------------------------------------------

export interface QuotationItem {
  /** ชื่อสินค้า/บริการ (บรรทัดแรก) */
  name: string;
  /** รายละเอียดเพิ่มเติม หลายบรรทัด (คั่นด้วยขึ้นบรรทัดใหม่) */
  details?: string;
  qty: number;
  unit?: string;
  /** ราคาต่อหน่วย (บาท) */
  price: number;
  /** ส่วนลดของรายการนี้ (บาท) */
  discount?: number;
}

export interface QuotationData {
  quoteNo: string;
  /** วันที่ออก (YYYY-MM-DD) */
  date: string;
  /** วันที่ครบกำหนด (YYYY-MM-DD) */
  dueDate?: string;
  /** ข้อความมุมขวาบน เช่น "ต้นฉบับ (เอกสารออกเป็นชุด)" */
  copyLabel?: string;
  company: {
    name: string; address?: string; phone?: string; email?: string; website?: string;
    /** เลขประจำตัวผู้เสียภาษี (+ สาขา) เช่น "0-0000-00000-00-0 (สำนักงานใหญ่)" */
    taxId?: string;
    line?: string;
  };
  customer: { name: string; company?: string; companyPhone?: string; address?: string; taxId?: string; phone?: string; email?: string };
  seller?: { name?: string; phone?: string; email?: string; line?: string };
  projectName?: string;
  reference?: string;
  /** เงื่อนไขชำระ เช่น "โอนชำระก่อนส่งสินค้า" */
  paymentTerms?: string;
  items: QuotationItem[];
  /** อัตราภาษีมูลค่าเพิ่ม (%) — ค่าเริ่มต้น 7 */
  vatRate?: number;
  payment?: { bank?: string; accountNo?: string; accountName?: string; promptPayId?: string };
  notes?: string;
  approverName?: string;
  /** รูปโลโก้ (PNG หรือ JPEG) */
  logoBytes?: Uint8Array;
}

/** รูปแบบเดิม (ก่อนปรับแบบฟอร์ม) — ยังรับได้ */
interface LegacyQuotation { quoteNo: string; customerName: string; date: string; items: Array<{ desc: string; qty: number; price: number }> }

export interface QuotationTotals {
  subtotalSatang: number;
  vatSatang: number;
  grandTotalSatang: number;
  /** ยอดสุทธิ (เท่ากับยอดรวมทั้งสิ้น) */
  netSatang: number;
  lines: { lineSatang: number; discountSatang: number }[];
}

/** คำนวณยอดเป็นสตางค์: ยอดรายการ = จำนวน × ราคา − ส่วนลด (ไม่ติดลบ), VAT ปัดครึ่งขึ้นเป็นสตางค์ */
export function computeQuotationTotals(items: QuotationItem[], vatRate = 7): QuotationTotals {
  const lines = items.map(it => {
    const unit = Math.round((Number(it.price) || 0) * 100);
    const gross = Math.round(unit * (Number(it.qty) || 0));
    const discountSatang = Math.max(0, Math.round((Number(it.discount) || 0) * 100));
    return { lineSatang: Math.max(0, gross - discountSatang), discountSatang };
  });
  const subtotalSatang = lines.reduce((s, l) => s + l.lineSatang, 0);
  const vatSatang = Math.round((subtotalSatang * vatRate) / 100);
  const grandTotalSatang = subtotalSatang + vatSatang;
  return { subtotalSatang, vatSatang, grandTotalSatang, netSatang: grandTotalSatang, lines };
}

// ---------------------------------------------------------------------------
// QR พร้อมเพย์ (EMVCo / Thai QR Payment)
// ---------------------------------------------------------------------------

const tlv = (id: string, value: string) => `${id}${String(value.length).padStart(2, '0')}${value}`;

function crc16ccitt(s: string): string {
  let crc = 0xffff;
  for (let i = 0; i < s.length; i++) {
    crc ^= s.charCodeAt(i) << 8;
    for (let b = 0; b < 8; b++) crc = crc & 0x8000 ? ((crc << 1) ^ 0x1021) & 0xffff : (crc << 1) & 0xffff;
  }
  return crc.toString(16).toUpperCase().padStart(4, '0');
}

/**
 * ข้อมูล QR พร้อมเพย์ — รับเบอร์มือถือ (10 หลัก), เลขประจำตัวผู้เสียภาษี/บัตรประชาชน (13 หลัก) หรือ e-Wallet (15 หลัก)
 * คืน null ถ้ารูปแบบไม่ถูกต้อง
 */
export function buildPromptPayPayload(id: string, amountBaht?: number): string | null {
  const digits = (id || '').replace(/\D/g, '');
  let target: string;
  if (digits.length === 10 && digits.startsWith('0')) target = tlv('01', `0066${digits.slice(1)}`);
  else if (digits.length === 11 && digits.startsWith('66')) target = tlv('01', `0066${digits.slice(2)}`);
  else if (digits.length === 13) target = tlv('02', digits);
  else if (digits.length === 15) target = tlv('03', digits);
  else return null;
  const hasAmount = amountBaht !== undefined && Number.isFinite(amountBaht) && amountBaht > 0;
  let payload = tlv('00', '01') + tlv('01', hasAmount ? '12' : '11')
    + tlv('29', tlv('00', 'A000000677010111') + target)
    + tlv('58', 'TH') + tlv('53', '764')
    + (hasAmount ? tlv('54', amountBaht!.toFixed(2)) : '')
    + '6304';
  payload += crc16ccitt(payload);
  return payload;
}

// ---------------------------------------------------------------------------
// รูปแบบตัวเลข / วันที่ไทย
// ---------------------------------------------------------------------------

const TH_MONTHS = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];

/** "2025-10-10" → "10 ต.ค. 2568" (ไม่ถูกต้อง → คืนค่าเดิม) */
export function formatThaiShortDate(iso?: string): string {
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(iso || '');
  if (!m) return iso || '';
  return `${Number(m[3])} ${TH_MONTHS[Number(m[2]) - 1] ?? ''} ${Number(m[1]) + 543}`;
}

const fmtMoney = (satang: number) => (satang / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtQty = (q: number) => (Number.isInteger(q) ? String(q) : q.toLocaleString('en-US', { maximumFractionDigits: 3 }));

// ---------------------------------------------------------------------------
// สี (จากโลโก้: น้ำเงินเข้ม + ฟ้า)
// ---------------------------------------------------------------------------

const C = {
  primary: rgb(0.118, 0.533, 0.784), // #1E88C8 หัวเรื่อง / แถบหัวตาราง
  navy: rgb(0.09, 0.29, 0.4), //       #174A66 ชื่อบริษัท / ยอดสุทธิ
  sky: rgb(0.40, 0.78, 0.93), //       #66C7ED เส้นเน้น
  tint: rgb(0.918, 0.965, 0.988), //   #EAF6FC พื้นแถวยอดสุทธิ / หัวการ์ด / ช่องป้าย
  cardBorder: rgb(0.80, 0.89, 0.95), // #CCE3F2 กรอบการ์ดลูกค้า
  text: rgb(0.13, 0.15, 0.18),
  muted: rgb(0.36, 0.40, 0.45),
  line: rgb(0.86, 0.89, 0.92),
  white: rgb(1, 1, 1),
};

// ---------------------------------------------------------------------------
// วาดข้อความ
// ---------------------------------------------------------------------------

interface Ctx { font: PDFFont; thai: boolean }

const widthOf = (ctx: Ctx, text: string, size: number) => {
  try { return ctx.font.widthOfTextAtSize(text, size); } catch { return text.length * size * 0.5; }
};

function draw(page: PDFPage, ctx: Ctx, text: string, x: number, y: number, size: number, opts: { color?: ReturnType<typeof rgb>; bold?: boolean; align?: 'left' | 'right' | 'center' } = {}) {
  if (!text) return;
  const w = widthOf(ctx, text, size);
  const left = opts.align === 'right' ? x - w : opts.align === 'center' ? x - w / 2 : x;
  const color = opts.color ?? C.text;
  const put = () => {
    try { page.drawText(text, { x: left, y, size, font: ctx.font, color }); }
    catch { try { page.drawText(text.replace(/[^\x20-\x7E]/g, '?'), { x: left, y, size, font: ctx.font, color }); } catch { /* ข้าม */ } }
  };
  if (!opts.bold) { put(); return; }
  // มีแค่ Sarabun Regular — ตัวหนาใช้โหมด "เติม + เส้นขอบ" (Tr 2) สีเดียวกัน
  // วาดครั้งเดียว ข้อความจึงคัดลอก/ค้นหาได้ปกติ (ไม่ซ้ำ)
  page.pushOperators(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.FillAndOutline), setLineWidth(size * 0.035), setStrokingColor(color));
  put();
  page.pushOperators(popGraphicsState());
}

/** แบ่งเป็นคำไทย (Intl.Segmenter) — ใช้เฉพาะช่วงที่ไม่มีช่องว่างแต่ยาวเกินบรรทัด */
function thaiWords(s: string): string[] {
  try { return [...new (Intl as any).Segmenter('th', { granularity: 'word' }).segment(s)].map((x: any) => x.segment); }
  catch { return [...s]; }
}

/** ตัดข้อความให้พอดีความกว้าง — ตัดที่ช่องว่างก่อน ช่วงที่ยาวเกินบรรทัดจึงตัดตามคำไทย */
function wrap(ctx: Ctx, text: string, size: number, maxWidth: number): string[] {
  const out: string[] = [];
  for (const para of (text || '').split(/\r?\n/)) {
    if (!para.trim()) { out.push(''); continue; }
    const words = para.split(/(\s+)/).filter(Boolean)
      .flatMap(tok => (/\S/.test(tok) && widthOf(ctx, tok, size) > maxWidth ? thaiWords(tok) : [tok]));
    let line = '';
    for (const w of words) {
      const next = line + w;
      if (widthOf(ctx, next, size) <= maxWidth || !line) { line = next; continue; }
      out.push(line.trimEnd());
      line = w.trimStart();
    }
    // คำเดียวยาวเกินบรรทัด → ตัดทีละตัวอักษร
    while (widthOf(ctx, line, size) > maxWidth && line.length > 1) {
      let cut = line.length - 1;
      while (cut > 1 && widthOf(ctx, line.slice(0, cut), size) > maxWidth) cut--;
      out.push(line.slice(0, cut));
      line = line.slice(cut);
    }
    out.push(line);
  }
  return out;
}

// ---------------------------------------------------------------------------
// เลย์เอาต์
// ---------------------------------------------------------------------------

const PAGE_W = 595.28, PAGE_H = 841.89;
const ML = 40, MR = PAGE_W - 40;
/** คอลัมน์ตาราง: ขอบซ้าย/ขวา และตำแหน่งวางข้อความ */
const COL = {
  no: { x1: ML, x2: 78, at: 59, align: 'center' as const, label: 'ลำดับ' },
  name: { x1: 78, x2: 298, at: 86, align: 'left' as const, label: 'รายการสินค้า' },
  qty: { x1: 298, x2: 342, at: 320, align: 'center' as const, label: 'จำนวน' },
  unit: { x1: 342, x2: 386, at: 364, align: 'center' as const, label: 'หน่วย' },
  price: { x1: 386, x2: 456, at: 450, align: 'right' as const, label: 'ราคา/หน่วย' },
  disc: { x1: 456, x2: 500, at: 478, align: 'center' as const, label: 'ส่วนลด' },
  total: { x1: 500, x2: MR, at: MR - 6, align: 'right' as const, label: 'ยอดรวม' },
};
const ROW_LINE = 13;
const BOTTOM_LIMIT = 50;
/** ส่วนท้าย (ลายเซ็น) เริ่มต่ำกว่าตารางได้ — เหนือเลขหน้าเล็กน้อย */
const FOOTER_BOTTOM = 36;

function normalize(q: QuotationData | LegacyQuotation): QuotationData {
  if ('company' in q && q.company) return q as QuotationData;
  const l = q as LegacyQuotation;
  return {
    quoteNo: l.quoteNo, date: l.date,
    company: { name: '' },
    customer: { name: l.customerName },
    items: (l.items || []).map(it => ({ name: it.desc, qty: it.qty, price: it.price })),
  };
}

async function embedLogo(doc: PDFDocument, bytes?: Uint8Array): Promise<PDFImage | null> {
  if (!bytes?.length) return null;
  const isPng = bytes[0] === 0x89 && bytes[1] === 0x50;
  try { return isPng ? await doc.embedPng(bytes) : await doc.embedJpg(bytes); }
  catch { try { return isPng ? await doc.embedJpg(bytes) : await doc.embedPng(bytes); } catch { return null; } }
}

async function qrPng(payload: string): Promise<Uint8Array> {
  const url = await QRCode.toDataURL(payload, { errorCorrectionLevel: 'M', margin: 1, width: 360, color: { dark: '#0F2A3A', light: '#FFFFFF' } });
  const b64 = url.split(',')[1];
  return Uint8Array.from(atob(b64), ch => ch.charCodeAt(0));
}

/**
 * สี่เหลี่ยมมุมโค้ง — (x, yTop) คือมุมซ้ายบนใน user space; topOnly = โค้งเฉพาะมุมบน (ใช้กับหัวการ์ด)
 */
function roundRect(page: PDFPage, x: number, yTop: number, w: number, h: number, r: number,
  o: { fill?: ReturnType<typeof rgb>; border?: ReturnType<typeof rgb>; topOnly?: boolean }) {
  // drawSvgPath: แกน y ของ path ชี้ลง เริ่มที่ (x, yTop)
  const br = o.topOnly ? 0 : r;
  const path = `M ${r} 0 H ${w - r} Q ${w} 0 ${w} ${r} V ${h - br} Q ${w} ${h} ${w - br} ${h} H ${br} Q 0 ${h} 0 ${h - br} V ${r} Q 0 0 ${r} 0 Z`;
  page.drawSvgPath(path, { x, y: yTop, color: o.fill, borderColor: o.border, borderWidth: o.border ? 0.8 : 0 });
}

/** วาดรูปให้พอดีกรอบ (คงสัดส่วน) กึ่งกลางกรอบ */
function drawImageFit(page: PDFPage, img: PDFImage, x: number, y: number, w: number, h: number) {
  const s = Math.min(w / img.width, h / img.height);
  const dw = img.width * s, dh = img.height * s;
  page.drawImage(img, { x: x + (w - dw) / 2, y: y + (h - dh) / 2, width: dw, height: dh });
}

export async function generateQuotationPdf(input: QuotationData | LegacyQuotation, opts: { fontBytes?: Uint8Array | ArrayBuffer } = {}): Promise<Uint8Array> {
  const q = normalize(input);
  const doc = await PDFDocument.create();
  doc.setTitle(`ใบเสนอราคา ${q.quoteNo || ''}`.trim());
  doc.setCreator('QS PDF Studio');

  let font: PDFFont;
  let thai = false;
  try {
    const fb = opts.fontBytes ?? (await loadSarabunFontBytes());
    if (!fb) throw new Error('no font');
    const fontkit = await import('@pdf-lib/fontkit');
    doc.registerFontkit((fontkit as any).default || fontkit);
    font = await doc.embedFont(fb instanceof Uint8Array ? fb : new Uint8Array(fb), { subset: true });
    thai = true;
  } catch {
    const { StandardFonts } = await import('pdf-lib');
    font = await doc.embedFont(StandardFonts.Helvetica);
  }
  const ctx: Ctx = { font, thai };
  const logo = await embedLogo(doc, q.logoBytes);
  const vatRate = q.vatRate ?? 7;
  const totals = computeQuotationTotals(q.items, vatRate);

  const pages: PDFPage[] = [];
  const newPage = () => { const p = doc.addPage([PAGE_W, PAGE_H]); pages.push(p); return p; };

  // ---------------- หัวเอกสาร (ยึดแสดงเต็มรูปแบบทุกหน้า) ----------------
  /**
   * หัวเอกสาร: โลโก้ + ชื่อบริษัทตัวใหญ่ + ที่อยู่ / เลขผู้เสียภาษี / ติดต่อ | "ใบเสนอราคา" ตัวใหญ่ + "ต้นฉบับ" ใต้
   * ปิดด้วยเส้นหนาสีหลักเต็มความกว้าง
   */
  const drawFullHeader = (page: PDFPage): number => {
    const top = PAGE_H - 36;
    if (logo) drawImageFit(page, logo, ML, top - 64, 64, 64);
    const cx = logo ? ML + 76 : ML;
    const infoWidth = 330 - (cx - ML);
    let y = top - 16;
    const nameLines = wrap(ctx, q.company.name, 16, infoWidth + 40);
    nameLines.forEach((l, k) => draw(page, ctx, l, cx, y - k * 19, 16, { bold: true, color: C.navy }));
    y -= 19 * nameLines.length - 2;
    const contact = [
      q.company.phone ? `โทร ${q.company.phone}` : '',
      q.company.line ? `LINE: ${q.company.line}` : '',
      q.company.email ? `อีเมล ${q.company.email}` : '',
    ].filter(Boolean).join('     ');
    const info: string[] = [
      ...wrap(ctx, q.company.address || '', 9.5, infoWidth),
      ...(q.company.taxId ? wrap(ctx, `เลขประจำตัวผู้เสียภาษี ${q.company.taxId}`, 9.5, infoWidth + 40) : []),
      ...(contact ? wrap(ctx, contact, 9.5, infoWidth + 40) : []),
      ...(q.company.website ? [`เว็บไซต์ ${q.company.website}`] : []),
    ].filter(Boolean);
    for (const l of info) { draw(page, ctx, l, cx, y, 9.5, { color: C.text }); y -= 13; }
    draw(page, ctx, 'ใบเสนอราคา', MR, top - 26, 28, { align: 'right', bold: true, color: C.primary });
    // เลขที่ใบเสนอราคาอยู่ใต้หัวเรื่อง แล้วตามด้วย "ต้นฉบับ"
    draw(page, ctx, q.quoteNo || '', MR, top - 50, 15, { align: 'right', bold: true, color: C.primary });
    draw(page, ctx, q.copyLabel ?? 'ต้นฉบับ', MR, top - 66, 9, { align: 'right', color: C.muted });
    const bottom = Math.min(y + 4, top - 76) - 8;
    page.drawRectangle({ x: ML, y: bottom - 1.25, width: MR - ML, height: 2.5, color: C.primary });
    return bottom - 1.25;
  };

  // ---------------- ข้อมูลลูกค้า | ผู้ขาย ----------------
  /**
   * ซ้าย: การ์ด "ลูกค้า" (กรอบมุมโค้ง หัวการ์ดพื้นสีอ่อน) — ชื่อบริษัท/ลูกค้าตัวหนา, ที่อยู่, เลขผู้เสียภาษี + โทร, ผู้ติดต่อ
   * ขวา: ตารางป้าย/ค่า (ช่องป้ายพื้นสีอ่อน) — วันที่, ยืนราคาถึง, เงื่อนไขชำระ, ผู้เสนอราคา, ข้อมูลติดต่อผู้ขาย, เลขที่อ้างอิง
   */
  const drawParties = (page: PDFPage, startY: number): number => {
    const top = startY - 14;
    // ---- การ์ดลูกค้า ----
    const cardX = ML, cardW = 296, pad = 9, barH = 22;
    const hasCompany = Boolean(q.customer.company?.trim());
    const title = q.customer.company?.trim() || q.customer.name?.trim() || '-';
    const companyMetaLine = [
      q.customer.taxId?.trim() ? `เลขผู้เสียภาษี ${q.customer.taxId.trim()}` : '',
      q.customer.companyPhone?.trim() ? `โทร ${q.customer.companyPhone.trim()}` : '',
    ].filter(Boolean).join('  ');
    const contactPersonLine = hasCompany
      ? [
        q.customer.name?.trim() ? `ติดต่อ ${q.customer.name.trim()}` : '',
        q.customer.phone?.trim() ? `โทร ${q.customer.phone.trim()}` : '',
      ].filter(Boolean).join('  ')
      : (q.customer.phone?.trim() ? `โทร ${q.customer.phone.trim()}` : '');
    const customerEmailLine = q.customer.email?.trim() ? `อีเมล ${q.customer.email.trim()}` : '';
    const body: { text: string; bold?: boolean; size: number }[] = [
      ...wrap(ctx, title, 11.5, cardW - pad * 2).map(t => ({ text: t, bold: true, size: 11.5 })),
      ...wrap(ctx, q.customer.address || '', 9.5, cardW - pad * 2).filter(Boolean).map(t => ({ text: t, size: 9.5 })),
      ...(companyMetaLine ? wrap(ctx, companyMetaLine, 9.5, cardW - pad * 2).map(t => ({ text: t, size: 9.5 })) : []),
      ...(contactPersonLine ? wrap(ctx, contactPersonLine, 9.5, cardW - pad * 2).map(t => ({ text: t, size: 9.5 })) : []),
      ...(customerEmailLine ? wrap(ctx, customerEmailLine, 9.5, cardW - pad * 2).map(t => ({ text: t, size: 9.5 })) : []),
    ];
    const lineH = (s: number) => (s > 10 ? 16 : 13.5);
    const cardH = barH + pad + body.reduce((s, b) => s + lineH(b.size), 0) + 4;

    // ---- ตารางขวา ----
    const tX = 345, tW = MR - tX, labelW = 74, valW = tW - labelW - 12, lineStep = 13;
    const sellerContacts = [
      q.seller?.phone?.trim() ? `โทร ${q.seller.phone.trim()}` : '',
      q.seller?.email?.trim() ? `อีเมล ${q.seller.email.trim()}` : '',
      q.seller?.line?.trim() ? `LINE: ${q.seller.line.trim()}` : '',
    ].filter(Boolean);
    const rawRows: [string, string[]][] = [
      ['วันที่', [formatThaiShortDate(q.date) || '-']],
      ['ยืนราคาถึง', [formatThaiShortDate(q.dueDate) || '-']],
      ...(q.paymentTerms ? [['เงื่อนไขชำระ', [q.paymentTerms]] as [string, string[]]] : []),
      ['ผู้เสนอราคา', [q.seller?.name?.trim() || '-']],
      ['ติดต่อผู้ขาย', sellerContacts.length ? sellerContacts : ['-']],
      ...(q.reference && q.reference !== q.quoteNo ? [['เลขที่อ้างอิง', [q.reference]] as [string, string[]]] : []),
    ];
    const wrappedRows = rawRows.map(([label, values]) => {
      const lines = values.flatMap(v => wrap(ctx, v, 9.5, valW)).filter((l, idx, arr) => l !== '' || arr.length === 1);
      const safeLines = lines.length ? lines : ['-'];
      const h = Math.max(20, safeLines.length * lineStep + 7);
      return { label, lines: safeLines, h };
    });
    const tableH = wrappedRows.reduce((s, r) => s + r.h, 0);

    // การ์ด
    roundRect(page, cardX, top, cardW, cardH, 6, { fill: C.white, border: C.cardBorder });
    roundRect(page, cardX, top, cardW, barH, 6, { fill: C.tint, topOnly: true });
    page.drawLine({ start: { x: cardX, y: top - barH }, end: { x: cardX + cardW, y: top - barH }, thickness: 0.6, color: C.cardBorder });
    draw(page, ctx, 'ลูกค้า', cardX + pad, top - barH + 7, 9.5, { bold: true, color: C.navy });
    let yy = top - barH - pad - 8;
    for (const b of body) {
      draw(page, ctx, b.text, cardX + pad, yy, b.size, { bold: b.bold, color: C.text });
      yy -= lineH(b.size);
    }

    // ตาราง (รองรับตัดหลายบรรทัด ไม่ตัดข้อมูลติดต่อผู้ขายทิ้ง)
    let ry = top;
    wrappedRows.forEach((row, k) => {
      page.drawRectangle({ x: tX, y: ry - row.h, width: labelW, height: row.h, color: C.tint });
      if (k > 0) page.drawLine({ start: { x: tX, y: ry }, end: { x: tX + tW, y: ry }, thickness: 0.5, color: C.line });
      draw(page, ctx, row.label, tX + 8, ry - 13.5, 9.5, { bold: true, color: C.navy });
      row.lines.forEach((line, li) => {
        draw(page, ctx, line, MR - 4, ry - 13.5 - li * lineStep, 9.5, { align: 'right', color: C.text });
      });
      ry -= row.h;
    });
    page.drawLine({ start: { x: tX, y: top - tableH }, end: { x: tX + tW, y: top - tableH }, thickness: 0.5, color: C.line });

    return top - Math.max(cardH, tableH) - 6;
  };
  /** ยึดหัวเอกสารเต็มรูปแบบ (โลโก้/บริษัท/เลขที่ + การ์ดลูกค้า + ตารางวันที่/ผู้เสนอราคา/ติดต่อผู้ขาย) ใช้ซ้ำทุกหน้า */
  const drawPageHeader = (page: PDFPage): number => drawParties(page, drawFullHeader(page));

  // ---------------- ตาราง ----------------
  const drawTableHeader = (page: PDFPage, y: number): number => {
    const h = 22;
    page.drawRectangle({ x: ML, y: y - h, width: MR - ML, height: h, color: C.primary });
    for (const c of Object.values(COL)) draw(page, ctx, c.label, (c.x1 + c.x2) / 2, y - h + 7.5, 9.5, { color: C.white, bold: true, align: 'center' });
    return y - h;
  };

  const itemBlocks = q.items.map((it, i) => {
    const nameLines = wrap(ctx, it.name || '-', 9.5, COL.name.x2 - COL.name.at - 6);
    const detailLines = (it.details || '').trim() ? wrap(ctx, it.details!.trim(), 9, COL.name.x2 - COL.name.at - 6) : [];
    return { it, i, nameLines, detailLines, height: (nameLines.length + detailLines.length) * ROW_LINE + 14 };
  });

  const drawItem = (page: PDFPage, y: number, b: typeof itemBlocks[number]) => {
    const base = y - 15;
    const t = totals.lines[b.i];
    draw(page, ctx, String(b.i + 1), COL.no.at, base, 9.5, { align: 'center' });
    b.nameLines.forEach((l, k) => draw(page, ctx, l, COL.name.at, base - k * ROW_LINE, 9.5));
    b.detailLines.forEach((l, k) => draw(page, ctx, l, COL.name.at, base - (b.nameLines.length + k) * ROW_LINE, 9, { color: C.muted }));
    draw(page, ctx, fmtQty(Number(b.it.qty) || 0), COL.qty.at, base, 9.5, { align: 'center' });
    draw(page, ctx, b.it.unit || '', COL.unit.at, base, 9.5, { align: 'center' });
    draw(page, ctx, fmtMoney(Math.round((Number(b.it.price) || 0) * 100)), COL.price.at, base, 9.5, { align: 'right' });
    draw(page, ctx, t.discountSatang ? fmtMoney(t.discountSatang) : '0', COL.disc.at, base, 9.5, { align: 'center' });
    draw(page, ctx, fmtMoney(t.lineSatang), COL.total.at, base, 9.5, { align: 'right' });
    return y - b.height;
  };

  // ---------------- ส่วนท้าย (ชำระเงิน/สรุป, หมายเหตุ, ลายเซ็น) ----------------
  const qrPayload = q.payment?.promptPayId ? buildPromptPayPayload(q.payment.promptPayId, totals.netSatang / 100) : null;
  const qrImg = qrPayload ? await doc.embedPng(await qrPng(qrPayload)) : null;
  const noteLines = (q.notes || '').trim() ? wrap(ctx, q.notes!.trim(), 9.5, MR - ML) : [];
  const PAY_H = 122;
  const NOTES_H = noteLines.length ? 30 + noteLines.length * 13 : 0;
  const SIGN_H = 120;

  /**
   * ส่วนท้าย: ช่องทางชำระเงิน/สรุปยอด และหมายเหตุ ต่อจากเส้นปิดตารางทันที (payTop)
   * ลายเซ็นอยู่ล่างสุดของหน้าเสมอ; afterTable = มีเส้นปิดตารางอยู่แล้ว ไม่ต้องวาดเส้นคั่นซ้ำ
   */
  const drawFooterBlock = (page: PDFPage, payTop: number, afterTable: boolean) => {
    // ลายเซ็น (ล่างสุด): ชื่อตำแหน่ง → ช่องว่างไว้เซ็น → เส้นลายเซ็น → (ชื่อ) → วันที่
    let y = FOOTER_BOTTOM + SIGN_H;
    page.drawLine({ start: { x: ML, y }, end: { x: MR, y }, thickness: 0.8, color: C.line });
    const labelY = y - 22;          // ชื่อตำแหน่ง
    const lineY = labelY - 42;      // เส้นลายเซ็น (เว้นที่เซ็นราว 36 pt)
    const nameY = lineY - 15;       // (ชื่อ)
    const dateY = nameY - 18;       // วันที่
    const dotted = (x1: number, x2: number, yy: number) =>
      page.drawLine({ start: { x: x1, y: yy }, end: { x: x2, y: yy }, thickness: 0.6, color: C.muted, dashArray: [1.2, 1.6] });
    // ชื่อในวงเล็บใต้เส้นลายเซ็น — ถ้าว่างให้เว้นวงเล็บห่างกันไว้สำหรับเขียนชื่อเอง (ไม่มีจุด)
    const drawSignatureName = (cx: number, name?: string) => {
      const trimmed = (name || '').trim();
      if (trimmed) {
        draw(page, ctx, `(${trimmed})`, cx, nameY, 9.5, { align: 'center' });
      } else {
        draw(page, ctx, '(', cx - 56, nameY, 9.5, { align: 'left' });
        draw(page, ctx, ')', cx + 56, nameY, 9.5, { align: 'right' });
      }
    };
    // ผู้สั่งซื้อ (ซ้าย) — เว้นว่างให้ลูกค้าเขียนชื่อผู้สั่งซื้อเองเสมอ
    const lx = 165;
    draw(page, ctx, 'ผู้สั่งซื้อสินค้า', lx, labelY, 9.5, { align: 'center', bold: true, color: C.navy });
    dotted(lx - 70, lx + 70, lineY);
    drawSignatureName(lx);
    draw(page, ctx, 'วันที่', lx - 70, dateY, 9.5);
    dotted(lx - 48, lx + 70, dateY);
    // ผู้อนุมัติ (ขวา) — แสดงเฉพาะเมื่อกรอกชื่อผู้อนุมัติ ถ้าว่างให้เว้นวงเล็บว่าง (ไม่ดึงชื่อผู้เสนอราคามาแทน)
    const rx = 455;
    draw(page, ctx, 'ผู้อนุมัติ', rx, labelY, 9.5, { align: 'center', bold: true, color: C.navy });
    dotted(rx - 70, rx + 70, lineY);
    drawSignatureName(rx, q.approverName);
    draw(page, ctx, `วันที่ ${formatThaiShortDate(q.date)}`, rx, dateY, 9.5, { align: 'center' });

    // หมายเหตุ (ต่อจากช่องทางชำระเงิน)
    y = payTop - PAY_H;
    if (noteLines.length) {
      page.drawLine({ start: { x: ML, y }, end: { x: MR, y }, thickness: 0.8, color: C.line });
      draw(page, ctx, 'หมายเหตุ', ML, y - 18, 10, { bold: true, color: C.navy });
      noteLines.forEach((l, k) => draw(page, ctx, l, ML, y - 33 - k * 13, 9.5));
    }

    // ช่องทางชำระเงิน | สรุปยอด
    y = payTop;
    if (!afterTable) page.drawLine({ start: { x: ML, y }, end: { x: MR, y }, thickness: 0.8, color: C.line });
    draw(page, ctx, 'ช่องทางการชำระเงิน', ML, y - 18, 10, { bold: true, color: C.navy });
    const py = y - 32;
    const tx = qrImg ? ML + 92 : ML;
    if (qrImg) page.drawImage(qrImg, { x: ML, y: py - 80, width: 80, height: 80 });
    const sx1 = 330, sRow = 22;
    // ข้อความยาว (เช่น ชื่อบัญชี) ตัดบรรทัดไม่ให้ชนช่องสรุปยอด — บรรทัดต่อของรายการเดียวกันชิดกัน 12 pt
    const payWidth = sx1 - tx - 10;
    let pyLine = py - 14;
    for (const l of [
      // ชื่อทางการขึ้นต้นด้วย "ธนาคาร" อยู่แล้ว → พิมพ์ชื่อเลย ไม่ซ้ำคำ
      ...(q.payment?.bank ? [/^ธนาคาร/.test(q.payment.bank.trim()) ? q.payment.bank.trim() : `ธนาคาร: ${q.payment.bank}`] : []),
      ...(q.payment?.accountNo ? [`เลขบัญชี: ${q.payment.accountNo}`] : []),
      ...(q.payment?.accountName ? [`ชื่อบัญชี: ${q.payment.accountName}`] : []),
    ]) {
      const parts = wrap(ctx, l, 9.5, payWidth);
      parts.forEach((p, k) => draw(page, ctx, p, tx, pyLine - k * 12, 9.5));
      pyLine -= 20 + (parts.length - 1) * 12;
    }
    if (qrImg) draw(page, ctx, 'หรือสแกนพร้อมเพย์เพื่อชำระเงิน', tx, pyLine, 9.5, { color: C.primary });

    const summary: [string, string, boolean][] = [
      ['ยอดรวม', fmtMoney(totals.subtotalSatang), false],
      [`ภาษีมูลค่าเพิ่ม (${vatRate.toFixed(2)}%)`, fmtMoney(totals.vatSatang), false],
      ['จำนวนเงินรวมทั้งสิ้น', fmtMoney(totals.grandTotalSatang), false],
      ['ยอดรวมสุทธิ', fmtMoney(totals.netSatang), true],
    ];
    summary.forEach(([label, value, strong], k) => {
      const ry = py - 4 - k * sRow;
      if (strong) page.drawRectangle({ x: sx1, y: ry - 7, width: MR - sx1, height: sRow, color: C.tint });
      draw(page, ctx, label, sx1 + 8, ry, 9.5, { bold: strong, color: strong ? C.navy : C.text });
      draw(page, ctx, value, MR - 6, ry, strong ? 10.5 : 9.5, { align: 'right', bold: strong, color: strong ? C.navy : C.text });
      if (!strong && k < summary.length - 1) page.drawLine({ start: { x: sx1, y: ry - 7 }, end: { x: MR, y: ry - 7 }, thickness: 0.4, color: C.line });
    });
  };

  // ---------------- จัดหน้า (ยึดหัวเอกสาร + ข้อมูลลูกค้า/ผู้ขาย ไว้ทุกหน้า) ----------------
  let page = newPage();
  let y = drawTableHeader(page, drawPageHeader(page) - 6);
  let itemsOnPage = 0;
  for (const b of itemBlocks) {
    if (itemsOnPage > 0 && y - b.height < BOTTOM_LIMIT) {
      page = newPage();
      y = drawTableHeader(page, drawPageHeader(page) - 6);
      itemsOnPage = 0;
    }
    y = drawItem(page, y, b);
    itemsOnPage++;
  }
  if (!itemBlocks.length) y -= 20;
  // เส้นปิดตาราง
  page.drawLine({ start: { x: ML, y: y - 2 }, end: { x: MR, y: y - 2 }, thickness: 0.6, color: C.sky });
  // ช่องทางชำระเงิน + หมายเหตุ ต่อจากตาราง และต้องเหลือที่ให้ลายเซ็นล่างหน้า — ไม่พอ → ขึ้นหน้าใหม่พร้อมหัวเอกสาร
  let payTop = y - 2;
  let afterTable = true;
  if (payTop - PAY_H - NOTES_H < FOOTER_BOTTOM + SIGN_H) {
    page = newPage();
    payTop = drawPageHeader(page) - 10;
    afterTable = false;
  }
  drawFooterBlock(page, payTop, afterTable);

  // เลขหน้า
  pages.forEach((p, i) => draw(p, ctx, `หน้า ${i + 1} / ${pages.length}`, PAGE_W / 2, 24, 8.5, { align: 'center', color: C.muted }));

  return await doc.save();
}
