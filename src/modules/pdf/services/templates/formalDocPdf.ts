/**
 * ตัวสร้างเอกสารทางการแบบใช้ "สเปก" — แต่ละแม่แบบเป็นรายการบล็อก (หัวเรื่อง, ย่อหน้ามีช่องกรอก, ข้อสัญญา, ตาราง,
 * ช่องติ๊ก, ลายเซ็น ฯลฯ) แล้ววาดเป็น A4 หลายหน้าได้ — ฟอนต์ Sarabun 11 pt ขอบ 2.5 ซม. ตามรูปแบบหนังสือราชการ/ธุรกิจทั่วไป
 * ช่องกรอก: พิมพ์จุด "......" หรือ "…" ในข้อความ = เส้นจุดให้เขียน
 */
import { rgb, type PDFImage } from 'pdf-lib';
import {
  A4, PAGE_BOTTOM, PAGE_TOP, createFormKit, dots, ensureSpace, fillValue, nameInParens, richParagraph, row, text, widthOf,
  type FormKit, type Seg,
} from './formKit';
import { embedAnyImageInPdf } from '../pdfToolsCore';

export type Block =
  | { type: 'title'; text: string; subtitle?: string }
  /** เขียนที่ … / วันที่ … เดือน … พ.ศ. … (ชิดขวา) */
  | { type: 'placeDate'; place?: boolean; vals?: { place?: string; day?: string; month?: string; year?: string } }
  /** เลขที่ … ชิดซ้าย + วันที่ ชิดขวา (หนังสือออกของบริษัท) */
  | { type: 'docNoDate'; label?: string; vals?: { no?: string; date?: string } }
  | { type: 'row'; segs: Seg[]; indent?: number }
  /** fills = ค่าที่กรอกในช่องจุดของข้อความ ตามลำดับ (ว่าง = เส้นจุดให้เขียนเอง) */
  | { type: 'para'; text: string; indent?: number; fills?: string[] }
  | { type: 'heading'; text: string }
  /** ข้อสัญญาเลขเรียง "ข้อ 1." … */
  | { type: 'clauses'; items: string[]; start?: number; fills?: string[][] }
  /** รายการย่อยมีหัวข้อ (1) (2) … */
  | { type: 'list'; items: string[]; marker?: 'paren' | 'dot'; fills?: string[][] }
  | { type: 'checks'; items: string[]; cols?: number; label?: string; checked?: boolean[] }
  | { type: 'table'; cols: { label: string; w: number; align?: 'left' | 'center' | 'right' }[]; rows: number | string[][]; footer?: string[]; footerVals?: string[]; rowH?: number; presetCols?: number }
  /** ตารางป้าย/ค่า 2 คอลัมน์ (เช่น รายการ ภ.พ.30) */
  | { type: 'kv'; items: string[]; valueLabel?: string }
  | { type: 'signatures'; roles: string[]; cols?: 1 | 2 | 3 | 4; withPosition?: boolean; withDate?: boolean; names?: string[] }
  | { type: 'note'; text: string }
  | { type: 'space'; h: number }
  /** กล่องติดอากรแสตมป์ (มุมขวาบนของหน้าปัจจุบัน) */
  | { type: 'stamp'; text: string };

export interface FormalDocSpec {
  title: string;
  /** หัวจดหมายบริษัท (โลโก้ + ชื่อ/ที่อยู่/เลขผู้เสียภาษี) ที่หน้าแรก */
  letterhead?: boolean;
  /** ระยะบรรทัด (ค่าเริ่มต้น 21) — ลดเพื่อให้แบบฟอร์มจบใน 1 หน้า */
  gap?: number;
  blocks: Block[];
}

export interface CompanyInfo { name: string; address?: string; taxId?: string; phone?: string; email?: string; website?: string }

const INK = rgb(0.08, 0.08, 0.1);
const LINE = rgb(0.45, 0.47, 0.5);
const HEAD_FILL = rgb(0.93, 0.95, 0.97);
const BRAND = rgb(0.118, 0.533, 0.784);
const NAVY = rgb(0.09, 0.29, 0.4);

async function embedLogo(k: FormKit, bytes?: Uint8Array): Promise<PDFImage | null> {
  if (!bytes?.length) return null;
  try { return await embedAnyImageInPdf(k.doc, bytes); } catch { return null; }
}

/** หัวจดหมาย: โลโก้ซ้าย ชื่อบริษัทตัวหนา ที่อยู่/เลขผู้เสียภาษี/ติดต่อ แล้วเส้นสีหลัก — คืน y ถัดไป */
function letterhead(k: FormKit, company: CompanyInfo, logo: PDFImage | null): number {
  const top = A4.h - 40;
  if (logo) {
    const s = Math.min(52 / logo.width, 52 / logo.height);
    k.page.drawImage(logo, { x: k.ml, y: top - 52, width: logo.width * s, height: logo.height * s });
  }
  const x = logo ? k.ml + 62 : k.ml;
  text(k, company.name || '', x, top - 14, { size: 13, bold: true, color: NAVY });
  let y = top - 28;
  const lines = [
    company.address || '',
    [company.taxId ? `เลขประจำตัวผู้เสียภาษีอากร ${company.taxId}` : '', company.phone ? `โทร ${company.phone}` : '', company.email ? `อีเมล ${company.email}` : ''].filter(Boolean).join('   '),
  ].filter(Boolean);
  for (const l of lines) { text(k, l, x, y, { size: 8.5 }); y -= 11; }
  const ruleY = Math.min(y + 2, top - 58);
  k.page.drawRectangle({ x: k.ml, y: ruleY - 1, width: k.mr - k.ml, height: 1.6, color: BRAND });
  return ruleY - 26;
}

function checkbox(k: FormKit, x: number, y: number, checked = false) {
  k.page.drawRectangle({ x, y: y - 1, width: 8.5, height: 8.5, borderColor: INK, borderWidth: 0.7 });
  if (!checked) return;
  k.page.drawLine({ start: { x: x + 1.6, y: y + 3.2 }, end: { x: x + 3.7, y: y + 0.8 }, thickness: 1.3, color: NAVY });
  k.page.drawLine({ start: { x: x + 3.7, y: y + 0.8 }, end: { x: x + 8, y: y + 7 }, thickness: 1.3, color: NAVY });
}

/** ตาราง (เส้นทุกช่อง หัวพื้นเทาอ่อน) — คืน y ใต้ตาราง */
function table(k: FormKit, y: number, b: Extract<Block, { type: 'table' }>): number {
  const total = b.cols.reduce((s, c) => s + c.w, 0);
  const W = k.mr - k.ml;
  const xs: number[] = [k.ml];
  b.cols.forEach(c => xs.push(xs[xs.length - 1] + (c.w / total) * W));
  const headH = 20;
  const rowH = b.rowH ?? 20;
  const data: string[][] = typeof b.rows === 'number' ? Array.from({ length: b.rows }, () => []) : b.rows;
  const cellText = (s: string, ci: number, yy: number, size = 9.5, bold = false) => {
    const c = b.cols[ci];
    const x1 = xs[ci] + 4, x2 = xs[ci + 1] - 4;
    const w = widthOf(k, s, size);
    const x = bold || c.align === 'center' ? (x1 + x2) / 2 - w / 2 : c.align === 'right' ? x2 - w : x1;
    text(k, s, x, yy, { size, bold });
  };
  /** ค่าที่ผู้ใช้กรอกในช่อง (สีน้ำเงินเข้ม ย่อให้พอดีช่อง) */
  const cellVal = (s: string, ci: number, yy: number) =>
    fillValue(k, s, xs[ci] + 2, xs[ci + 1] - 2, yy - 1, { size: 9.5, align: b.cols[ci].align ?? 'left' });
  /** คอลัมน์ป้ายที่กำหนดในสเปก (presetCols คอลัมน์แรก เช่น ประเภทการลา) พิมพ์สีปกติ — ช่องอื่นเป็นค่าที่กรอก */
  const preset = (ci: number) => ci < (b.presetCols ?? 0);
  const drawHead = (yy: number) => {
    k.page.drawRectangle({ x: k.ml, y: yy - headH, width: W, height: headH, color: HEAD_FILL, borderColor: LINE, borderWidth: 0.6 });
    b.cols.forEach((c, i) => { cellText(c.label, i, yy - headH + 6.5, 9.5, true); if (i > 0) k.page.drawLine({ start: { x: xs[i], y: yy }, end: { x: xs[i], y: yy - headH }, thickness: 0.6, color: LINE }); });
    return yy - headH;
  };
  y = ensureSpace(k, y, headH + rowH * 2);
  y = drawHead(y);
  data.forEach(r => {
    if (y - rowH < PAGE_BOTTOM) { y = ensureSpace(k, y, 999); y = drawHead(y); }
    k.page.drawRectangle({ x: k.ml, y: y - rowH, width: W, height: rowH, borderColor: LINE, borderWidth: 0.6 });
    xs.slice(1, -1).forEach(x => k.page.drawLine({ start: { x, y }, end: { x, y: y - rowH }, thickness: 0.6, color: LINE }));
    r.forEach((s, ci) => { if (s) { if (preset(ci)) cellText(s, ci, y - rowH + 6.5); else cellVal(s, ci, y - rowH + 6.5); } });
    y -= rowH;
  });
  // แถวสรุป: ป้ายกินทุกคอลัมน์ยกเว้นคอลัมน์สุดท้าย
  for (const [fi, f] of (b.footer ?? []).entries()) {
    y = ensureSpace(k, y, rowH);
    const fv = b.footerVals?.[fi];
    if (fv) fillValue(k, fv, xs[xs.length - 2] + 2, k.mr - 4, y - rowH + 5.5, { size: 10, align: 'right' });
    const xl = xs[xs.length - 2];
    k.page.drawRectangle({ x: k.ml, y: y - rowH, width: W, height: rowH, borderColor: LINE, borderWidth: 0.6 });
    k.page.drawLine({ start: { x: xl, y }, end: { x: xl, y: y - rowH }, thickness: 0.6, color: LINE });
    text(k, f, xl - 6 - widthOf(k, f, 9.5), y - rowH + 6.5, { size: 9.5, bold: true });
    y -= rowH;
  }
  return y - 16;
}

/** ตารางป้าย/ค่า: ป้ายซ้าย (ตัดบรรทัดอัตโนมัติไม่ล้นเข้าช่องตัวเลข) ช่องจำนวนเงินขวา */
function kv(k: FormKit, y: number, b: Extract<Block, { type: 'kv' }>): number {
  const W = k.mr - k.ml, valW = 130, lx2 = k.mr - valW;
  const maxLabelW = lx2 - k.ml - 12;
  const wrapLabel = (raw: string, size: number): string[] => {
    if (widthOf(k, raw, size) <= maxLabelW) return [raw];
    const parts = raw.split(/\s+/);
    const lines: string[] = [];
    let cur = '';
    for (const part of parts) {
      const cand = cur ? `${cur} ${part}` : part;
      if (widthOf(k, cand, size) <= maxLabelW) {
        cur = cand;
      } else {
        if (cur) lines.push(cur);
        cur = part;
      }
    }
    if (cur) lines.push(cur);
    return lines.length ? lines : [raw];
  };
  y = ensureSpace(k, y, 40);
  k.page.drawRectangle({ x: k.ml, y: y - 20, width: W, height: 20, color: HEAD_FILL, borderColor: LINE, borderWidth: 0.6 });
  k.page.drawLine({ start: { x: lx2, y }, end: { x: lx2, y: y - 20 }, thickness: 0.6, color: LINE });
  text(k, 'รายการ', (k.ml + lx2) / 2, y - 13.5, { size: 9.5, bold: true, align: 'center' });
  text(k, b.valueLabel ?? 'จำนวนเงิน (บาท)', (lx2 + k.mr) / 2, y - 13.5, { size: 9.5, bold: true, align: 'center' });
  y -= 20;
  for (const item of b.items) {
    const wrapped = wrapLabel(item, 9.5);
    const baseH = Math.min(20, k.gap - 1);
    const h = wrapped.length > 1 ? Math.max(baseH, wrapped.length * 12 + 8) : baseH;
    y = ensureSpace(k, y, h);
    k.page.drawRectangle({ x: k.ml, y: y - h, width: W, height: h, borderColor: LINE, borderWidth: 0.6 });
    k.page.drawLine({ start: { x: lx2, y }, end: { x: lx2, y: y - h }, thickness: 0.6, color: LINE });
    if (wrapped.length === 1) {
      const fs = widthOf(k, wrapped[0], 9.5) > maxLabelW ? Math.max(7, 9.5 * (maxLabelW / widthOf(k, wrapped[0], 9.5))) : 9.5;
      text(k, wrapped[0], k.ml + 6, y - h + 6.5, { size: fs });
    } else {
      wrapped.forEach((ln, li) => {
        const fs = widthOf(k, ln, 9) > maxLabelW ? Math.max(7, 9 * (maxLabelW / widthOf(k, ln, 9))) : 9;
        text(k, ln, k.ml + 6, y - 12 - li * 12, { size: fs });
      });
    }
    y -= h;
  }
  return y - 16;
}

/** ช่องลงชื่อ: ลงชื่อ ……… <ตำแหน่ง> / ( ……… ) [/ ตำแหน่ง ……… ] [/ วันที่ ……… ] (จัดกึ่งกลางไม่ล้นช่องแม้ 4 คอลัมน์) */
function signatureCell(k: FormKit, cx: number, y: number, role: string, o: { withPosition?: boolean; withDate?: boolean }, cellW: number, name?: string): number {
  const sigSize = cellW < 130 ? 9.5 : k.size;
  const labelW = widthOf(k, 'ลงชื่อ', sigSize);
  const roleW = widthOf(k, role, sigSize);
  const maxInnerW = Math.max(64, cellW - 12);
  let lineW = Math.min(130, maxInnerW - labelW - roleW - 10);
  const roleBelow = lineW < 84 || cellW < 150;
  if (roleBelow) lineW = Math.max(40, Math.min(130, maxInnerW - labelW - 6));
  const totalW = labelW + 3 + lineW + (roleBelow ? 0 : 6 + roleW);
  const x1 = cx - totalW / 2;
  text(k, 'ลงชื่อ', x1, y, { size: sigSize });
  dots(k, x1 + labelW + 3, x1 + labelW + 3 + lineW, y);
  if (!roleBelow) text(k, role, x1 + labelW + 6 + lineW, y, { size: sigSize });
  let yy = y - 19;
  const parenW = Math.min(maxInnerW - 4, lineW + 12);
  const parenX = cx - parenW / 2;
  nameInParens(k, parenX, yy, parenW);
  if (name?.trim()) fillValue(k, name, parenX + 6, parenX + parenW - 6, yy, { align: 'center', size: sigSize });
  if (roleBelow) { yy -= 16; text(k, role, cx, yy, { align: 'center', size: Math.min(10, sigSize) }); }
  if (o.withPosition) {
    yy -= 17;
    const pw = widthOf(k, 'ตำแหน่ง', sigSize);
    const px = cx - maxInnerW / 2 + 2;
    text(k, 'ตำแหน่ง', px, yy, { size: sigSize });
    dots(k, px + pw + 4, cx + maxInnerW / 2 - 2, yy);
  }
  if (o.withDate) {
    yy -= 17;
    const dw = widthOf(k, 'วันที่', sigSize);
    const dx = cx - maxInnerW / 2 + 2;
    text(k, 'วันที่', dx, yy, { size: sigSize });
    dots(k, dx + dw + 4, cx + maxInnerW / 2 - 2, yy);
  }
  return yy;
}

export async function generateFormalDocPdf(spec: FormalDocSpec, o: { company?: CompanyInfo; logoBytes?: Uint8Array; fontBytes?: Uint8Array | ArrayBuffer } = {}): Promise<Uint8Array> {
  const k = await createFormKit({ title: spec.title, size: 11, gap: spec.gap ?? 21, margin: 72, fontBytes: o.fontBytes });
  const G = k.gap;
  const logo = spec.letterhead ? await embedLogo(k, o.logoBytes) : null;
  let y = spec.letterhead && o.company ? letterhead(k, o.company, logo) : PAGE_TOP - 6;

  for (const b of spec.blocks) {
    switch (b.type) {
      case 'title': {
        y = ensureSpace(k, y, 40);
        text(k, b.text, A4.w / 2, y, { size: 15, bold: true, align: 'center' });
        y -= 20;
        if (b.subtitle) { text(k, b.subtitle, A4.w / 2, y, { size: 10, align: 'center' }); y -= 18; }
        y -= 10;
        break;
      }
      case 'placeDate': {
        y = ensureSpace(k, y, G * 2);
        const v = b.vals ?? {};
        if (b.place !== false) { row(k, y, [{ t: 'เขียนที่' }, { flex: 1, v: v.place }], 320, k.mr); y -= G; }
        row(k, y, [{ t: 'วันที่' }, { dots: 34, v: v.day }, { t: 'เดือน' }, { flex: 1, v: v.month }, { t: 'พ.ศ.' }, { dots: 50, v: v.year }], 262, k.mr);
        y -= G * 1.4;
        break;
      }
      case 'docNoDate': {
        y = ensureSpace(k, y, G);
        row(k, y, [{ t: b.label ?? 'เลขที่' }, { dots: 110, v: b.vals?.no }], k.ml, k.ml + 170);
        row(k, y, [{ t: 'วันที่' }, { flex: 1, v: b.vals?.date }], 330, k.mr);
        y -= G * 1.4;
        break;
      }
      case 'row':
        y = ensureSpace(k, y, G);
        row(k, y, b.segs, k.ml + (b.indent ?? 0)); y -= G;
        break;
      case 'para':
        y = richParagraph(k, b.text, y, { indent: b.indent ?? 36, fills: b.fills });
        break;
      case 'heading':
        y = ensureSpace(k, y, G * 2);
        y -= 4;
        text(k, b.text, k.ml, y, { bold: true });
        y -= G;
        break;
      case 'clauses':
        b.items.forEach((c, i) => { y = richParagraph(k, c, y, { indent: 36, prefix: `ข้อ ${(b.start ?? 1) + i}.`, fills: b.fills?.[i] }); });
        break;
      case 'list':
        b.items.forEach((c, i) => { y = richParagraph(k, c, y, { indent: 54, prefix: b.marker === 'dot' ? `${i + 1}.` : `(${i + 1})`, fills: b.fills?.[i] }); });
        break;
      case 'checks': {
        const cols = b.cols ?? 2;
        const leftPad = 14;
        const colW = (k.mr - k.ml - leftPad) / cols;
        if (b.label) { y = ensureSpace(k, y, G); text(k, b.label, k.ml, y); y -= G; }
        b.items.forEach((it, i) => {
          const c = i % cols;
          if (c === 0) y = ensureSpace(k, y, G);
          const x = k.ml + leftPad + c * colW;
          const cellRight = x + colW - 6;
          checkbox(k, x, y, !!b.checked?.[i]);
          // ข้อความในช่องติ๊ก ใส่ช่องกรอกได้ ("อื่น ๆ (ระบุ) ......") พร้อมย่อขนาดไม่ให้ล้นขอบคอลัมน์
          const parts = it.split(/(\.{3,})/).filter(Boolean);
          let xx = x + 13;
          for (const p of parts) {
            const avail = Math.max(12, cellRight - xx);
            if (/^\.{3,}$/.test(p)) {
              const w = Math.min(avail, p.length * 2.6);
              if (w >= 8) dots(k, xx + 2, xx + w, y);
              xx += w + 4;
            } else {
              const w0 = widthOf(k, p);
              const fs = w0 > avail ? Math.max(7, k.size * (avail / w0)) : k.size;
              text(k, p, xx, y, { size: fs });
              xx += Math.min(avail, widthOf(k, p, fs));
            }
          }
          if (c === cols - 1 || i === b.items.length - 1) y -= G;
        });
        y -= 4;
        break;
      }
      case 'table':
        y = table(k, y, b);
        break;
      case 'kv':
        y = kv(k, y, b);
        break;
      case 'signatures': {
        const cols = b.cols ?? 2;
        const cellW = cols === 1 ? (k.mr - k.ml) * 0.62 : (k.mr - k.ml) / cols;
        const cellH = 62 + (b.withPosition ? 18 : 0) + (b.withDate ? 18 : 0) + 16;
        y -= G;
        for (let i = 0; i < b.roles.length; i += cols) {
          y = ensureSpace(k, y, cellH);
          const rowRoles = b.roles.slice(i, i + cols);
          let lowest = y;
          rowRoles.forEach((role, j) => {
            const cx = cols === 1 ? k.ml + (k.mr - k.ml) * 0.62 : k.ml + ((k.mr - k.ml) / cols) * (j + 0.5);
            lowest = Math.min(lowest, signatureCell(k, cx, y, role, b, cellW, b.names?.[i + j]));
          });
          y = lowest - 30;
        }
        break;
      }
      case 'note': {
        y = ensureSpace(k, y, 16);
        const saved = k.size;
        (k as { size: number }).size = 8.5;
        const savedGap = k.gap;
        (k as { gap: number }).gap = 13;
        y = richParagraph(k, b.text, y, { indent: 0 });
        (k as { size: number }).size = saved;
        (k as { gap: number }).gap = savedGap;
        y -= 4;
        break;
      }
      case 'space':
        y -= b.h;
        break;
      case 'stamp': {
        // กล่องเส้นประมุมขวาบนของหน้าปัจจุบัน (ไม่กินพื้นที่เนื้อหา)
        const w = 96, h = 64, x = k.mr - w + 20, yt = A4.h - 28;
        k.page.drawRectangle({ x, y: yt - h, width: w, height: h, borderColor: LINE, borderWidth: 0.7, borderDashArray: [3, 2] });
        const lines = b.text.split('\n');
        lines.forEach((l, i) => text(k, l, x + w / 2, yt - h / 2 + (lines.length / 2 - i - 0.7) * 10, { size: 7, align: 'center' }));
        break;
      }
    }
  }

  // เลขหน้า (เมื่อมีมากกว่า 1 หน้า) แบบหนังสือทางการ "- 2 -" กลางบน
  const pages = k.doc.getPages();
  if (pages.length > 1) {
    pages.forEach((p, i) => {
      if (i === 0) return;
      const s = `- ${i + 1} -`;
      p.drawText(s, { x: A4.w / 2 - widthOf(k, s, 9) / 2, y: A4.h - 40, size: 9, font: k.font, color: INK });
    });
  }
  return await k.doc.save();
}
