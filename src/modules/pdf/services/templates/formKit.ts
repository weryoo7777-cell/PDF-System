/**
 * เครื่องมือวาดแบบฟอร์มเปล่า (มีเส้นจุดให้เขียนกรอก) — ใช้ร่วมกับแม่แบบเอกสารต่าง ๆ
 * บรรทัดประกอบจากชิ้น: ข้อความ / เส้นจุดความกว้างคงที่ / เส้นจุดยืดหยุ่น (แบ่งที่ว่างที่เหลือตามสัดส่วน)
 */
import {
  PDFDocument, rgb, pushGraphicsState, popGraphicsState, setTextRenderingMode, TextRenderingMode, setLineWidth, setStrokingColor,
  type PDFFont, type PDFPage,
} from 'pdf-lib';
import { loadSarabunFontBytes } from '../pdfToolsCore';

export const A4 = { w: 595.28, h: 841.89 };
const INK = rgb(0.08, 0.08, 0.1);
const DOT = rgb(0.35, 0.35, 0.4);
/** สีค่าที่ผู้ใช้กรอก (น้ำเงินเข้ม — แยกจากข้อความแบบฟอร์ม) */
const VAL = rgb(0.09, 0.29, 0.4);

/** ชิ้นของบรรทัด: ข้อความ หรือเส้นจุดให้กรอก (ความกว้างคงที่ หรือ flex = แบ่งที่ที่เหลือตามสัดส่วน) — v = ค่าที่กรอกแล้ว (พิมพ์ทับเส้นจุด) */
export type Seg = { t: string } | { dots: number; v?: string } | { flex: number; v?: string };

export interface FormKit {
  doc: PDFDocument;
  page: PDFPage;
  font: PDFFont;
  /** ขนาดตัวอักษรปกติ */
  size: number;
  /** ระยะบรรทัด */
  gap: number;
  /** ขอบซ้าย/ขวา */
  ml: number;
  mr: number;
}

/** สร้างเอกสาร A4 1 หน้า พร้อมฟอนต์ไทย (Sarabun) */
export async function createFormKit(o: { title: string; size: number; gap: number; margin: number; fontBytes?: Uint8Array | ArrayBuffer }): Promise<FormKit> {
  const doc = await PDFDocument.create();
  doc.setTitle(o.title);
  doc.setCreator('QS PDF Studio');
  let font: PDFFont;
  try {
    const fb = o.fontBytes ?? (await loadSarabunFontBytes());
    if (!fb) throw new Error('no font');
    const fontkit = await import('@pdf-lib/fontkit');
    doc.registerFontkit((fontkit as any).default || fontkit);
    font = await doc.embedFont(fb instanceof Uint8Array ? fb : new Uint8Array(fb), { subset: true });
  } catch {
    const { StandardFonts } = await import('pdf-lib');
    font = await doc.embedFont(StandardFonts.Helvetica);
  }
  const page = doc.addPage([A4.w, A4.h]);
  return { doc, page, font, size: o.size, gap: o.gap, ml: o.margin, mr: A4.w - o.margin };
}

export const widthOf = (k: FormKit, s: string, size = k.size) => {
  try { return k.font.widthOfTextAtSize(s, size); } catch { return s.length * size * 0.5; }
};

export function text(
  k: FormKit,
  s: string,
  x: number,
  y: number,
  o: { size?: number; bold?: boolean; align?: 'left' | 'center' | 'right'; color?: ReturnType<typeof rgb> } = {}
) {
  const size = o.size ?? k.size;
  const col = o.color ?? INK;
  const w = widthOf(k, s, size);
  const left = o.align === 'center' ? x - w / 2 : o.align === 'right' ? x - w : x;
  const put = () => { try { k.page.drawText(s, { x: left, y, size, font: k.font, color: col }); } catch { /* ข้าม */ } };
  if (!o.bold) { put(); return; }
  // มีแค่ Sarabun Regular — ตัวหนาใช้โหมดเติม + เส้นขอบ (วาดครั้งเดียว คัดลอกข้อความได้ปกติ)
  k.page.pushOperators(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.FillAndOutline), setLineWidth(size * 0.035), setStrokingColor(col));
  put();
  k.page.pushOperators(popGraphicsState());
}

/** ค่าที่กรอก (สีน้ำเงินเข้ม) บนเส้นจุดระหว่าง x1–x2 — ยาวเกินย่อขนาดให้พอดี */
export function fillValue(k: FormKit, s: string | undefined, x1: number, x2: number, y: number, o: { align?: 'left' | 'center' | 'right'; size?: number } = {}) {
  const v = (s ?? '').replace(/\s*\n\s*/g, ' ').trim();
  if (!v || x2 - x1 < 6) return;
  const size = o.size ?? k.size;
  const w0 = widthOf(k, v, size);
  const fs = w0 > x2 - x1 - 4 ? Math.max(5.5, size * ((x2 - x1 - 4) / w0)) : size;
  const w = widthOf(k, v, fs);
  const x = o.align === 'right' ? x2 - 2 - w : o.align === 'center' ? (x1 + x2) / 2 - w / 2 : x1 + 2;
  try { k.page.drawText(v, { x, y: y + 1, size: fs, font: k.font, color: VAL }); } catch { /* ข้าม */ }
}

/** เส้นจุดสำหรับเขียนกรอก (อยู่ใต้เส้นฐานเล็กน้อย) */
export function dots(k: FormKit, x1: number, x2: number, y: number) {
  if (x2 - x1 < 2) return;
  k.page.drawLine({ start: { x: x1, y: y - 1.5 }, end: { x: x2, y: y - 1.5 }, thickness: 0.7, color: DOT, dashArray: [0.7, 1.9] });
}

/** วาด 1 บรรทัดจากชิ้นต่าง ๆ — ช่องว่างระหว่างข้อความกับเส้นจุด 3 pt */
export function row(k: FormKit, y: number, segs: Seg[], x1 = k.ml, x2 = k.mr) {
  const PAD = 3;
  const fixed = segs.reduce((s, g) => s + ('t' in g ? widthOf(k, g.t) + PAD * 2 : 'dots' in g ? g.dots : 0), 0);
  const flexTotal = segs.reduce((s, g) => s + ('flex' in g ? g.flex : 0), 0);
  const spare = Math.max(0, x2 - x1 - fixed);
  let x = x1;
  segs.forEach((g, i) => {
    if ('t' in g) {
      if (i > 0) x += PAD;
      text(k, g.t, x, y);
      x += widthOf(k, g.t) + (i < segs.length - 1 ? PAD : 0);
    } else {
      const w = 'dots' in g ? g.dots : (spare * g.flex) / (flexTotal || 1);
      dots(k, x, x + w, y);
      if (g.v) fillValue(k, g.v, x, x + w, y);
      x += w;
    }
  });
}

/** ตัดย่อหน้าภาษาไทยให้พอดีความกว้าง (ตัดตามคำ) — บรรทัดแรกเยื้อง indent; คืน y ถัดไป */
export function paragraph(k: FormKit, s: string, y: number, indent: number): number {
  let words: string[];
  try { words = [...new (Intl as any).Segmenter('th', { granularity: 'word' }).segment(s)].map((x: any) => x.segment); }
  catch { words = s.split(/(\s+)/); }
  let line = '';
  let first = true;
  const flush = () => {
    text(k, line.trimEnd(), first ? k.ml + indent : k.ml, y);
    y -= k.gap;
    first = false;
    line = '';
  };
  for (const w of words) {
    const maxW = k.mr - (first ? k.ml + indent : k.ml);
    if (line && widthOf(k, line + w) > maxW) { flush(); line = w.trimStart(); }
    else line += w;
  }
  if (line.trim()) flush();
  return y;
}

// ---------------------------------------------------------------------------
// หลายหน้า + ย่อหน้าที่มีช่องให้กรอก (ใช้กับสัญญาที่แก้ข้อความได้)
// ---------------------------------------------------------------------------

/** ขอบบน/ล่างของหน้า (ตำแหน่ง y) */
export const PAGE_TOP = A4.h - 72;
export const PAGE_BOTTOM = 72;

/** ถ้าที่เหลือในหน้าไม่พอ `need` → ขึ้นหน้าใหม่ คืน y ที่ใช้ต่อ */
export function ensureSpace(k: FormKit, y: number, need: number): number {
  if (y - need >= PAGE_BOTTOM) return y;
  k.page = k.doc.addPage([A4.w, A4.h]);
  return PAGE_TOP;
}

/** ช่องให้กรอกในข้อความ: จุด 3 ตัวขึ้นไป, "…", หรือขีดล่าง 3 ตัวขึ้นไป */
export const BLANK_RE = /(\.{3,}|…+|_{3,})/;

type Tok = { kind: 'text'; s: string; bold?: boolean } | { kind: 'blank'; w: number; i: number };

function tokenize(k: FormKit, s: string, fills?: string[]): Tok[] {
  const out: Tok[] = [];
  let bi = 0;
  for (const part of s.split(BLANK_RE)) {
    if (!part) continue;
    if (BLANK_RE.test(part)) {
      // ความยาวเส้นจุดตามจำนวนตัวที่พิมพ์ ("…" = 3 จุด) — อย่างน้อย 24 pt; ถ้ากรอกค่าแล้วยาวกว่า ขยายให้พอดีค่า
      const n = [...part].reduce((c, ch) => c + (ch === '…' ? 3 : 1), 0);
      const fv = fills?.[bi]?.replace(/\s*\n\s*/g, ' ').trim();
      out.push({ kind: 'blank', w: Math.max(24, n * 2.6, fv ? widthOf(k, fv) + 10 : 0), i: bi });
      bi++;
      continue;
    }
    let words: string[];
    try { words = [...new (Intl as any).Segmenter('th', { granularity: 'word' }).segment(part)].map((x: any) => x.segment); }
    catch { words = part.split(/(\s+)/).filter(Boolean); }
    for (const w of words) {
      // ห้ามตัดบรรทัดก่อน / . , : ; ) % ” หรือหลัง / ( “ และอักษรย่อ (พ.ศ., ป.พ.พ.) — เช่น "888/11", "ตำบล/แขวง" ไม่แยกบรรทัด
      const prev = out[out.length - 1];
      if (prev?.kind === 'text' && !prev.bold && !/\s$/.test(prev.s) && !/^\s/.test(w) && (/^[/.,:;)%”’]/.test(w) || /[/(“‘]$/.test(prev.s) || /[ก-ฮ]\.$/.test(prev.s))) {
        prev.s += w;
        continue;
      }
      out.push({ kind: 'text', s: w });
    }
  }
  return out;
}

/**
 * ย่อหน้าที่มีช่องให้กรอก (เส้นจุด) ปนข้อความ — ตัดบรรทัดตามคำไทย, ขึ้นหน้าใหม่อัตโนมัติ
 * prefix (เช่น "ข้อ 1.") พิมพ์ตัวหนาหน้าบรรทัดแรก; คืน y ถัดไป
 */
export function richParagraph(k: FormKit, s: string, y: number, o: { indent?: number; prefix?: string; fills?: string[] } = {}): number {
  const indent = o.indent ?? 0;
  const toks: Tok[] = [
    ...(o.prefix ? [{ kind: 'text', s: `${o.prefix} `, bold: true } as Tok] : []),
    ...tokenize(k, s.replace(/\s*\n\s*/g, ' '), o.fills),
  ];
  const width = (t: Tok) => (t.kind === 'blank' ? t.w : widthOf(k, t.s));
  const lines: Tok[][] = [];
  let line: Tok[] = [];
  let used = 0;
  const maxFor = () => k.mr - k.ml - (lines.length === 0 ? indent : 0);
  for (const t0 of toks) {
    let t = t0;
    // ช่องกรอกยาวเกินบรรทัด → ย่อให้พอดีบรรทัด
    if (t.kind === 'blank' && t.w > maxFor()) t = { ...t, w: maxFor() };
    const w = width(t);
    if (line.length && used + w > maxFor()) {
      // "(" ติดกับช่องกรอกที่ตามมา — ย้ายลงบรรทัดใหม่ด้วยกัน
      const last = line[line.length - 1];
      const carry = t.kind === 'blank' && last.kind === 'text' && last.s.trim().endsWith('(') && line.length > 1 ? line.pop()! : null;
      lines.push(line);
      line = carry ? [carry] : [];
      used = carry ? width(carry) : 0;
      if (t.kind === 'text' && !t.s.trim()) continue; // ไม่เริ่มบรรทัดด้วยช่องว่าง
    }
    line.push(t);
    used += w;
  }
  if (line.length) lines.push(line);

  lines.forEach((ln, i) => {
    y = ensureSpace(k, y, 4);
    let x = k.ml + (i === 0 ? indent : 0);
    for (const t of ln) {
      if (t.kind === 'blank') {
        dots(k, x + 1, x + t.w - 1, y);
        if (o.fills?.[t.i]) fillValue(k, o.fills[t.i], x + 1, x + t.w - 1, y);
        x += t.w;
        continue;
      }
      text(k, t.s, x, y, { bold: t.bold });
      x += widthOf(k, t.s);
    }
    y -= k.gap;
  });
  return y;
}

/** "( ……… )" — วงเล็บพร้อมเส้นจุดสำหรับเขียนชื่อ เริ่มที่ x กว้างรวม w */
export function nameInParens(k: FormKit, x: number, y: number, w: number) {
  const pw = widthOf(k, '(');
  const cw = widthOf(k, ')');
  text(k, '(', x, y);
  dots(k, x + pw + 2, x + w - cw - 2, y);
  text(k, ')', x + w - cw, y);
}
