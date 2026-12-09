/**
 * แปลภาษา PDF โดย "รักษารูปแบบเดิม" — ไม่สร้างเอกสารใหม่ แต่แก้ในไฟล์เดิม:
 * 1) อ่านบรรทัดข้อความพร้อมตำแหน่ง/ขนาด/สี/ฟอนต์ ด้วย pdfTextEditEngine
 * 2) แบ่งบรรทัดเป็นชิ้น: ข้อความ / เส้นนำจุด ("......", "____") / ช่องห่างกว้าง (คอลัมน์ตาราง) → แปลเฉพาะชิ้นข้อความ
 * 3) ลบรหัสตัวอักษรของบรรทัดเดิมออกจาก content stream (ไม่วาดกล่องขาวทับ — เส้น ตาราง พื้นสี รูป โลโก้ คงเดิม 100%)
 * 4) วาดคำแปลที่ตำแหน่งเส้นฐานเดิม ขนาดเดิม สีเดิม ตัวหนาตามเดิม — ยาวเกินที่ว่างจะย่อขนาดให้พอดี
 *    เส้นนำจุดวาดใหม่ที่ช่วงเดิม (หดเมื่อคำแปลยาวกว่า) ชิ้นที่ไม่ต้องแปล (ตัวเลข วันที่ รหัส) วาดคืนที่ตำแหน่งเดิม
 * บรรทัดที่ลบจากต้นทางไม่ได้ (เช่น อยู่ในชั้นที่ใช้ร่วมหลายหน้า) คงข้อความต้นฉบับไว้ ไม่วาดทับ
 */
import {
  PDFDict, PDFName, PDFNumber,
  rgb, cmyk, grayscale, pushGraphicsState, popGraphicsState, setTextRenderingMode, TextRenderingMode, setLineWidth,
  setStrokingColor, type Color, type PDFFont, type PDFPage,
} from 'pdf-lib';
import {
  loadEditDocument, planLineEdit, writePageContent, writeFormContent,
  type ContentEdit, type EditDocument, type GlyphRef, type TextLine,
} from './pdfTextEditEngine';

export type TargetLang = 'th' | 'en' | 'zh' | 'ja';

/** ตัวแปล: รับข้อความหลายชิ้น คืนคำแปลจำนวนเท่ากัน (null = แปลไม่ได้ คงต้นฉบับ) */
export type Translator = (texts: string[], target: TargetLang) => Promise<(string | null)[]>;

export interface TranslateLayoutResult {
  bytes: Uint8Array;
  /** คู่ต้นฉบับ → คำแปล (ไว้แสดงในหน้าจอ) */
  pairs: { page: number; source: string; target: string }[];
  /** lines = บรรทัดทั้งหมด, candidates = บรรทัดที่ต้องแปลและแทนที่ได้, keptOriginal = ต้องแปลแต่คงต้นฉบับไว้ */
  stats: { pages: number; scannedPages: number; lines: number; candidates: number; translated: number; keptOriginal: number; ocrPages: number };
}

// ---------------- แบ่งบรรทัดเป็นชิ้น ----------------
export type RunKind = 'text' | 'leader';
export interface Run { kind: RunKind; text: string; glyphs: GlyphRef[]; x0: number; x1: number; bold: boolean }

/** ตัวหนา: ฟอนต์ตัวหนา หรือทำตัวหนาด้วยการวาดเส้นขอบ (render mode 2) */
export const glyphBold = (g: GlyphRef) =>
  !!g.font?.bold || /bold|black|heavy|semibold|demi/i.test(g.font?.displayName ?? '') || g.gs?.renderMode === 2;

const LEADER_RE = /^(?:\.{2,}|_{2,}|…+|-{4,}|\s)+$/;

/** ตัวอักษร (ไม่นับตัวเลข/สัญลักษณ์) ตามระบบเขียน */
const countScript = (s: string) => ({
  thai: (s.match(/[฀-๿]/g) || []).length,
  latin: (s.match(/[A-Za-z]/g) || []).length,
  cjk: (s.match(/[぀-ヿ㐀-鿿豈-﫿]/g) || []).length,
});

/** ต้องแปลชิ้นนี้ไหม — มีตัวอักษรของภาษาอื่นที่ไม่ใช่ภาษาเป้าหมาย */
export function needsTranslation(s: string, target: TargetLang): boolean {
  const c = countScript(s);
  if (target === 'th') return c.latin + c.cjk > 0 && !(c.latin <= 2 && c.thai > 0 && c.cjk === 0);
  if (target === 'en') return c.thai + c.cjk > 0;
  return c.thai + c.latin > 1;
}

export function splitRuns(line: TextLine): Run[] {
  const runs: Run[] = [];
  const size = line.fontSize > 0 ? Math.max(...line.glyphs.map(g => g.height || 0), 1) : 10;
  let cur: Run | null = null;
  let prevReal: GlyphRef | null = null;
  // แยกชิ้นตามตัวอักษร: เส้นนำ (จุด/ขีดล่าง) กับข้อความ และตัดเมื่อช่องห่างกว้าง (คอลัมน์)
  const classOf = (g: GlyphRef): RunKind => (/^[._…]$/.test(g.uni) ? 'leader' : 'text');
  for (const g of line.glyphs) {
    const isSpace = /^\s$/.test(g.uni);
    const gap = prevReal ? g.bbox[0] - prevReal.bbox[2] : 0;
    const k: RunKind = isSpace && cur ? cur.kind : classOf(g);
    const wideGap = prevReal && !isSpace && gap > size * 1.6;
    const b: boolean = isSpace && cur ? (cur as Run).bold : glyphBold(g);
    // แยกชิ้นเมื่อ: ชนิดเปลี่ยน (ข้อความ/เส้นนำ), น้ำหนักตัวอักษรเปลี่ยน (เช่น "ข้อ 1." ตัวหนา), หรือช่องห่างกว้าง
    if (!cur || (k !== cur.kind && !isSpace) || (b !== cur.bold && !isSpace) || wideGap) {
      cur = { kind: k, text: '', glyphs: [], x0: g.bbox[0], x1: g.bbox[2], bold: b };
      runs.push(cur);
    }
    cur.text += g.uni;
    cur.glyphs.push(g);
    if (!isSpace) { cur.x1 = Math.max(cur.x1, g.bbox[2]); prevReal = g; }
  }
  // เส้นนำสั้น ๆ (". " หรือ ".." ท้ายประโยค) รวมเป็นข้อความ
  for (let i = 0; i < runs.length; i++) {
    const r = runs[i];
    if (r.kind === 'leader' && r.text.replace(/\s/g, '').length < 3) r.kind = 'text';
  }
  const merged: Run[] = [];
  for (const r of runs) {
    const last = merged[merged.length - 1];
    const gap = last ? r.x0 - last.x1 : 0;
    if (last && last.kind === r.kind && last.bold === r.bold && gap <= size * 1.6) { last.text += r.text; last.glyphs.push(...r.glyphs); last.x1 = Math.max(last.x1, r.x1); }
    else merged.push(r);
  }
  for (const r of merged) if (r.kind === 'text' && LEADER_RE.test(r.text)) r.kind = 'leader';
  return merged.filter(r => r.text.trim());
}

// ---------------- สี / ตัวหนา จาก graphics state เดิม ----------------
function colorOf(g: GlyphRef): Color {
  const op = g.gs?.fillAsStroke?.trim();
  const n = op ? op.split(/\s+/).slice(0, -1).map(Number) : [];
  if (op?.endsWith(' G') && n.length === 1) return grayscale(n[0]);
  if (op?.endsWith(' RG') && n.length === 3) return rgb(n[0], n[1], n[2]);
  if (op?.endsWith(' K') && n.length === 4) return cmyk(n[0], n[1], n[2], n[3]);
  return grayscale(0);
}

/**
 * WOFF 1.0 → TrueType/OpenType ธรรมดา (คลายบีบอัดแต่ละตาราง) — ตัวตัดฟอนต์ของ pdf-lib/fontkit
 * ตัด WOFF ตรง ๆ แล้วรูปตัวอักษรเพี้ยน (เหลือแค่ตัวแรก) จึงต้องแปลงเป็น sfnt ก่อนฝัง
 * ไม่ใช่ WOFF คืนไฟล์เดิม
 */
export async function woffToSfnt(bytes: Uint8Array): Promise<Uint8Array> {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length < 44 || dv.getUint32(0) !== 0x774f4646 /* 'wOFF' */) return bytes;
  const flavor = dv.getUint32(4);
  const numTables = dv.getUint16(12);
  const inflate = async (data: Uint8Array): Promise<Uint8Array> => {
    const ds = new (globalThis as any).DecompressionStream('deflate');
    const out = await new Response(new Blob([data as any]).stream().pipeThrough(ds)).arrayBuffer();
    return new Uint8Array(out);
  };
  const tables: { tag: number; checksum: number; data: Uint8Array }[] = [];
  for (let i = 0; i < numTables; i++) {
    const e = 44 + i * 20;
    const tag = dv.getUint32(e), off = dv.getUint32(e + 4), comp = dv.getUint32(e + 8), orig = dv.getUint32(e + 12), checksum = dv.getUint32(e + 16);
    const raw = bytes.subarray(off, off + comp);
    tables.push({ tag, checksum, data: comp < orig ? await inflate(raw) : raw.slice() });
  }
  tables.sort((a, b) => a.tag - b.tag);
  let pow = 1, log = 0;
  while (pow * 2 <= numTables) { pow *= 2; log++; }
  const headerLen = 12 + numTables * 16;
  const total = headerLen + tables.reduce((s, t) => s + ((t.data.length + 3) & ~3), 0);
  const out = new Uint8Array(total);
  const ov = new DataView(out.buffer);
  ov.setUint32(0, flavor); ov.setUint16(4, numTables); ov.setUint16(6, pow * 16); ov.setUint16(8, log); ov.setUint16(10, numTables * 16 - pow * 16);
  let off = headerLen;
  tables.forEach((t, i) => {
    const r = 12 + i * 16;
    ov.setUint32(r, t.tag); ov.setUint32(r + 4, t.checksum); ov.setUint32(r + 8, off); ov.setUint32(r + 12, t.data.length);
    out.set(t.data, off);
    off += (t.data.length + 3) & ~3;
  });
  return out;
}

/**
 * ชุดฟอนต์สำหรับวาดคำแปล: ฟอนต์หลัก (ของภาษาเป้าหมาย) + ฟอนต์สำรอง (เช่น Sarabun สำหรับตัวเลข/ละติน/ไทยที่ฟอนต์หลักไม่มี)
 * แต่ละตัวอักษรใช้ฟอนต์แรกที่มีรูปตัวนั้น
 */
export interface FontStack { list: PDFFont[]; programs: any[]; cache: Map<string, number> }

function fontIndexOf(st: FontStack, ch: string): number {
  const hit = st.cache.get(ch);
  if (hit !== undefined) return hit;
  let idx = -1;
  if (/^\s$/.test(ch)) idx = 0;
  else {
    for (let i = 0; i < st.programs.length; i++) {
      try { if (st.programs[i].glyphForCodePoint(ch.codePointAt(0)).id !== 0) { idx = i; break; } } catch { /* ลองตัวถัดไป */ }
    }
  }
  st.cache.set(ch, idx);
  return idx;
}

/** แบ่งข้อความเป็นช่วงตามฟอนต์ที่ใช้ */
function segmentsOf(st: FontStack, s: string): { font: PDFFont; text: string }[] {
  const out: { font: PDFFont; idx: number; text: string }[] = [];
  for (const ch of s) {
    let idx = fontIndexOf(st, ch);
    if (idx < 0) continue;
    // ช่องว่างใช้ฟอนต์เดียวกับตัวก่อนหน้า (ไม่ตัดช่วงโดยไม่จำเป็น)
    if (/^\s$/.test(ch) && out.length) idx = out[out.length - 1].idx;
    const last = out[out.length - 1];
    if (last && last.idx === idx) last.text += ch;
    else out.push({ font: st.list[idx], idx, text: ch });
  }
  return out;
}

function drawText(page: PDFPage, st: FontStack, s: string, x: number, y: number, size: number, color: Color, bold: boolean) {
  if (!s) return;
  // ห้ามเกินขอบกระดาษ: ยาวเกินขอบขวา (เผื่อ 12pt) → ย่อขนาดให้พอดีเสมอ / อยู่นอกหน้า (บน-ล่าง) → ไม่วาด
  const pw = page.getWidth(), ph = page.getHeight();
  const MARGIN = 12;
  if (y < 2 || y > ph - 2) return;
  if (x < MARGIN) x = MARGIN;
  const w = safeWidth(st, s, size);
  if (x + w > pw - MARGIN && w > 0) size = Math.max(2, size * ((pw - MARGIN - x) / w));
  const put = () => {
    let cx = x;
    for (const seg of segmentsOf(st, s)) {
      try { page.drawText(seg.text, { x: cx, y, size, font: seg.font, color }); } catch { /* ข้ามช่วงที่วาดไม่ได้ */ }
      try { cx += seg.font.widthOfTextAtSize(seg.text, size); } catch { cx += seg.text.length * size * 0.5; }
    }
  };
  if (!bold) { put(); return; }
  page.pushOperators(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.FillAndOutline), setLineWidth(size * 0.035), setStrokingColor(color));
  put();
  page.pushOperators(popGraphicsState());
}

function safeWidth(st: FontStack, s: string, size: number): number {
  let w = 0;
  for (const seg of segmentsOf(st, s)) { try { w += seg.font.widthOfTextAtSize(seg.text, size); } catch { w += seg.text.length * size * 0.5; } }
  return w;
}

/** ตัดตัวอักษรที่ไม่มีฟอนต์ไหนวาดได้ (กันการวาดล้มทั้งชิ้น) */
function sanitize(st: FontStack, s: string): string {
  let out = '';
  for (const ch of s) out += fontIndexOf(st, ch) >= 0 ? ch : ch.trim() ? '' : ' ';
  return out.replace(/\s+/g, ' ').trim();
}

/** บรรทัดจาก OCR — พิกัด PDF (point, แกน y ขึ้น) */
export interface OcrWord { text: string; bbox: [number, number, number, number]; /** ความมั่นใจของ OCR 0–100 */ conf?: number }
/** บรรทัดจาก OCR พร้อมคำ (ใช้แยกช่วงตามช่องห่าง เช่น ป้ายแบบฟอร์ม / คอลัมน์ / เส้นนำจุด) */
export interface OcrLine { text: string; bbox: [number, number, number, number]; baseline: number; words?: OcrWord[] }

type Box = [number, number, number, number];
/** ชิ้นข้อความจาก OCR ที่จะแปล + ขอบขวาที่วางคำแปลได้ (ไม่ทับเส้นนำจุด/ชิ้นถัดไปในภาพ) */
interface OcrSeg { text: string; bbox: Box; baseline: number; right: number; whole: boolean; confSum: number; confN: number }

/** เส้นนำจุด/ขีด (อย่างน้อย 3 ตัว) — เครื่องหมายเดี่ยว เช่น , : ไม่นับ (ไม่งั้นบรรทัดถูกตัดเป็นชิ้นโดยไม่จำเป็น) */
const isLeaderWord = (t: string) => /^[.\-_…·•]{3,}$/.test(t.replace(/\s/g, ''));

/**
 * แยกบรรทัด OCR เป็นชิ้นตามช่องห่างกว้าง/เส้นนำจุด แล้วต่อบรรทัดที่ตัดคำต่อกันเป็นย่อหน้า
 * ผลคือรายการย่อหน้า แต่ละย่อหน้ามีชิ้นตามบรรทัดเดิม (ตำแหน่ง/ขนาดเดิม)
 */
function groupOcrLines(lines: OcrLine[], pageW: number): OcrSeg[][] {
  const segsByLine: OcrSeg[][] = [];
  for (const l of lines) {
    const h = l.bbox[3] - l.bbox[1];
    // ตัดเศษจากเส้นขอบหน้า/รูเจาะกระดาษ ("|", ")", "(") ที่ OCR อ่านติดหัวบรรทัด — ไม่ใช่ข้อความ ไม่ใช่ตัวคั่น
    const raw = (l.words?.length ? l.words : [{ text: l.text, bbox: l.bbox }]).filter(w => w.text.trim() && !/^[|()[\]{}]+$/.test(w.text.trim()));
    if (!raw.length) continue;
    // คำที่ OCR อ่านติดกับเส้นนำจุด (เช่น "ชื่อ......") แยกเป็นข้อความ + เส้นนำ (ประมาณตำแหน่งตามสัดส่วนตัวอักษร)
    const words: OcrWord[] = [];
    for (const w of raw) {
      const m = /^(.*?[^.…_\s])([.…_]{3,}.*)$/.exec(w.text) || /^([.…_]{3,})(.*[^.…_\s].*)$/.exec(w.text);
      if (!m) { words.push(w); continue; }
      const [, a, b] = m;
      const xm = w.bbox[0] + (w.bbox[2] - w.bbox[0]) * (a.length / w.text.length);
      words.push({ text: a, bbox: [w.bbox[0], w.bbox[1], xm, w.bbox[3]] }, { text: b, bbox: [xm, w.bbox[1], w.bbox[2], w.bbox[3]] });
    }
    const segs: OcrSeg[] = [];
    const stops: number[] = []; // ตำแหน่งเริ่มของเส้นนำจุด/ชิ้นถัดไป — ใช้เป็นขอบขวา
    let cur: { words: OcrWord[] } | null = null;
    let prev: OcrWord | null = null;
    for (const w of words) {
      if (isLeaderWord(w.text)) { stops.push(w.bbox[0]); cur = null; prev = w; continue; }
      const gap = prev ? w.bbox[0] - prev.bbox[2] : 0;
      if (!cur || (prev && gap > Math.max(h * 1.2, 10))) {
        if (cur) stops.push(w.bbox[0]);
        cur = { words: [] };
        segs.push({ text: '', bbox: [w.bbox[0], l.bbox[1], w.bbox[2], l.bbox[3]], baseline: l.baseline, right: 0, whole: false, confSum: 0, confN: 0 });
      }
      cur.words.push(w);
      { const sg0 = segs[segs.length - 1]; sg0.confSum += w.conf ?? 100; sg0.confN++; }
      const sg = segs[segs.length - 1];
      // OCR ภาษาไทยมักแยกเป็นทีละตัว/ทีละพยางค์ — ช่องห่างแคบระหว่างอักษรไทย = คำเดียวกัน (ไม่เว้นวรรค)
      const tight = prev && !isLeaderWord(prev.text) && w.bbox[0] - prev.bbox[2] < h * 0.4
        && /[\u0E00-\u0E7F]$/.test(sg.text) && /^[\u0E00-\u0E7F]/.test(w.text);
      sg.text = !sg.text ? w.text : tight ? sg.text + w.text : `${sg.text} ${w.text}`;
      sg.bbox = [Math.min(sg.bbox[0], w.bbox[0]), Math.min(sg.bbox[1], w.bbox[1]), Math.max(sg.bbox[2], w.bbox[2]), Math.max(sg.bbox[3], w.bbox[3])];
      prev = w;
    }
    for (const sg of segs) {
      const nextStop = stops.filter(x => x > sg.bbox[2] - 1).sort((a, b) => a - b)[0];
      sg.right = nextStop !== undefined ? nextStop - 2 : pageW - 18;
      sg.text = sg.text.replace(/\s+/g, ' ').trim();
    }
    if (segs.length === 1 && !stops.length) segs[0].whole = true;
    segsByLine.push(segs);
  }
  // ย่อหน้า: บรรทัดที่เป็นชิ้นเดียวเต็มความกว้างคอลัมน์ ต่อกับบรรทัดถัดไปที่ชิดซ้ายเดียวกัน ระยะบรรทัดปกติ
  const all = segsByLine.flat();
  const xs = all.map(sg => sg.bbox[2]).sort((a, b) => a - b);
  const colRight = xs[Math.floor(xs.length * 0.9)] ?? pageW;
  const paras: OcrSeg[][] = [];
  for (const segs of segsByLine) {
    for (const sg of segs) {
      const last = paras[paras.length - 1];
      const a = last?.[last.length - 1];
      const h = sg.bbox[3] - sg.bbox[1];
      const ha = a ? a.bbox[3] - a.bbox[1] : 0;
      const ok = a && a.whole && sg.whole
        && a.baseline - sg.baseline > ha * 0.8 && a.baseline - sg.baseline < ha * 2.2
        && Math.abs(ha - h) < ha * 0.35
        && a.bbox[2] >= colRight - ha * 3
        && (last.length === 1 ? sg.bbox[0] <= a.bbox[0] + ha && sg.bbox[0] >= a.bbox[0] - ha * 8 : Math.abs(sg.bbox[0] - last[1].bbox[0]) <= ha * 1.2);
      if (ok) last.push(sg); else paras.push([sg]);
    }
  }
  return paras;
}

/** ภาพหน้าต้นฉบับ (RGBA) — ใช้ตรวจว่าข้อความมองเห็นจริงไหม และอ่านสีตัวอักษรจริง */
export interface PageRaster {
  width: number; height: number; data: Uint8ClampedArray;
  /** พิกเซลต่อ point */
  scale: number;
  /** ขอบซ้าย/บนของพื้นที่ที่เรนเดอร์ (พิกัด PDF) — ค่าเริ่มต้น 0 / ความสูงหน้า */
  viewLeft?: number; viewTop?: number;
}

export interface TranslateLayoutOptions {
  /** ฟอนต์ที่ใช้วาดคำแปล (ต้องมีตัวอักษรของภาษาเป้าหมาย) — ไทย/อังกฤษใช้ Sarabun; ต้องเป็นโครงร่าง TrueType (TTF/WOFF) */
  fontBytes: Uint8Array;
  /** ฟอนต์สำรองสำหรับตัวที่ฟอนต์หลักไม่มี (เช่น Sarabun ให้ตัวเลข/ไทยในเอกสารจีน-ญี่ปุ่น) */
  fallbackFontBytes?: Uint8Array;
  /** เรนเดอร์หน้าต้นฉบับ (ไม่บังคับ แต่ควรมี): ข้ามข้อความที่ซ่อนอยู่ (ถูกตัด/สีขาวบนขาว) และใช้สีตัวอักษรจริง */
  rasterPage?: (pageIndex: number) => Promise<PageRaster | null>;
  /**
   * OCR หน้าภาพสแกน (ไม่บังคับ): หน้าที่ไม่มีข้อความจริงที่มองเห็น (ภาพล้วน หรือภาพ + ชั้นข้อความ OCR ที่ซ่อนไว้)
   * จะอ่านตำแหน่งบรรทัดจากภาพ แล้วปิดข้อความเดิมด้วยสีกระดาษ + วางคำแปลที่ตำแหน่ง/ขนาดเดิม
   */
  ocrPage?: (pageIndex: number) => Promise<OcrLine[] | null>;
  onProgress?: (done: number, total: number) => void;
}

/** สีหมึกในกรอบ: พื้น = สีที่พบมากสุด, หมึก = พิกเซลที่ต่างจากพื้นมากสุด (null = ไม่มีหมึก → ข้อความซ่อนอยู่) */
export function inkInBox(r: PageRaster, pageH: number, bbox: [number, number, number, number]): Color | null {
  const L = r.viewLeft ?? 0, T = r.viewTop ?? pageH;
  const x0 = Math.max(0, Math.floor((bbox[0] - L) * r.scale)), x1 = Math.min(r.width - 1, Math.ceil((bbox[2] - L) * r.scale));
  const y0 = Math.max(0, Math.floor((T - bbox[3]) * r.scale)), y1 = Math.min(r.height - 1, Math.ceil((T - bbox[1]) * r.scale));
  if (x1 <= x0 || y1 <= y0) return null;
  const hist = new Map<number, number>();
  for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) {
    const i = (y * r.width + x) * 4;
    const key = ((r.data[i] >> 4) << 8) | ((r.data[i + 1] >> 4) << 4) | (r.data[i + 2] >> 4);
    hist.set(key, (hist.get(key) || 0) + 1);
  }
  let bgKey = 0, best = -1;
  for (const [k, n] of hist) if (n > best) { best = n; bgKey = k; }
  const bg = [((bgKey >> 8) & 15) * 17, ((bgKey >> 4) & 15) * 17, (bgKey & 15) * 17];
  let far = 0, ink: number[] | null = null;
  for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) {
    const i = (y * r.width + x) * 4;
    const d = Math.abs(r.data[i] - bg[0]) + Math.abs(r.data[i + 1] - bg[1]) + Math.abs(r.data[i + 2] - bg[2]);
    if (d > far) { far = d; ink = [r.data[i], r.data[i + 1], r.data[i + 2]]; }
  }
  if (!ink || far < 90) return null;
  return rgb(ink[0] / 255, ink[1] / 255, ink[2] / 255);
}

/**
 * เส้นตั้ง (เส้นตาราง/กรอบ/ช่องติ๊ก) ทางขวาของ x ในแถบความสูงของบรรทัด — คืนพิกัด x (pt) ของเส้นแรกที่พบ หรือ maxX
 * เส้นตั้ง = คอลัมน์พิกเซลที่เข้มเกือบตลอดความสูงของแถบ (ตัวอักษรไม่เข้มต่อเนื่องเต็มความสูงแบบนี้)
 */
function ruleRightOf(r: PageRaster, pageH: number, x: number, yBottom: number, yTop: number, maxX: number): number {
  const L = r.viewLeft ?? 0, T = r.viewTop ?? pageH;
  const py0 = Math.max(0, Math.floor((T - yTop) * r.scale) + 1), py1 = Math.min(r.height - 1, Math.ceil((T - yBottom) * r.scale) - 1);
  if (py1 - py0 < 3) return maxX;
  const from = Math.max(0, Math.ceil((x - L) * r.scale) + 1), to = Math.min(r.width - 1, Math.floor((maxX - L) * r.scale));
  for (let px = from; px <= to; px++) {
    let dark = 0;
    for (let py = py0; py <= py1; py++) {
      const i = (py * r.width + px) * 4;
      if (r.data[i] * 0.3 + r.data[i + 1] * 0.59 + r.data[i + 2] * 0.11 < 150) dark++;
    }
    if (dark >= (py1 - py0 + 1) * 0.9) return px / r.scale + L;
  }
  return maxX;
}

/** สีพื้น (สีที่พบมากที่สุด) ในกรอบ — ใช้เป็นสีกระดาษปิดข้อความเดิมในภาพสแกน */
/** สัดส่วนพิกเซลที่เป็น "หมึกสี" (แดง/น้ำเงิน ของตราประทับ ลายเซ็น) ในกรอบ — ใช้กันไม่ให้ปิดทับตรา/ลายเซ็น */
function coloredShare(r: PageRaster, pageH: number, bbox: [number, number, number, number]): number {
  const L = r.viewLeft ?? 0, T = r.viewTop ?? pageH;
  const x0 = Math.max(0, Math.floor((bbox[0] - L) * r.scale)), x1 = Math.min(r.width - 1, Math.ceil((bbox[2] - L) * r.scale));
  const y0 = Math.max(0, Math.floor((T - bbox[3]) * r.scale)), y1 = Math.min(r.height - 1, Math.ceil((T - bbox[1]) * r.scale));
  let n = 0, c = 0;
  for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) {
    const i = (y * r.width + x) * 4;
    const R = r.data[i], G = r.data[i + 1], B = r.data[i + 2];
    n++;
    if (Math.max(R, G, B) - Math.min(R, G, B) > 70 && Math.min(R, G, B) < 200) c++;
  }
  return n ? c / n : 0;
}

function paperInBox(r: PageRaster, pageH: number, bbox: [number, number, number, number]): Color {
  const L = r.viewLeft ?? 0, T = r.viewTop ?? pageH;
  const x0 = Math.max(0, Math.floor((bbox[0] - L) * r.scale)), x1 = Math.min(r.width - 1, Math.ceil((bbox[2] - L) * r.scale));
  const y0 = Math.max(0, Math.floor((T - bbox[3]) * r.scale)), y1 = Math.min(r.height - 1, Math.ceil((T - bbox[1]) * r.scale));
  const hist = new Map<number, [number, number, number, number]>();
  for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) {
    const i = (y * r.width + x) * 4;
    const key = ((r.data[i] >> 3) << 10) | ((r.data[i + 1] >> 3) << 5) | (r.data[i + 2] >> 3);
    const e = hist.get(key);
    if (e) { e[0]++; e[1] += r.data[i]; e[2] += r.data[i + 1]; e[3] += r.data[i + 2]; } else hist.set(key, [1, r.data[i], r.data[i + 1], r.data[i + 2]]);
  }
  let best: [number, number, number, number] | null = null;
  for (const e of hist.values()) if (!best || e[0] > best[0]) best = e;
  if (!best) return rgb(1, 1, 1);
  return rgb(best[1] / best[0] / 255, best[2] / best[0] / 255, best[3] / best[0] / 255);
}

/**
 * ข้อความที่วาดด้วยความทึบเกือบศูนย์ (ExtGState /ca ≈ 0) — เช่น ชั้นข้อความ OCR ที่ซ่อนไว้บนภาพสแกน
 * หา gs ล่าสุดที่มีผลกับคำสั่งวาด (ย้อนในบล็อก q…Q เดียวกัน) แล้วดูค่า /ca ใน Resources ของหน้า
 */
export function invisibleByAlpha(ed: EditDocument, line: TextLine): boolean {
  if (line.unit !== -1) return false;
  const ops = ed.pages[line.pageIndex].ops;
  const g = line.glyphs.find(x => !x.virtual);
  if (!g) return false;
  const res = ed.doc.getPage(line.pageIndex).node.Resources();
  const ext = res?.lookup(PDFName.of('ExtGState'));
  if (!(ext instanceof PDFDict)) return false;
  let depth = 0;
  for (let i = g.opIdx - 1; i >= 0; i--) {
    const op = ops[i];
    if (op.op === 'Q') depth++;
    else if (op.op === 'q') { if (depth === 0) continue; depth--; }
    else if (op.op === 'gs' && depth === 0) {
      const name = op.operands[0];
      if (!name || name.t !== 'name') return false;
      const gsd = ext.lookup(PDFName.of(name.v.replace(/^\//, '')));
      if (!(gsd instanceof PDFDict)) return false;
      const ca = gsd.lookup(PDFName.of('ca'));
      return ca instanceof PDFNumber && ca.asNumber() < 0.05;
    }
  }
  return false;
}

// ---------------- ขนาดตัวอักษรที่มองเห็นเท่าเดิม ----------------
/** ตัวอ้างอิงที่ไม่มีหาง/หัวสูง — เทียบความสูงหมึกระหว่างฟอนต์เดิมกับฟอนต์คำแปล */
const REF_CHARS = 'กนอบมรคงจชดตทปพยลวสหacemnorsuvwxz0123456789';
function inkTopEm(program: any, gid: number | null): number | null {
  if (!program || gid === null) return null;
  try {
    const g = program.getGlyph(gid);
    const top = g?.bbox?.maxY;
    if (g && g.id !== 0 && Number.isFinite(top) && top > 0) return (top * 1000) / (program.unitsPerEm || 1000);
  } catch { /* ไม่มีรูป */ }
  return null;
}
/** ตัวคูณขนาด: ฟอนต์เดิมสูงเท่าไรเทียบกับฟอนต์คำแปล (เช่น AngsanaUPC 14pt ≈ Sarabun 9pt) */
function visualRatio(glyphs: GlyphRef[], target: any): number {
  const rs: number[] = [];
  for (const g of glyphs) {
    if (g.virtual || !REF_CHARS.includes(g.uni)) continue;
    const a = inkTopEm(g.font.program, g.font.codeToGid(g.code));
    let b: number | null = null;
    try { const tg = target.glyphForCodePoint(g.uni.codePointAt(0)); b = inkTopEm(target, tg?.id ?? null); } catch { /* ไม่มี */ }
    if (a && b) rs.push(a / b);
    if (rs.length >= 8) break;
  }
  if (rs.length) { rs.sort((x, y) => x - y); return Math.min(1.6, Math.max(0.45, rs[Math.floor(rs.length / 2)])); }
  // ไม่มีโปรแกรมฟอนต์ให้วัด: ฟอนต์ไทยตระกูล UPC/New/TH ตัวเล็กกว่า Sarabun ราว 0.65 เท่า
  const names = glyphs.map(g => g.font.displayName).join(' ');
  return /angsana|cordia|browallia|eucrosia|freesia|iris|jasmine|kodchiang|lily|dillenia|TH ?Sarabun|THSarabun|TH ?Niramit|TH ?K2D|TH ?Chakra/i.test(names) ? 0.65 : 1;
}

/**
 * ลบบรรทัดนี้จากต้นทางได้ไหม — ตัวแก้ข้อความล็อกบรรทัดที่ฟอนต์ไม่ได้ฝัง (เพราะพิมพ์ใหม่ด้วยฟอนต์เดิมไม่ได้)
 * แต่การแปลแค่ "ลบ" รหัสเดิมแล้ววาดด้วยฟอนต์ของเราเอง จึงลบได้; เหตุอื่น (ชั้นที่ใช้ร่วมหลายหน้า, Type3 ฯลฯ) ยังล็อก
 */
export function removableLine(line: TextLine): boolean {
  if (line.editable) return true;
  const notEmbedded = (r?: string) => /ไม่ได้ฝัง/.test(r ?? '');
  return notEmbedded(line.reason) && line.glyphs.every(g => g.font.editable || (!g.font.embedded && notEmbedded(g.font.reason)));
}

/** คำแปลตายตัวของหัวข้อเลขข้อ ("ข้อ 1." / "Clause 1" / "第1条") — ให้สม่ำเสมอทั้งเอกสาร */
export function fixedTranslation(src: string, target: TargetLang): string | null {
  const m = /^(?:ข้อ(?:ที่)?|clause|article|section|第)\s*(\d+)\s*(?:[.:)]|条)?$/i.exec(src.trim());
  if (!m) return null;
  const n = m[1];
  const isThai = src.trim().startsWith('ข้อ');
  if (target === 'th') return isThai ? null : `ข้อ ${n}.`;
  if (target === 'en') return /^(clause|article|section)/i.test(src.trim()) ? null : `Clause ${n}.`;
  return src.trim().startsWith('第') ? null : `第${n}条`;
}

/** ต่อข้อความสองบรรทัดของย่อหน้าเดียวกัน — ภาษาไทยตัดบรรทัดกลางประโยคโดยไม่มีช่องว่าง */
function joinWrapped(a: string, b: string): string {
  const A = a.trimEnd(), B = b.trimStart();
  if (/[฀-๿]$/.test(A) && /^[฀-๿]/.test(B)) return A + B;
  if (A.endsWith('-') && /^[a-z]/.test(B)) return A.slice(0, -1) + B;
  return `${A} ${B}`;
}

/** ตัดคำของคำแปลตามภาษา (เว้นวรรคเป็นโทเค็นแยก) */
function tokensOf(s: string, target: TargetLang): string[] {
  try {
    const seg = new (Intl as any).Segmenter(target === 'zh' ? 'zh' : target, { granularity: 'word' });
    return [...seg.segment(s)].map((x: any) => x.segment);
  } catch { return s.split(/(\s+)/).filter(Boolean); }
}

interface Slot { x: number; right: number; y: number }

/** จัดคำแปลลงช่องบรรทัดเดิม (จำนวนบรรทัดเดิม ตำแหน่งเดิม) — ไม่พอให้ย่อขนาดทีละขั้น ไม่ต่ำกว่า minScale */
function reflow(font: FontStack, text: string, target: TargetLang, slots: Slot[], size0: number, minScale = 0.6): { lines: string[]; size: number } {
  const toks = tokensOf(text, target);
  let best: { lines: string[]; size: number } | null = null;
  for (let sc = 1; sc >= minScale - 1e-6; sc -= 0.05) {
    const size = size0 * sc;
    const lines: string[] = [];
    let cur = '';
    let li = 0;
    let overflow = false;
    for (const t of toks) {
      const slot = slots[Math.min(li, slots.length - 1)];
      const cand = cur + t;
      if (!cur.trim() && !t.trim()) continue; // ไม่เริ่มบรรทัดด้วยช่องว่าง
      if (safeWidth(font, cand.trimEnd(), size) <= slot.right - slot.x || !cur.trim()) { cur = cand; continue; }
      if (li >= slots.length - 1) { overflow = true; cur = cand; continue; }
      lines.push(cur.trimEnd());
      li++;
      cur = t.trim() ? t : '';
    }
    lines.push(cur.trimEnd());
    const fits = !overflow && lines.every((l, i) => safeWidth(font, l, size) <= slots[Math.min(i, slots.length - 1)].right - slots[Math.min(i, slots.length - 1)].x + 0.5);
    best = { lines, size };
    if (fits) return best;
  }
  // ย่อสุดแล้วยังไม่พอ: ตัดบรรทัดต่อใต้บรรทัดสุดท้าย (ดีกว่าล้นขอบกระดาษ)
  const size = size0 * minScale;
  const last = slots[slots.length - 1];
  const lines: string[] = [];
  let cur = '';
  for (const t of toks) {
    const slot = slots[Math.min(lines.length, slots.length - 1)] ?? last;
    if (!cur.trim() && !t.trim()) continue;
    if (safeWidth(font, (cur + t).trimEnd(), size) <= slot.right - slot.x || !cur.trim()) { cur += t; continue; }
    lines.push(cur.trimEnd());
    cur = t.trim() ? t : '';
  }
  lines.push(cur.trimEnd());
  return { lines, size };
}

export async function translatePdfPreservingLayout(
  input: ArrayBuffer | Uint8Array,
  target: TargetLang,
  translator: Translator,
  o: TranslateLayoutOptions,
): Promise<TranslateLayoutResult> {
  const buf = input instanceof Uint8Array ? input.slice().buffer : input.slice(0);
  const ed: EditDocument = await loadEditDocument(buf);
  const pairs: TranslateLayoutResult['pairs'] = [];
  const stats = { pages: ed.pages.length, scannedPages: ed.pages.filter(p => p.isScanned).length, lines: 0, candidates: 0, translated: 0, keptOriginal: 0, ocrPages: 0 };

  const fontkit = await import('@pdf-lib/fontkit');
  const fk = (fontkit as any).default || fontkit;
  ed.doc.registerFontkit(fk);
  // ฝังเฉพาะตัวที่ใช้ (subset) — ฟอนต์ต้องเป็นโครงร่าง TrueType: CFF แบบ CID (เช่น Noto Sans CJK .otf) pdf-lib ฝังแล้วรูปผิด
  const primaryBytes = await woffToSfnt(o.fontBytes);
  const targetProgram = fk.create(primaryBytes);
  // ฟอนต์ใหญ่ (จีน/ญี่ปุ่น หลายพันตัว): ตัวตัดฟอนต์ของ fontkit ทำรูปหาย (เหลือบางตัว) → ฝังทั้งไฟล์ (+~1.6 MB)
  // ฟอนต์เล็ก (Sarabun ฯลฯ) ตัดเฉพาะตัวที่ใช้ตามปกติ
  const subsetOk = (p: any) => (p?.numGlyphs ?? 0) < 3000;
  const font: FontStack = { list: [await ed.doc.embedFont(primaryBytes, { subset: subsetOk(targetProgram) })], programs: [targetProgram], cache: new Map() };
  if (o.fallbackFontBytes) {
    const fb = await woffToSfnt(o.fallbackFontBytes);
    const fp = fk.create(fb);
    font.list.push(await ed.doc.embedFont(fb, { subset: subsetOk(fp) }));
    font.programs.push(fp);
  }
  const rasters = new Map<number, PageRaster | null>();
  const rasterOf = async (p: number) => {
    if (!o.rasterPage) return null;
    if (!rasters.has(p)) rasters.set(p, await o.rasterPage(p).catch(() => null));
    return rasters.get(p) ?? null;
  };
  const pageH = (p: number) => ed.doc.getPage(p).getHeight();
  const norm = (s: string) => s.replace(/\s+/g, ' ').trim();

  // ---------- 1) บรรทัดที่ต้องแปล: มองเห็นจริง + ลบจากต้นทางได้ ----------
  interface LineJob {
    line: TextLine; runs: Run[]; translate: boolean[]; edits: ContentEdit[]; unitKey: string;
    g0: GlyphRef; h0: number; size0: number; y: number; color: Color;
    /** index ของชิ้น "เนื้อความ" (ชิ้นข้อความสุดท้ายที่แปล) — ใช้ต่อเป็นย่อหน้า; −1 = ไม่มี */
    body: number; para?: Para;
    limitAfter: (x: number, withText?: boolean) => number;
  }
  interface Para { jobs: LineJob[]; text: string }
  const jobs: LineJob[] = [];
  const unitEdits = new Map<string, ContentEdit[]>();
  /** จำนวนบรรทัดข้อความจริงที่มองเห็นในแต่ละหน้า (0 = หน้าภาพ/สแกน — ใช้ OCR) */
  const visibleLines = new Map<number, number>();
  for (const pg of ed.pages) {
    const raster = pg.isScanned ? null : await rasterOf(pg.pageIndex);
    visibleLines.set(pg.pageIndex, 0);
    for (const line of pg.lines) {
      if (!line.glyphs.length || !line.text.trim()) continue;
      stats.lines++;
      // ข้อความที่มองไม่เห็นในต้นฉบับ (ชั้นข้อความซ่อน/OCR โปร่งใส/ถูกตัดขอบ) → ไม่แตะ
      if (line.glyphs.every(g => g.gs?.renderMode === 3 || g.gs?.renderMode === 7) || invisibleByAlpha(ed, line)) continue;
      visibleLines.set(pg.pageIndex, (visibleLines.get(pg.pageIndex) ?? 0) + 1);
      const runs = splitRuns(line);
      const translate = runs.map(r => r.kind === 'text' && needsTranslation(r.text, target));
      if (!translate.some(Boolean)) continue;
      const g0 = line.glyphs.find(g => !g.virtual) ?? line.glyphs[0];
      let color = colorOf(g0);
      if (raster) {
        const c = inkInBox(raster, pageH(line.pageIndex), line.bbox);
        if (!c) continue;
        color = c;
      }
      const plan = removableLine(line) ? planLineEdit(ed, { ...line, editable: true }, '') : null;
      if (!plan?.ok || !plan.edits) { stats.keptOriginal++; continue; }
      const unitKey = `${line.pageIndex}:${line.unit}`;
      const list = unitEdits.get(unitKey) ?? [];
      if (plan.edits.some(e => list.some(x => e.start < x.end && x.start < e.end))) { stats.keptOriginal++; continue; }
      list.push(...plan.edits);
      unitEdits.set(unitKey, list);

      const h0 = g0.height || line.fontSize || 10;
      const size0 = Math.max(4, Math.min(72, h0 * visualRatio(line.glyphs, targetProgram)));
      const pageW = ed.doc.getPage(line.pageIndex).getWidth();
      const ph = pageH(line.pageIndex);
      const [, ly0, , ly1] = line.bbox;
      const others = pg.lines.filter(l => l !== line && Math.min(ly1, l.bbox[3]) - Math.max(ly0, l.bbox[1]) > (ly1 - ly0) * 0.4);
      // ขอบขวาที่ใช้ได้: ข้อความอื่นระดับเดียวกันทางขวา (รวมค่าที่กรอกทับเส้นจุด) เส้นตาราง/กรอบ หรือขอบหน้า
      /** withText=false: ไม่นับข้อความอื่นเป็นขอบ (ใช้ตัดสินว่าบรรทัด "เต็ม" = ตัดคำต่อบรรทัดถัดไป) */
      const limitAfter = (x: number, withText = true) => {
        let lim = pageW - 18;
        if (withText) for (const l of others) if (l.bbox[0] > x + 1) lim = Math.min(lim, l.bbox[0] - size0 * 0.3);
        if (raster) lim = Math.min(lim, ruleRightOf(raster, ph, x, ly0 + (ly1 - ly0) * 0.15, ly1 - (ly1 - ly0) * 0.15, lim) - size0 * 0.25);
        return lim;
      };
      const last = runs.length - 1;
      const body = runs.every(r => r.kind === 'text') && translate[last] ? last : -1;
      jobs.push({ line, runs, translate, edits: plan.edits, unitKey, g0, h0, size0, y: g0.origin[1], color, body, limitAfter });
    }
  }

  stats.candidates = jobs.length;
  // ---------- 2) ต่อบรรทัดที่ตัดคำต่อกันเป็นย่อหน้า (แปลทั้งประโยค แล้วจัดลงบรรทัดเดิม) ----------
  const paras: Para[] = [];
  const byPage = new Map<number, LineJob[]>();
  for (const j of jobs) byPage.set(j.line.pageIndex, [...(byPage.get(j.line.pageIndex) ?? []), j]);
  for (const [p, list] of byPage) {
    const xs = ed.pages[p].lines.map(l => l.bbox[2]).sort((a, b) => a - b);
    const pageRight = xs[Math.floor(xs.length * 0.9)] ?? ed.doc.getPage(p).getWidth();
    const sorted = list.filter(j => j.body >= 0).sort((a, b) => b.y - a.y || a.line.bbox[0] - b.line.bbox[0]);
    const open: Para[] = [];
    for (const j of sorted) {
      const b = j.runs[j.body];
      const bold = b.bold;
      const host = open.find(pa => {
        const a = pa.jobs[pa.jobs.length - 1];
        const ab = a.runs[a.body];
        const dy = a.y - j.y;
        if (dy < a.h0 * 0.9 || dy > a.h0 * 2.3) return false;
        if (Math.abs(a.h0 - j.h0) > a.h0 * 0.08 || ab.bold !== bold) return false;
        // บรรทัดก่อนหน้า "เต็ม" = ยาวเกือบถึงขอบคอลัมน์ (เส้นตาราง/ขอบข้อความของหน้า) — ไม่นับป้ายอื่นในแถวเดียวกัน
        // (ป้ายสั้น ๆ ของแบบฟอร์มที่วางเรียงกันจะไม่ถูกต่อเป็นย่อหน้า)
        const full = ab.x1 >= Math.min(a.limitAfter(ab.x1, false), pageRight) - a.size0 * 3.5;
        if (!full) return false;
        // บรรทัดที่ 2: ชิดซ้ายไม่เกินจุดเริ่มเนื้อความ และไม่ซ้ายกว่าต้นบรรทัดแรก (รวมคำนำหน้า เช่น "ข้อ 1.") เกินระยะย่อหน้า
        if (pa.jobs.length === 1) return b.x0 <= ab.x0 + 2 && b.x0 >= a.line.bbox[0] - 60;
        return Math.abs(b.x0 - pa.jobs[1].runs[pa.jobs[1].body].x0) <= 2;
      });
      if (host) { host.jobs.push(j); j.para = host; }
      else { const pa: Para = { jobs: [j], text: '' }; j.para = pa; paras.push(pa); open.push(pa); }
      // ย่อหน้าที่อยู่สูงกว่าบรรทัดนี้มากแล้ว ปิดไป
      for (let i = open.length - 1; i >= 0; i--) { const a = open[i].jobs[open[i].jobs.length - 1]; if (a.y - j.y > a.h0 * 2.4) open.splice(i, 1); }
    }
  }
  for (const pa of paras) pa.text = pa.jobs.map(j => j.runs[j.body].text).reduce((acc, t) => (acc ? joinWrapped(acc, t) : t.trim()), '');

  // ---------- 2b) หน้าภาพสแกน: อ่านบรรทัดด้วย OCR (ตำแหน่งจริงจากภาพ) ----------
  /** bodyH = ความสูงบรรทัดเนื้อความของหน้า (ค่ากลาง), textRight = ขอบขวาของเนื้อความในหน้า */
  interface OcrPara { page: number; segs: OcrSeg[]; text: string; bodyH: number; textRight: number }
  const ocrParas: OcrPara[] = [];
  if (o.ocrPage) {
    for (const pg of ed.pages) {
      if ((visibleLines.get(pg.pageIndex) ?? 0) > 0) continue;
      const res = await o.ocrPage(pg.pageIndex).catch(() => null);
      if (!res?.length) continue;
      stats.ocrPages++;
      const lines = res.filter(l => l.text.trim() && l.bbox[2] > l.bbox[0] && l.bbox[3] > l.bbox[1]);
      const hs = lines.map(l => l.bbox[3] - l.bbox[1]).sort((a, b) => a - b);
      const bodyH = hs[Math.floor(hs.length / 2)] ?? 12;
      const rs = lines.map(l => l.bbox[2]).sort((a, b) => a - b);
      const textRight = rs[Math.floor(rs.length * 0.9)] ?? ed.doc.getPage(pg.pageIndex).getWidth() - 36;
      for (const segs of groupOcrLines(lines, ed.doc.getPage(pg.pageIndex).getWidth())) {
        const text = segs.map(sg => sg.text).reduce((acc, t) => (acc ? joinWrapped(acc, t) : t.trim()), '');
        // ชิ้นที่ OCR ไม่มั่นใจ (เช่น ตัวอักษรใต้ตราประทับ) ไม่แปล/ไม่ปิดทับ — คงภาพเดิม
        const conf = segs.reduce((a, sg) => a + sg.confSum, 0) / Math.max(1, segs.reduce((a, sg) => a + sg.confN, 0));
        if (conf >= 45 && needsTranslation(text, target)) ocrParas.push({ page: pg.pageIndex, segs, text, bodyH, textRight });
      }
    }
  }

  // ---------- 3) แปล (ข้อความซ้ำแปลครั้งเดียว) ----------
  const sources = new Set<string>();
  for (const op of ocrParas) sources.add(norm(op.text));
  for (const pa of paras) sources.add(norm(pa.text));
  for (const j of jobs) j.runs.forEach((r, i) => { if (j.translate[i] && i !== j.body) sources.add(norm(r.text)); });
  const out = new Map<string, string | null>();
  // คำแปลตายตัว (เลขข้อ) — ให้ทุกข้อใช้คำเดียวกัน ไม่ส่งแปล
  for (const src of sources) { const fx = fixedTranslation(src, target); if (fx) out.set(src, fx); }
  const uniq = [...sources].filter(t => t && !out.has(t));
  const BATCH = 40;
  for (let i = 0; i < uniq.length; i += BATCH) {
    const part = uniq.slice(i, i + BATCH);
    // ตัวย่อปีพุทธศักราช: บริการแปลมักแปล "พ.ศ." ผิด (we./wa.) → ส่งเป็น "B.E." ไปแทน (คงเลขปีเดิม)
    const res = await translator(target === 'en' ? part.map(t => t.replace(/พ\s*\.\s*ศ\s*\.?(?=\s|\d|$)/g, 'B.E. ').replace(/B\.E\.\s+/g, 'B.E. ')) : part, target);
    part.forEach((s, k) => out.set(s, res[k]?.trim() ? res[k]!.trim() : null));
    o.onProgress?.(Math.min(uniq.length, i + BATCH), uniq.length);
  }

  // ---------- 4) ลบข้อความเดิม — เฉพาะบรรทัดที่แปลได้ (แปลไม่ได้ = คงต้นฉบับทั้งบรรทัด) ----------
  const keep = jobs.filter(j => j.runs.some((r, i) => j.translate[i] && (i === j.body ? out.get(norm(j.para!.text)) : out.get(norm(r.text)))));
  stats.keptOriginal += jobs.length - keep.length;
  const keepSet = new Set(keep);
  const finalEdits = new Map<string, ContentEdit[]>();
  for (const j of keep) finalEdits.set(j.unitKey, [...(finalEdits.get(j.unitKey) ?? []), ...j.edits]);
  for (const [key, edits] of finalEdits) {
    const [p, u] = key.split(':').map(Number);
    if (u >= 0) writeFormContent(ed, ed.pages[p].forms[u], edits);
    else await writePageContent(ed, p, edits);
  }

  // ---------- 5) วาด: ชิ้นนำหน้า/เส้นนำจุด/ชิ้นที่ไม่แปล ตามตำแหน่งเดิม แล้ววางย่อหน้าลงบรรทัดเดิม ----------
  const bodyStart = new Map<LineJob, number>();
  for (const j of keep) {
    const page = ed.doc.getPage(j.line.pageIndex);
    let cursor = -Infinity;
    j.runs.forEach((r, i) => {
      if (i === j.body) return;
      const next = j.runs.slice(i + 1).find(x => x.kind === 'text');
      const nextLeader = j.runs[i + 1]?.kind === 'leader' ? j.runs[i + 1] : null;
      const lim = j.limitAfter(r.x1);
      if (r.kind === 'leader') {
        const x0 = Math.max(r.x0, cursor + 2);
        const dotW = safeWidth(font, '.', j.size0);
        if (r.x1 - x0 >= dotW * 3) drawText(page, font, '.'.repeat(Math.floor((r.x1 - x0) / dotW)), x0, j.y, j.size0, j.color, false);
        cursor = Math.max(cursor, r.x1);
        return;
      }
      const src = norm(r.text);
      const tr = j.translate[i] ? out.get(src) : null;
      const s = sanitize(font, tr ?? r.text.trim());
      if (tr) { stats.translated++; pairs.push({ page: j.line.pageIndex + 1, source: src, target: s }); }
      const x = cursor === -Infinity ? r.x0 : Math.max(r.x0, cursor + j.size0 * 0.25);
      // ชิ้นที่ตามด้วยเนื้อความ (เช่น "ข้อ 1.") ไม่ต้องย่อ — เนื้อความจัดบรรทัดใหม่ เลื่อนตามได้ (กันไว้ ≥ 40% ของบรรทัดให้เนื้อความ)
      const beforeBody = next && j.runs.indexOf(next) === j.body;
      const want = nextLeader ? nextLeader.x1 - j.size0 * 1.2
        : beforeBody ? Math.max(next!.x0 - j.size0 * 0.3, r.x0 + (lim - r.x0) * 0.6)
          : next ? next.x0 - j.size0 * 0.3 : lim;
      const right = Math.max(r.x1, Math.min(want, lim));
      let size = j.size0;
      const w = safeWidth(font, s, size);
      if (w > right - x && right - x > 4) size = Math.max(j.size0 * 0.55, j.size0 * ((right - x) / w));
      drawText(page, font, s, x, j.y, size, j.color, r.bold);
      cursor = x + safeWidth(font, s, size);
    });
    if (j.body >= 0) bodyStart.set(j, cursor === -Infinity ? j.runs[j.body].x0 : Math.max(j.runs[j.body].x0, cursor + j.size0 * 0.25));
  }
  for (const pa of paras) {
    const lines = pa.jobs.filter(j => keepSet.has(j));
    if (!lines.length) continue;
    const src = norm(pa.text);
    const tr = out.get(src);
    const text = sanitize(font, tr ?? src);
    if (tr) { stats.translated++; pairs.push({ page: lines[0].line.pageIndex + 1, source: src, target: text }); }
    const colRight = Math.max(...lines.map(j => j.runs[j.body].x1));
    const slots: Slot[] = lines.map(j => {
      const b = j.runs[j.body];
      const lim = j.limitAfter(b.x1);
      // ย่อหน้าหลายบรรทัด: ไม่เกินขอบขวาของคอลัมน์เดิม / บรรทัดเดียว: ใช้ที่ว่างได้ถึงสิ่งกีดขวางถัดไป
      const right = lines.length > 1 ? Math.max(b.x1, Math.min(colRight, lim)) : Math.max(b.x1, lim);
      return { x: bodyStart.get(j) ?? b.x0, right, y: j.y };
    });
    const first = lines[0];
    const { lines: rows, size } = reflow(font, text, target, slots, first.size0, lines.length > 1 ? 0.6 : 0.55);
    const page = ed.doc.getPage(first.line.pageIndex);
    const bold = first.runs[first.body].bold;
    rows.forEach((row, i) => {
      const s = slots[Math.min(i, slots.length - 1)];
      // คำแปลยาวกว่าจำนวนบรรทัดเดิม (กรณีสุดท้าย) ต่อท้ายบรรทัดสุดท้าย
      if (i < slots.length) drawText(page, font, row, s.x, s.y, size, first.color, bold);
      else drawText(page, font, row, s.x, s.y - size * 1.2 * (i - slots.length + 1), size, first.color, bold);
    });
  }

  // ---------- 6) หน้าภาพสแกน: ปิดเฉพาะข้อความเดิมด้วยสีกระดาษ แล้ววางคำแปลที่ตำแหน่งเดิม ----------
  // - ตัวอักษรขนาดเดียวกันทั้งเอกสาร (ไม่ใหญ่บ้างเล็กบ้าง): ขนาดเนื้อความ × อัตราที่ทุกย่อหน้าวางลงบรรทัดเดิมได้ (ไม่ต่ำกว่า 60%)
  // - ปิดเฉพาะแถบตัวอักษรรอบเส้นฐาน (กรอบ OCR อาจสูงเกินเพราะตรา/ลายเซ็นซ้อน) — ตรา ช่องตัวเลข เส้นตาราง ไม่ถูกแตะ
  // - ขอบขวา: ไม่เกินเส้นตาราง/กรอบในภาพ เส้นนำจุด ชิ้นถัดไป และขอบเนื้อความของหน้า
  const ocrDraw = await Promise.all(ocrParas.map(async op => {
    const src = norm(op.text);
    const tr = out.get(src);
    const text = tr ? sanitize(font, tr) : '';
    const raster = await rasterOf(op.page);
    const ph = pageH(op.page);
    const multi = op.segs.length > 1;
    const colRight = Math.max(...op.segs.map(sg => sg.bbox[2]));
    const margin = Math.max(op.textRight, colRight);
    const slots: Slot[] = op.segs.map(sg => {
      let right = multi ? Math.min(sg.right, Math.max(colRight, sg.bbox[2])) : Math.max(sg.bbox[2], Math.min(sg.right, margin));
      const band = op.bodyH * 0.5;
      if (raster) right = Math.min(right, Math.max(sg.bbox[2], ruleRightOf(raster, ph, sg.bbox[2] + 1, sg.baseline, sg.baseline + band, right) - 2));
      return { x: sg.bbox[0], right, y: sg.baseline };
    });
    return { op, text, slots, raster, ph, multi };
  }));
  // ขนาดเนื้อความของเอกสาร (ค่ากลางของความสูงบรรทัด OCR × 0.72 สำหรับไทย)
  const bodyHs = ocrParas.map(op => op.bodyH).sort((a, b) => a - b);
  const bodyH = bodyHs[Math.floor(bodyHs.length / 2)] ?? 12;
  const baseSize = Math.max(6, Math.min(24, bodyH * 0.72));
  // ขนาดร่วมทั้งเอกสาร: อัตราที่ย่อหน้าส่วนใหญ่ (85%) วางลงบรรทัดเดิมได้ — ไม่ให้ย่อหน้าที่ยากไม่กี่ย่อหน้าทำให้ทั้งเอกสารตัวเล็ก
  const fits: number[] = [];
  for (const d of ocrDraw) {
    if (!d.text || !d.multi) continue;
    fits.push(reflow(font, d.text, target, d.slots, baseSize, 0.6).size / baseSize);
  }
  fits.sort((a, b) => a - b);
  const docScale = fits.length ? fits[Math.floor(fits.length * 0.15)] : 1;
  const SIZE = baseSize * Math.max(0.6, Math.min(1, docScale));
  for (const { op, text, slots, raster, ph } of ocrDraw) {
    if (!text) continue;
    // ทับตราประทับ/ลายเซ็นสี → ไม่แตะ (คงภาพเดิมทั้งย่อหน้า)
    if (raster && op.segs.some(sg => coloredShare(raster, ph, sg.bbox) > 0.03)) continue;
    stats.translated++;
    pairs.push({ page: op.page + 1, source: norm(op.text), target: text });
    const page = ed.doc.getPage(op.page);
    let color: Color = rgb(0, 0, 0);
    for (const sg of op.segs) {
      // แถบตัวอักษร: ใต้เส้นฐาน (สระล่าง) ถึงเหนือเส้นฐาน (สระบน/วรรณยุกต์) ตัดกับกรอบ OCR
      const y0 = Math.max(sg.bbox[1], sg.baseline - op.bodyH * 0.32) - 1;
      const y1 = Math.min(sg.bbox[3], sg.baseline + op.bodyH * 0.88) + 1;
      const box: [number, number, number, number] = [sg.bbox[0] - 1, y0, sg.bbox[2] + 1, y1];
      const bg = raster ? paperInBox(raster, ph, box) : rgb(1, 1, 1);
      const ink = raster ? inkInBox(raster, ph, box) : null;
      if (ink) color = ink;
      page.drawRectangle({ x: box[0], y: box[1], width: box[2] - box[0], height: box[3] - box[1], color: bg });
    }
    // จัดลงบรรทัดเดิมที่ขนาดร่วมของเอกสาร — ย่อหน้าส่วนน้อยที่ยังไม่พอ ย่อเฉพาะย่อหน้านั้น (ไม่ล้นไปทับบรรทัดถัดไป)
    const { lines: rows, size } = reflow(font, text, target, slots, SIZE, 0.6);
    rows.forEach((row, k) => {
      const sl = slots[Math.min(k, slots.length - 1)];
      const y = k < slots.length ? sl.y : sl.y - size * 1.25 * (k - slots.length + 1);
      drawText(page, font, row, sl.x, y, size, color, false);
    });
  }

  const bytes = await ed.doc.save({ useObjectStreams: false });
  return { bytes, pairs, stats };
}
