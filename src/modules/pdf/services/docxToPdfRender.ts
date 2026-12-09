/**
 * Word (.docx) → PDF แบบ "เหมือนที่พิมพ์จาก Word" — จัดหน้าเองจากโครงสร้างเอกสาร (ไม่ใช่ดึงข้อความเปล่า):
 * ขนาดกระดาษ/ระยะขอบ/ส่วน (section), หัว-ท้ายกระดาษ + เลขหน้า, สไตล์ย่อหน้า/ตัวอักษร (สืบทอด basedOn + docDefaults + ธีม),
 * ฟอนต์ (ชุด complex สำหรับไทย) ขนาด หนา เอียง ขีดเส้นใต้ ขีดฆ่า สี ไฮไลต์ ตัวยก/ตัวห้อย, จัดแนว ซ้าย/กลาง/ขวา/เต็มบรรทัด,
 * เยื้อง, ระยะก่อน/หลัง, ระยะบรรทัด (auto/exact/atLeast), แท็บ + เส้นนำ, รายการลำดับ/สัญลักษณ์, เส้นขอบ/สีพื้นย่อหน้า,
 * ตาราง (ความกว้างคอลัมน์ ผสานแนวนอน/ตั้ง เส้นขอบ สีพื้น ระยะในเซลล์ จัดแนวตั้ง หัวตารางซ้ำ), รูปภาพในบรรทัด,
 * รูป/กล่องข้อความที่ยึดตำแหน่ง (anchor), กรอบข้อความ (framePr), ตัวแบ่งหน้า
 * ฟอนต์: ฟอนต์จริงของเอกสารจากเครื่องผู้ใช้ (ถ้าให้ loadFont) ไม่งั้น Sarabun ปรับขนาดตามขนาดที่มองเห็นของฟอนต์ต้นฉบับ (officeFonts.ts)
 */
import JSZip from 'jszip';
import {
  PDFDocument, rgb, degrees, pushGraphicsState, popGraphicsState, setTextRenderingMode, TextRenderingMode, setLineWidth,
  setStrokingColor, type Color, type PDFFont, type PDFPage, type PDFImage,
} from 'pdf-lib';
import { FontBook, visualScale, lineFactor, splitWords, type LoadFontFn } from './officeFonts';

// ============================================================================
// XML → ต้นไม้
// ============================================================================
export interface XNode { n: string; a: Record<string, string>; c: XNode[]; t?: string }

const decode = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
  .replace(/&amp;/g, '&');

export function parseXml(xml: string): XNode {
  const root: XNode = { n: '#root', a: {}, c: [] };
  const stack: XNode[] = [root];
  const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<!DOCTYPE[^>]*>|<\/([^\s>]+)\s*>|<([^\s/>]+)((?:\s+[^\s=>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml))) {
    const top = stack[stack.length - 1];
    if (m[1] !== undefined) top.c.push({ n: '#text', a: {}, c: [], t: m[1] });
    else if (m[2]) { if (stack.length > 1) stack.pop(); }
    else if (m[3]) {
      const a: Record<string, string> = {};
      for (const am of m[4].matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) a[am[1]] = decode(am[2] ?? am[3] ?? '');
      const node: XNode = { n: m[3], a, c: [] };
      top.c.push(node);
      if (!m[5]) stack.push(node);
    } else if (m[6] !== undefined && stack.length > 1) {
      top.c.push({ n: '#text', a: {}, c: [], t: decode(m[6]) });
    }
  }
  return root;
}
const kid = (x: XNode | undefined, n: string) => x?.c.find(c => c.n === n);
const kids = (x: XNode | undefined, n: string) => x?.c.filter(c => c.n === n) ?? [];
const val = (x: XNode | undefined, a = 'w:val') => x?.a[a];
/** ค่าเปิด/ปิด (w:b, w:i …): มีแท็กโดยไม่มีค่า = เปิด */
const onOff = (x: XNode | undefined): boolean | undefined => {
  if (!x) return undefined;
  const v = x.a['w:val'];
  return v === undefined || !/^(0|false|off|none)$/i.test(v);
};
function textContent(x: XNode): string {
  if (x.n === '#text') return x.t ?? '';
  return x.c.map(textContent).join('');
}
const desc = (x: XNode, n: string, out: XNode[] = []): XNode[] => { for (const c of x.c) { if (c.n === n) out.push(c); desc(c, n, out); } return out; };

const tw = (v: string | undefined, d = 0) => (v !== undefined && v !== '' && !Number.isNaN(parseFloat(v)) ? parseFloat(v) / 20 : d);
const emu = (v: string | undefined) => (v ? parseInt(v, 10) / 12700 : 0);

// ============================================================================
// สไตล์
// ============================================================================
type RGB = [number, number, number];
const hex = (v: string | undefined): RGB | null => {
  if (!v || v === 'auto' || !/^[0-9a-f]{6}$/i.test(v)) return null;
  return [parseInt(v.slice(0, 2), 16) / 255, parseInt(v.slice(2, 4), 16) / 255, parseInt(v.slice(4, 6), 16) / 255];
};
const HIGHLIGHT: Record<string, string> = {
  yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '000080', darkCyan: '008080',
  darkGreen: '008000', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: '808080', lightGray: 'C0C0C0', black: '000000', white: 'FFFFFF',
};

interface RunProps {
  font?: string; fontCs?: string; size?: number; sizeCs?: number; bold?: boolean; boldCs?: boolean; italic?: boolean; italicCs?: boolean;
  underline?: boolean; strike?: boolean; color?: RGB | null; caps?: boolean; vert?: 'super' | 'sub' | null; highlight?: RGB | null; shd?: RGB | null; hidden?: boolean;
  charStyle?: string;
}
interface Border { w: number; color: RGB; style: string; space: number }
interface TabStop { pos: number; val: string; leader: string }
interface ParaProps {
  styleId?: string; align?: string; indL?: number; indR?: number; first?: number; before?: number; after?: number;
  line?: number; lineRule?: string; contextual?: boolean; tabs?: TabStop[]; numId?: string; ilvl?: number; pageBreakBefore?: boolean;
  shd?: RGB | null; bdr?: { top?: Border | null; bottom?: Border | null; left?: Border | null; right?: Border | null; between?: Border | null };
  frame?: Record<string, string> | null; keepNext?: boolean; mark?: RunProps; beforeAuto?: boolean; afterAuto?: boolean;
}

function borderOf(x: XNode | undefined): Border | null {
  if (!x) return null;
  const v = x.a['w:val'];
  if (!v || v === 'nil' || v === 'none') return null;
  return { w: Math.max(0.25, (parseFloat(x.a['w:sz'] ?? '4') / 8)), color: hex(x.a['w:color']) ?? [0, 0, 0], style: v, space: parseFloat(x.a['w:space'] ?? '0') };
}

interface Theme { major: string; minor: string; majorTh: string; minorTh: string }

function readRPr(r: XNode | undefined, theme: Theme): RunProps {
  const o: RunProps = {};
  if (!r) return o;
  const f = kid(r, 'w:rFonts');
  if (f) {
    const th = (t: string | undefined, thai = false) => {
      if (!t) return undefined;
      if (t.startsWith('major')) return thai ? theme.majorTh || theme.major : theme.major;
      if (t.startsWith('minor')) return thai ? theme.minorTh || theme.minor : theme.minor;
      return undefined;
    };
    o.font = f.a['w:ascii'] ?? f.a['w:hAnsi'] ?? th(f.a['w:asciiTheme']) ?? th(f.a['w:hAnsiTheme']);
    o.fontCs = f.a['w:cs'] ?? th(f.a['w:cstheme'], true);
  }
  const sz = val(kid(r, 'w:sz')); if (sz) o.size = parseFloat(sz) / 2;
  const szc = val(kid(r, 'w:szCs')); if (szc) o.sizeCs = parseFloat(szc) / 2;
  o.bold = onOff(kid(r, 'w:b')); o.boldCs = onOff(kid(r, 'w:bCs'));
  o.italic = onOff(kid(r, 'w:i')); o.italicCs = onOff(kid(r, 'w:iCs'));
  const u = kid(r, 'w:u'); if (u) o.underline = (u.a['w:val'] ?? 'single') !== 'none';
  o.strike = onOff(kid(r, 'w:strike')) || onOff(kid(r, 'w:dstrike'));
  const col = kid(r, 'w:color'); if (col) o.color = hex(col.a['w:val']) ?? (col.a['w:val'] === 'auto' ? [0, 0, 0] : undefined);
  o.caps = onOff(kid(r, 'w:caps'));
  const va = val(kid(r, 'w:vertAlign')); if (va) o.vert = va === 'superscript' ? 'super' : va === 'subscript' ? 'sub' : null;
  const hl = val(kid(r, 'w:highlight')); if (hl) o.highlight = hl === 'none' ? null : hex(HIGHLIGHT[hl]);
  const shd = kid(r, 'w:shd'); if (shd) o.shd = hex(shd.a['w:fill']);
  o.hidden = onOff(kid(r, 'w:vanish'));
  const rs = val(kid(r, 'w:rStyle')); if (rs) o.charStyle = rs;
  for (const k of Object.keys(o) as (keyof RunProps)[]) if (o[k] === undefined) delete o[k];
  return o;
}

function readPPr(p: XNode | undefined, theme: Theme): ParaProps {
  const o: ParaProps = {};
  if (!p) return o;
  const ps = val(kid(p, 'w:pStyle')); if (ps) o.styleId = ps;
  const jc = val(kid(p, 'w:jc')); if (jc) o.align = jc;
  const ind = kid(p, 'w:ind');
  if (ind) {
    const l = ind.a['w:left'] ?? ind.a['w:start'], r = ind.a['w:right'] ?? ind.a['w:end'];
    if (l !== undefined) o.indL = tw(l);
    if (r !== undefined) o.indR = tw(r);
    if (ind.a['w:hanging'] !== undefined) o.first = -tw(ind.a['w:hanging']);
    else if (ind.a['w:firstLine'] !== undefined) o.first = tw(ind.a['w:firstLine']);
  }
  const sp = kid(p, 'w:spacing');
  if (sp) {
    if (sp.a['w:before'] !== undefined) o.before = tw(sp.a['w:before']);
    if (sp.a['w:after'] !== undefined) o.after = tw(sp.a['w:after']);
    if (sp.a['w:beforeAutospacing'] !== undefined) o.beforeAuto = onOff({ n: '', a: { 'w:val': sp.a['w:beforeAutospacing'] }, c: [] });
    if (sp.a['w:afterAutospacing'] !== undefined) o.afterAuto = onOff({ n: '', a: { 'w:val': sp.a['w:afterAutospacing'] }, c: [] });
    if (sp.a['w:line'] !== undefined) { o.line = parseFloat(sp.a['w:line']); o.lineRule = sp.a['w:lineRule'] ?? 'auto'; }
  }
  const cs = kid(p, 'w:contextualSpacing'); if (cs) o.contextual = onOff(cs);
  const tabs = kid(p, 'w:tabs');
  if (tabs) o.tabs = kids(tabs, 'w:tab').map(t => ({ pos: tw(t.a['w:pos']), val: t.a['w:val'] ?? 'left', leader: t.a['w:leader'] ?? 'none' }));
  const np = kid(p, 'w:numPr');
  if (np) { const id = val(kid(np, 'w:numId')); if (id !== undefined) o.numId = id; const il = val(kid(np, 'w:ilvl')); if (il !== undefined) o.ilvl = parseInt(il, 10); }
  const pbb = kid(p, 'w:pageBreakBefore'); if (pbb) o.pageBreakBefore = onOff(pbb);
  const kn = kid(p, 'w:keepNext'); if (kn) o.keepNext = onOff(kn);
  const shd = kid(p, 'w:shd'); if (shd) o.shd = hex(shd.a['w:fill']);
  const bdr = kid(p, 'w:pBdr');
  if (bdr) o.bdr = { top: borderOf(kid(bdr, 'w:top')), bottom: borderOf(kid(bdr, 'w:bottom')), left: borderOf(kid(bdr, 'w:left')), right: borderOf(kid(bdr, 'w:right')), between: borderOf(kid(bdr, 'w:between')) };
  const fr = kid(p, 'w:framePr'); if (fr) o.frame = fr.a;
  const mark = kid(p, 'w:rPr'); if (mark) o.mark = readRPr(mark, theme);
  return o;
}

interface StyleDef { type: string; basedOn?: string; p: ParaProps; r: RunProps; tbl?: XNode; tcPr?: XNode }
interface Styles { defs: Map<string, StyleDef>; defP: ParaProps; defR: RunProps; defaultPara?: string; defaultTable?: string; defaultChar?: string }

function readStyles(xml: string | undefined, theme: Theme): Styles {
  const st: Styles = { defs: new Map(), defP: {}, defR: {} };
  if (!xml) return st;
  const root = parseXml(xml);
  const s = kid(root, 'w:styles');
  const dd = kid(s, 'w:docDefaults');
  st.defR = readRPr(kid(kid(dd, 'w:rPrDefault'), 'w:rPr'), theme);
  st.defP = readPPr(kid(kid(dd, 'w:pPrDefault'), 'w:pPr'), theme);
  for (const d of kids(s, 'w:style')) {
    const id = d.a['w:styleId'];
    const type = d.a['w:type'] ?? 'paragraph';
    st.defs.set(id, { type, basedOn: val(kid(d, 'w:basedOn')), p: readPPr(kid(d, 'w:pPr'), theme), r: readRPr(kid(d, 'w:rPr'), theme), tbl: kid(d, 'w:tblPr'), tcPr: kid(d, 'w:tcPr') });
    if (d.a['w:default'] === '1' || d.a['w:default'] === 'true') {
      if (type === 'paragraph') st.defaultPara = id; else if (type === 'table') st.defaultTable = id; else if (type === 'character') st.defaultChar = id;
    }
  }
  return st;
}

function styleChain(st: Styles, id: string | undefined): StyleDef[] {
  const out: StyleDef[] = [];
  const seen = new Set<string>();
  while (id && !seen.has(id)) { seen.add(id); const d = st.defs.get(id); if (!d) break; out.unshift(d); id = d.basedOn; }
  return out;
}
const mergeP = (...ps: (ParaProps | undefined)[]): ParaProps => {
  const o: ParaProps = {};
  for (const p of ps) if (p) for (const [k, v] of Object.entries(p)) if (v !== undefined) (o as any)[k] = k === 'bdr' ? { ...o.bdr, ...(v as object) } : v;
  return o;
};
const mergeR = (...rs: (RunProps | undefined)[]): RunProps => {
  const o: RunProps = {};
  for (const r of rs) if (r) for (const [k, v] of Object.entries(r)) if (v !== undefined) (o as any)[k] = v;
  return o;
};

// ============================================================================
// รายการลำดับ
// ============================================================================
interface Lvl { fmt: string; text: string; start: number; indL?: number; first?: number; r: RunProps; suff: string; align: string }
interface Numbering { nums: Map<string, { abs: string; overrides: Map<number, number> }>; abs: Map<string, Map<number, Lvl>> }
function readNumbering(xml: string | undefined, theme: Theme): Numbering {
  const nb: Numbering = { nums: new Map(), abs: new Map() };
  if (!xml) return nb;
  const root = kid(parseXml(xml), 'w:numbering');
  for (const an of kids(root, 'w:abstractNum')) {
    const lv = new Map<number, Lvl>();
    for (const l of kids(an, 'w:lvl')) {
      const pp = readPPr(kid(l, 'w:pPr'), theme);
      lv.set(parseInt(l.a['w:ilvl'] ?? '0', 10), {
        fmt: val(kid(l, 'w:numFmt')) ?? 'decimal', text: val(kid(l, 'w:lvlText')) ?? '', start: parseInt(val(kid(l, 'w:start')) ?? '1', 10),
        indL: pp.indL, first: pp.first, r: readRPr(kid(l, 'w:rPr'), theme), suff: val(kid(l, 'w:suff')) ?? 'tab', align: val(kid(l, 'w:lvlJc')) ?? 'left',
      });
    }
    nb.abs.set(an.a['w:abstractNumId'], lv);
  }
  for (const n of kids(root, 'w:num')) {
    const ov = new Map<number, number>();
    for (const o of kids(n, 'w:lvlOverride')) { const s = val(kid(o, 'w:startOverride')); if (s) ov.set(parseInt(o.a['w:ilvl'] ?? '0', 10), parseInt(s, 10)); }
    nb.nums.set(n.a['w:numId'], { abs: val(kid(n, 'w:abstractNumId')) ?? '', overrides: ov });
  }
  return nb;
}
const TH_DIGITS = '๐๑๒๓๔๕๖๗๘๙';
const TH_LETTERS = 'กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ';
function roman(n: number): string {
  const m: [number, string][] = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let s = ''; for (const [v, r] of m) while (n >= v) { s += r; n -= v; } return s;
}
function fmtNum(n: number, fmt: string): string {
  switch (fmt) {
    case 'lowerLetter': return String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
    case 'upperLetter': return String.fromCharCode(65 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
    case 'lowerRoman': return roman(n);
    case 'upperRoman': return roman(n).toUpperCase();
    case 'thaiNumbers': case 'thaiCounting': return String(n).replace(/\d/g, d => TH_DIGITS[+d]);
    case 'thaiLetters': return TH_LETTERS[(n - 1) % TH_LETTERS.length];
    case 'decimalZero': return String(n).padStart(2, '0');
    case 'none': return '';
    default: return String(n);
  }
}

// ============================================================================
// ฟอนต์ / การวัด
// ============================================================================
interface Ctx {
  doc: PDFDocument; font: PDFFont; supported: Set<number>;
  /** ฟอนต์จริงของเอกสาร (จากเครื่องผู้ใช้) — ดู officeFonts.ts */
  fonts: FontBook;
  styles: Styles; numbering: Numbering; theme: Theme; zip: JSZip; rels: Map<string, string>;
  defaultTab: number; images: Map<string, PDFImage | null>;
  counters: Map<string, number[]>;
}

const thaiRe = /[฀-๿]/;
/**
 * ลักษณะตัวอักษรที่ใช้วาดจริง: pf = ฟอนต์ PDF, draw = ขนาดที่วาด, ascD/dscD = ความสูงเหนือ/ใต้เส้นฐาน (เท่าของ draw)
 * fakeBold/fakeItalic = ไม่มีไฟล์แบบหนา/เอียงจริง ใช้การจำลอง
 */
interface Eff {
  font: string; size: number; draw: number; bold: boolean; italic: boolean; underline: boolean; strike: boolean; color: RGB;
  vert: 'super' | 'sub' | null; highlight: RGB | null; lineF: number;
  pf: PDFFont; ascD: number; dscD: number; fakeBold: boolean; fakeItalic: boolean;
}
function effective(ctx: Ctx, r: RunProps, text: string, forceFallback = false): Eff {
  const cs = thaiRe.test(text);
  const font = (cs ? r.fontCs ?? r.font : r.font ?? r.fontCs) ?? 'Calibri';
  const size = (cs ? r.sizeCs ?? r.size : r.size ?? r.sizeCs) ?? 11;
  const bold = !!(cs ? r.boldCs ?? r.bold : r.bold);
  const italic = !!(cs ? r.italicCs ?? r.italic : r.italic);
  const vs = r.vert ? 0.65 : 1;
  const base = { font, size, bold, italic, underline: !!r.underline, strike: !!r.strike, color: r.color ?? [0, 0, 0] as RGB, vert: r.vert ?? null, highlight: r.highlight ?? r.shd ?? null };
  const real = forceFallback ? null : ctx.fonts.pick(font, bold, italic);
  if (real) {
    // ฟอนต์จริง: ขนาดเท่าที่ตั้ง ระยะบรรทัด = winAscent + winDescent ของฟอนต์ (แบบ Word)
    return { ...base, draw: size * vs, lineF: real.fe.lineF, pf: real.fe.pf, ascD: real.fe.asc, dscD: real.fe.dsc, fakeBold: real.fakeBold, fakeItalic: real.fakeItalic };
  }
  // ไม่มีฟอนต์จริง: Sarabun ปรับขนาดตามขนาดที่มองเห็นของฟอนต์ต้นฉบับ
  return { ...base, draw: size * visualScale(font) * vs, lineF: lineFactor(font), pf: ctx.font, ascD: 0.95, dscD: 0.3, fakeBold: bold, fakeItalic: italic };
}
const width = (_ctx: Ctx, s: string, size: number, pf: PDFFont) => { try { return pf.widthOfTextAtSize(s, size); } catch { return s.length * size * 0.5; } };
const cleanText = (ctx: Ctx, s: string) => [...s].filter(ch => ch === ' ' || ch === '\t' || ctx.supported.has(ch.codePointAt(0)!) || /\s/.test(ch)).join('');

// ============================================================================
// แบบจำลองบรรทัด
// ============================================================================
type Item =
  | { k: 'text'; s: string; e: Eff; w: number; field?: 'PAGE' | 'NUMPAGES' }
  | { k: 'tab'; w: number; leader: string; e: Eff }
  | { k: 'img'; img: PDFImage | null; w: number; h: number; e: Eff }
  | { k: 'br'; page: boolean; w: number };

interface Placed { x: number; it: Item }
interface Line { items: Placed[]; w: number; ascent: number; descent: number; h: number; last: boolean; endsBreak: boolean; spaces: number }

interface Anchor { kind: 'img' | 'box'; img?: PDFImage | null; box?: XNode[]; w: number; h: number; hRel: string; vRel: string; hOff: number; vOff: number; hAlign?: string; vAlign?: string; behind: boolean; fill?: RGB | null; line?: Border | null; inset: [number, number, number, number] }

interface ParaLayout {
  lines: Line[]; before: number; after: number; pp: ParaProps; indL: number; indR: number; first: number;
  anchors: Anchor[]; pageBreakBefore: boolean; contextual: boolean; styleId?: string; frame?: Record<string, string> | null; markEff: Eff;
}

async function imageFor(ctx: Ctx, rid: string | undefined): Promise<PDFImage | null> {
  if (!rid) return null;
  if (ctx.images.has(rid)) return ctx.images.get(rid)!;
  const path = ctx.rels.get(rid);
  const f = path ? ctx.zip.file(path) : null;
  let img: PDFImage | null = null;
  if (f) {
    const b = new Uint8Array(await f.async('uint8array'));
    try {
      if (b[0] === 0x89 && b[1] === 0x50) img = await ctx.doc.embedPng(b);
      else if (b[0] === 0xff && b[1] === 0xd8) img = await ctx.doc.embedJpg(b);
    } catch { img = null; }
  }
  ctx.images.set(rid, img);
  return img;
}

/** รายการชิ้นในย่อหน้า (ข้อความ/แท็บ/รูป/ขึ้นบรรทัด) + สิ่งที่ยึดตำแหน่ง */
async function collectItems(ctx: Ctx, p: XNode, paraR: RunProps): Promise<{ items: Item[]; anchors: Anchor[] }> {
  const items: Item[] = [];
  const anchors: Anchor[] = [];
  let fieldState: 'none' | 'instr' | 'result' = 'none';
  let fieldInstr = '';
  let fieldKind: 'PAGE' | 'NUMPAGES' | null = null;
  const pushText = (s: string, rp: RunProps) => {
    if (!s) return;
    const r = rp.caps ? s.toUpperCase() : s;
    const t = cleanText(ctx, r);
    if (!t) return;
    // แยกช่วงไทย/ไม่ไทย (ฟอนต์/ขนาด complex ต่างกันได้)
    for (const part of t.match(/[฀-๿]+[฀-๿\s]*|[^฀-๿]+/g) ?? [t]) {
      const e = effective(ctx, rp, part);
      // ฟอนต์จริงไม่มีบางตัว → ตัวนั้นใช้ Sarabun (แบ่งเป็นช่วง)
      const chunks: { s: string; e: Eff }[] = [];
      if (e.pf !== ctx.font) {
        const fe = ctx.fonts.pick(e.font, e.bold, e.italic)!.fe;
        let buf = '', ok = true;
        for (const ch of part) {
          const has = /\s/.test(ch) || fe.cmap.has(ch.codePointAt(0)!);
          if (buf && has !== ok) { chunks.push({ s: buf, e: ok ? e : effective(ctx, rp, buf, true) }); buf = ''; }
          ok = has; buf += ch;
        }
        if (buf) chunks.push({ s: buf, e: ok ? e : effective(ctx, rp, buf, true) });
      } else chunks.push({ s: part, e });
      for (const c of chunks) {
        if (fieldState === 'result' && fieldKind) { items.push({ k: 'text', s: c.s, e: c.e, w: width(ctx, c.s, c.e.draw, c.e.pf), field: fieldKind }); continue; }
        items.push({ k: 'text', s: c.s, e: c.e, w: width(ctx, c.s, c.e.draw, c.e.pf) });
      }
    }
  };
  const runProps = (r: XNode): RunProps => {
    const direct = readRPr(kid(r, 'w:rPr'), ctx.theme);
    const cs = direct.charStyle ? styleChain(ctx.styles, direct.charStyle).map(d => d.r) : [];
    return mergeR(paraR, ...cs, direct);
  };
  const walk = async (nodes: XNode[]) => {
    for (const n of nodes) {
      if (n.n === 'w:r') {
        const rp = runProps(n);
        if (rp.hidden) continue;
        for (const c of n.c) {
          switch (c.n) {
            case 'w:t': if (fieldState !== 'instr') pushText(textContent(c), rp); break;
            case 'w:tab': if (fieldState !== 'instr') items.push({ k: 'tab', w: 0, leader: 'none', e: effective(ctx, rp, ' ') }); break;
            case 'w:br': if (c.a['w:type'] === 'page') items.push({ k: 'br', page: true, w: 0 }); else if (c.a['w:type'] !== 'column') items.push({ k: 'br', page: false, w: 0 }); break;
            case 'w:cr': items.push({ k: 'br', page: false, w: 0 }); break;
            case 'w:noBreakHyphen': pushText('-', rp); break;
            case 'w:softHyphen': break;
            case 'w:sym': {
              const code = parseInt(c.a['w:char'] ?? '0', 16);
              const map: Record<number, string> = { 0xF0B7: '•', 0xF0A7: '▪', 0xF0FC: '✓', 0xF06F: '□', 0xF0A8: '□', 0xF0FE: '☑', 0xF0D8: '➢' };
              pushText(map[code] ?? (code >= 0xF000 ? '•' : String.fromCharCode(code)), rp);
              break;
            }
            case 'w:fldChar': {
              const t = c.a['w:fldCharType'];
              if (t === 'begin') { fieldState = 'instr'; fieldInstr = ''; fieldKind = null; }
              else if (t === 'separate') { fieldState = 'result'; fieldKind = /^\s*PAGE\b/i.test(fieldInstr) ? 'PAGE' : /^\s*NUMPAGES\b/i.test(fieldInstr) ? 'NUMPAGES' : null; }
              else if (t === 'end') { fieldState = 'none'; fieldKind = null; }
              break;
            }
            case 'w:instrText': fieldInstr += textContent(c); break;
            case 'w:drawing': case 'mc:AlternateContent': {
              const dr = c.n === 'w:drawing' ? c : desc(c, 'w:drawing')[0];
              if (!dr) break;
              const inl = kid(dr, 'wp:inline');
              if (inl) {
                const ext = kid(inl, 'wp:extent');
                const blip = desc(inl, 'a:blip')[0];
                const img = await imageFor(ctx, blip?.a['r:embed']);
                items.push({ k: 'img', img, w: emu(ext?.a.cx), h: emu(ext?.a.cy), e: effective(ctx, rp, ' ') });
              }
              const anc = kid(dr, 'wp:anchor');
              if (anc) {
                const ext = kid(anc, 'wp:extent');
                const ph = kid(anc, 'wp:positionH'), pv = kid(anc, 'wp:positionV');
                const blip = desc(anc, 'a:blip')[0];
                const txbx = desc(anc, 'w:txbxContent')[0];
                const sp = desc(anc, 'wps:spPr')[0];
                const fill = sp ? hex(desc(kid(sp, 'a:solidFill') ?? { n: '', a: {}, c: [] }, 'a:srgbClr')[0]?.a.val) : null;
                const ln = sp ? kid(sp, 'a:ln') : undefined;
                const lnClr = ln ? desc(ln, 'a:srgbClr')[0]?.a.val : undefined;
                const bp = desc(anc, 'wps:bodyPr')[0];
                const inset: [number, number, number, number] = [emu(bp?.a.lIns ?? '91440'), emu(bp?.a.tIns ?? '45720'), emu(bp?.a.rIns ?? '91440'), emu(bp?.a.bIns ?? '45720')];
                const a: Anchor = {
                  kind: blip && !txbx ? 'img' : 'box', w: emu(ext?.a.cx), h: emu(ext?.a.cy),
                  hRel: ph?.a.relativeFrom ?? 'column', vRel: pv?.a.relativeFrom ?? 'paragraph',
                  hOff: emu(textContent(kid(ph, 'wp:posOffset') ?? { n: '', a: {}, c: [] })), vOff: emu(textContent(kid(pv, 'wp:posOffset') ?? { n: '', a: {}, c: [] })),
                  hAlign: kid(ph, 'wp:align') ? textContent(kid(ph, 'wp:align')!) : undefined, vAlign: kid(pv, 'wp:align') ? textContent(kid(pv, 'wp:align')!) : undefined,
                  behind: anc.a.behindDoc === '1', inset,
                  fill: sp && !kid(sp, 'a:noFill') ? (fill ?? null) : null,
                  line: ln && !kid(ln, 'a:noFill') && lnClr ? { w: emu(ln.a.w ?? '9525') || 0.75, color: hex(lnClr) ?? [0, 0, 0], style: 'single', space: 0 } : null,
                };
                if (a.kind === 'img') a.img = await imageFor(ctx, blip?.a['r:embed']);
                else if (txbx) a.box = txbx.c;
                anchors.push(a);
              }
              break;
            }
            default: break;
          }
        }
      } else if (n.n === 'w:hyperlink' || n.n === 'w:smartTag' || n.n === 'w:ins' || n.n === 'w:sdt' || n.n === 'w:sdtContent' || n.n === 'w:customXml' || n.n === 'w:fldSimple') {
        if (n.n === 'w:fldSimple') {
          const instr = n.a['w:instr'] ?? '';
          const k = /^\s*PAGE\b/i.test(instr) ? 'PAGE' : /^\s*NUMPAGES\b/i.test(instr) ? 'NUMPAGES' : null;
          const prevS = fieldState, prevK = fieldKind;
          fieldState = 'result'; fieldKind = k;
          await walk(n.c);
          fieldState = prevS; fieldKind = prevK;
        } else await walk(n.n === 'w:sdt' ? kids(n, 'w:sdtContent') : n.c);
      } else if (n.n === 'w:del' || n.n === 'w:proofErr' || n.n === 'w:bookmarkStart' || n.n === 'w:bookmarkEnd') { /* ข้าม */ }
    }
  };
  await walk(p.c.filter(c => c.n !== 'w:pPr'));
  return { items, anchors };
}

async function layoutParagraph(ctx: Ctx, p: XNode, availW: number, pageCtx: { page: number; pages: number }): Promise<ParaLayout> {
  const direct = readPPr(kid(p, 'w:pPr'), ctx.theme);
  const styleId = direct.styleId ?? ctx.styles.defaultPara;
  const chain = styleChain(ctx.styles, styleId);
  let pp = mergeP(ctx.styles.defP, ...chain.map(d => d.p));
  // รายการลำดับ: ระยะเยื้องของระดับ (ทับด้วยค่าตรง)
  const numId = direct.numId ?? pp.numId, ilvl = direct.ilvl ?? pp.ilvl ?? 0;
  let label: { s: string; r: RunProps; suff: string } | null = null;
  if (numId && numId !== '0') {
    const num = ctx.numbering.nums.get(numId);
    const lv = num ? ctx.numbering.abs.get(num.abs)?.get(ilvl) : undefined;
    if (lv) {
      pp = mergeP(pp, { indL: lv.indL, first: lv.first });
      const cnt = ctx.counters.get(numId) ?? [];
      for (let i = 0; i < 9; i++) if (cnt[i] === undefined) { const l = num ? ctx.numbering.abs.get(num.abs)?.get(i) : undefined; cnt[i] = (num?.overrides.get(i) ?? l?.start ?? 1) - 1; }
      cnt[ilvl]++;
      for (let i = ilvl + 1; i < 9; i++) { const l = num ? ctx.numbering.abs.get(num.abs)?.get(i) : undefined; cnt[i] = (num?.overrides.get(i) ?? l?.start ?? 1) - 1; }
      ctx.counters.set(numId, cnt);
      const absL = ctx.numbering.abs.get(num!.abs)!;
      const text = lv.fmt === 'bullet'
        ? (lv.text && ctx.supported.has(lv.text.codePointAt(0)!) && !/[-]/.test(lv.text) ? lv.text : '•')
        : lv.text.replace(/%(\d)/g, (_m, d) => fmtNum(cnt[+d - 1] ?? 1, absL.get(+d - 1)?.fmt ?? 'decimal'));
      label = { s: text, r: lv.r, suff: lv.suff };
    }
  }
  pp = mergeP(pp, direct);
  const paraR = mergeR(ctx.styles.defR, ...chain.map(d => d.r));
  const { items, anchors } = await collectItems(ctx, p, paraR);
  const markEff = effective(ctx, mergeR(paraR, pp.mark ?? {}), ' ');
  if (label) {
    const le = effective(ctx, mergeR(paraR, label.r), label.s);
    items.unshift({ k: 'text', s: label.s, e: le, w: width(ctx, label.s, le.draw, le.pf) }, ...(label.suff === 'tab' ? [{ k: 'tab', w: 0, leader: 'none', e: le } as Item] : label.suff === 'space' ? [{ k: 'text', s: ' ', e: le, w: width(ctx, ' ', le.draw, le.pf) } as Item] : []));
  }
  // เลขหน้าในหัว/ท้ายกระดาษ
  for (const it of items) if (it.k === 'text' && it.field) { it.s = String(it.field === 'PAGE' ? pageCtx.page : pageCtx.pages); it.w = width(ctx, it.s, it.e.draw, it.e.pf); }

  const indL = pp.indL ?? 0, indR = pp.indR ?? 0, first = pp.first ?? 0;
  const lines: Line[] = [];
  const tabs = (pp.tabs ?? []).filter(t => t.val !== 'clear').sort((a, b) => a.pos - b.pos);
  let cur: Line = { items: [], w: 0, ascent: 0, descent: 0, h: 0, last: false, endsBreak: false, spaces: 0 };
  let x = 0; // จากขอบซ้ายของคอลัมน์ข้อความ
  const lineStart = () => (lines.length === 0 ? indL + first : indL);
  x = lineStart();
  const maxX = () => availW - indR;
  // แท็บที่รอจัดชิดขวา/กลาง
  let pendingTab: { idx: number; stop: TabStop } | null = null;
  const settleTab = () => {
    if (!pendingTab) return;
    const { idx, stop } = pendingTab;
    const segItems = cur.items.slice(idx + 1);
    const segW = segItems.reduce((s, pi) => s + pi.it.w, 0);
    const tabStart = cur.items[idx].x;
    let target = stop.val === 'center' ? stop.pos - segW / 2 : stop.pos - segW;
    if (target < tabStart) target = tabStart;
    const shift = target - (segItems[0]?.x ?? tabStart);
    cur.items[idx].it.w = Math.max(0, target - tabStart);
    for (const pi of segItems) pi.x += shift;
    x += shift;
    pendingTab = null;
  };
  const finishLine = (endsBreak: boolean, last: boolean) => {
    settleTab();
    // ตัดช่องว่างท้ายบรรทัด
    while (cur.items.length && cur.items[cur.items.length - 1].it.k === 'text' && !(cur.items[cur.items.length - 1].it as any).s.trim()) cur.items.pop();
    let asc = 0, dsc = 0, hMax = 0;
    for (const pi of cur.items) {
      const it = pi.it;
      if (it.k === 'img') { asc = Math.max(asc, it.h); hMax = Math.max(hMax, it.h); continue; }
      if (it.k === 'br') continue;
      const e = it.e;
      hMax = Math.max(hMax, e.size * e.lineF);
      asc = Math.max(asc, e.draw * e.ascD); dsc = Math.max(dsc, e.draw * e.dscD);
    }
    if (!cur.items.length || hMax === 0) { hMax = markEff.size * markEff.lineF; asc = markEff.draw * markEff.ascD; dsc = markEff.draw * markEff.dscD; }
    // ระยะบรรทัด
    let h: number;
    const natural = Math.max(hMax, asc + dsc);
    if (pp.lineRule === 'exact' && pp.line) h = pp.line / 20;
    else if (pp.lineRule === 'atLeast' && pp.line) h = Math.max(pp.line / 20, natural);
    else h = natural * ((pp.line ?? 240) / 240);
    const imgH = Math.max(0, ...cur.items.filter(pi => pi.it.k === 'img').map(pi => (pi.it as any).h as number));
    if (imgH > 0 && pp.lineRule !== 'exact') h = Math.max(h, imgH + dsc);
    cur.ascent = asc; cur.descent = dsc; cur.h = h; cur.last = last; cur.endsBreak = endsBreak;
    cur.w = (cur.items.length ? cur.items[cur.items.length - 1].x + cur.items[cur.items.length - 1].it.w : 0);
    cur.spaces = cur.items.filter(pi => pi.it.k === 'text' && / /.test((pi.it as any).s)).reduce((s, pi) => s + ((pi.it as any).s.match(/ /g) ?? []).length, 0);
    lines.push(cur);
    cur = { items: [], w: 0, ascent: 0, descent: 0, h: 0, last: false, endsBreak: false, spaces: 0 };
    x = lineStart();
  };
  // แยกข้อความยาวเป็นคำ
  const flat: Item[] = [];
  for (const it of items) {
    if (it.k !== 'text') { flat.push(it); continue; }
    for (const w of splitWords(it.s)) flat.push({ ...it, s: w, w: width(ctx, w, it.e.draw, it.e.pf) });
  }
  let pageBreakInside = false;
  for (const it of flat) {
    if (it.k === 'br') {
      finishLine(true, false);
      if (it.page) { pageBreakInside = true; lines[lines.length - 1].endsBreak = true; (lines[lines.length - 1] as any).pageAfter = true; }
      continue;
    }
    if (it.k === 'tab') {
      settleTab();
      const stop = tabs.find(t => t.pos > x + 0.5);
      let pos: number;
      if (stop) pos = stop.pos;
      else { const dt = ctx.defaultTab || 36; pos = Math.floor((x + 0.5) / dt) * dt + dt; if (x < indL && indL > x) pos = Math.min(pos, indL); }
      if (pos > maxX() + 0.5) { finishLine(false, false); continue; }
      const tabItem: Item = { k: 'tab', w: Math.max(0, pos - x), leader: stop?.leader ?? 'none', e: it.e };
      cur.items.push({ x, it: tabItem });
      x = pos;
      if (stop && (stop.val === 'right' || stop.val === 'center' || stop.val === 'decimal')) pendingTab = { idx: cur.items.length - 1, stop: { ...stop, val: stop.val === 'decimal' ? 'right' : stop.val } };
      continue;
    }
    const w = it.w;
    const overflow = pendingTab
      ? (() => { const seg = cur.items.slice(pendingTab.idx + 1).reduce((a, pi) => a + pi.it.w, 0) + w; const start = cur.items[pendingTab.idx].x; return (pendingTab.stop.val === 'center' ? Math.max(seg / 2 + pendingTab.stop.pos, start + seg) : start + seg) > maxX() + 0.01 + Math.max(0, maxX() - pendingTab.stop.pos); })()
      : x + w > maxX() + 0.01;
    if (overflow && cur.items.length && !(it.k === 'text' && !it.s.trim())) {
      finishLine(false, false);
    }
    if (it.k === 'text' && !it.s.trim() && !cur.items.length && lines.length) continue; // ไม่เริ่มบรรทัดด้วยช่องว่าง
    // คำเดียวยาวเกินบรรทัด: ตัดทีละตัว
    if (it.k === 'text' && w > maxX() - x && !cur.items.length) {
      let buf = '';
      for (const ch of it.s) {
        if (width(ctx, buf + ch, it.e.draw, it.e.pf) > maxX() - x && buf) { cur.items.push({ x, it: { ...it, s: buf, w: width(ctx, buf, it.e.draw, it.e.pf) } }); finishLine(false, false); buf = ''; }
        buf += ch;
      }
      if (buf) { const bw = width(ctx, buf, it.e.draw, it.e.pf); cur.items.push({ x, it: { ...it, s: buf, w: bw } }); x += bw; }
      continue;
    }
    cur.items.push({ x, it });
    x += w;
  }
  finishLine(false, true);
  // ย่อหน้าว่าง: 1 บรรทัดตามเครื่องหมายย่อหน้า
  const before = pp.beforeAuto ? 14 : pp.before ?? 0;
  const after = pp.afterAuto ? 14 : pp.after ?? 0;
  void pageBreakInside;
  return { lines, before, after, pp, indL, indR, first, anchors, pageBreakBefore: !!pp.pageBreakBefore, contextual: !!pp.contextual, styleId, frame: pp.frame ?? null, markEff };
}

// ============================================================================
// การวาด
// ============================================================================
const toColor = (c: RGB): Color => rgb(Math.min(1, Math.max(0, c[0])), Math.min(1, Math.max(0, c[1])), Math.min(1, Math.max(0, c[2])));

function drawRun(ctx: Ctx, page: PDFPage, s: string, x: number, y: number, e: Eff) {
  if (!s) return;
  ctx.fonts.used.add(e.pf);
  let yy = y;
  if (e.vert === 'super') yy += e.draw * 0.55; else if (e.vert === 'sub') yy -= e.draw * 0.2;
  const color = toColor(e.color);
  const w = width(ctx, s, e.draw, e.pf);
  if (e.highlight) page.drawRectangle({ x, y: y - e.draw * 0.3, width: w, height: e.draw * 1.25, color: toColor(e.highlight) });
  if (e.fakeBold) page.pushOperators(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.FillAndOutline), setLineWidth(e.draw * 0.035), setStrokingColor(color));
  try { page.drawText(s, { x, y: yy, size: e.draw, font: e.pf, color, ySkew: e.fakeItalic ? degrees(12) : undefined }); } catch { /* ข้าม */ }
  if (e.fakeBold) page.pushOperators(popGraphicsState());
  if (e.underline && s.trim()) page.drawLine({ start: { x, y: y - e.draw * 0.13 }, end: { x: x + w, y: y - e.draw * 0.13 }, thickness: Math.max(0.4, e.draw * 0.055), color });
  if (e.strike && s.trim()) page.drawLine({ start: { x, y: y + e.draw * 0.3 }, end: { x: x + w, y: y + e.draw * 0.3 }, thickness: Math.max(0.4, e.draw * 0.055), color });
}

function drawBorderLine(page: PDFPage, x1: number, y1: number, x2: number, y2: number, b: Border) {
  const color = toColor(b.color);
  const dash = b.style === 'dotted' ? [b.w, b.w * 2] : /dash/.test(b.style) ? [b.w * 4, b.w * 2] : undefined;
  if (b.style === 'double') {
    const vertical = x1 === x2, o = Math.max(0.8, b.w);
    page.drawLine({ start: { x: x1 - (vertical ? o : 0), y: y1 - (vertical ? 0 : o) }, end: { x: x2 - (vertical ? o : 0), y: y2 - (vertical ? 0 : o) }, thickness: Math.max(0.3, b.w * 0.5), color });
    page.drawLine({ start: { x: x1 + (vertical ? o : 0), y: y1 + (vertical ? 0 : o) }, end: { x: x2 + (vertical ? o : 0), y: y2 + (vertical ? 0 : o) }, thickness: Math.max(0.3, b.w * 0.5), color });
    return;
  }
  page.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: b.w, color, dashArray: dash });
}

/** วาดบรรทัดหนึ่ง (left = ขอบซ้ายคอลัมน์, top = ขอบบนบรรทัด ในพิกัด PDF ที่ y ขึ้น) */
function drawLine(ctx: Ctx, page: PDFPage, pl: ParaLayout, ln: Line, left: number, top: number, availW: number) {
  const baseline = top - ln.h + ln.descent + Math.max(0, (ln.h - (ln.ascent + ln.descent)) * 0.15);
  const align = pl.pp.align ?? 'left';
  const lineLeft = ln === pl.lines[0] ? pl.indL + pl.first : pl.indL;
  const room = availW - pl.indR - lineLeft;
  const used = ln.w - lineLeft;
  let shift = 0, extraPerSpace = 0;
  if (align === 'center') shift = Math.max(0, (room - used) / 2);
  else if (align === 'right' || align === 'end') shift = Math.max(0, room - used);
  else if ((align === 'both' || align === 'distribute') && !ln.last && !ln.endsBreak && ln.spaces > 0) extraPerSpace = Math.max(0, (room - used) / ln.spaces);
  let acc = 0;
  for (const pi of ln.items) {
    const it = pi.it;
    const x = left + pi.x + shift + acc;
    if (it.k === 'text') {
      if (extraPerSpace) {
        // เต็มบรรทัด: วาดทีละคำ เว้นช่องว่างเพิ่ม
        const parts = it.s.split(/( )/);
        let xx = x;
        for (const part of parts) {
          if (part === ' ') { xx += width(ctx, ' ', it.e.draw, it.e.pf) + extraPerSpace; acc += extraPerSpace; continue; }
          drawRun(ctx, page, part, xx, baseline, it.e);
          xx += width(ctx, part, it.e.draw, it.e.pf);
        }
      } else drawRun(ctx, page, it.s, x, baseline, it.e);
    } else if (it.k === 'tab' && it.leader && it.leader !== 'none' && it.w > 4) {
      const ch = it.leader === 'dot' || it.leader === 'middleDot' ? '.' : it.leader === 'hyphen' ? '-' : '_';
      const cw = width(ctx, ch, it.e.draw, it.e.pf) || 2;
      const n = Math.floor((it.w - 2) / cw);
      if (n > 0) drawRun(ctx, page, ch.repeat(n), x + (it.w - n * cw) - 1, baseline, { ...it.e, underline: false });
    } else if (it.k === 'img' && it.img) {
      page.drawImage(it.img, { x, y: baseline, width: it.w, height: it.h });
    }
  }
}

// ============================================================================
// การจัดหน้า
// ============================================================================
interface Section {
  w: number; h: number; mt: number; mb: number; ml: number; mr: number; mh: number; mf: number; headers: Record<string, string>; footers: Record<string, string>; titlePg: boolean; type: string;
  /** ขอบบน/ล่างจริงของเนื้อหา — หัว/ท้ายกระดาษที่สูงเกินระยะขอบดันเนื้อหาเข้า (แบบ Word) */
  bodyTop?: number; bodyBottom?: number;
}

function readSection(s: XNode | undefined, rels: Map<string, string>): Section {
  const pg = kid(s, 'w:pgSz'), m = kid(s, 'w:pgMar');
  const headers: Record<string, string> = {}, footers: Record<string, string> = {};
  for (const h of kids(s, 'w:headerReference')) { const p = rels.get(h.a['r:id']); if (p) headers[h.a['w:type'] ?? 'default'] = p; }
  for (const f of kids(s, 'w:footerReference')) { const p = rels.get(f.a['r:id']); if (p) footers[f.a['w:type'] ?? 'default'] = p; }
  return {
    w: tw(pg?.a['w:w'], 595.3), h: tw(pg?.a['w:h'], 841.9),
    mt: Math.abs(tw(m?.a['w:top'], 72)), mb: Math.abs(tw(m?.a['w:bottom'], 72)), ml: tw(m?.a['w:left'] ?? m?.a['w:start'], 72), mr: tw(m?.a['w:right'] ?? m?.a['w:end'], 72),
    mh: tw(m?.a['w:header'], 36), mf: tw(m?.a['w:footer'], 36), headers, footers, titlePg: !!onOff(kid(s, 'w:titlePg')), type: val(kid(s, 'w:type')) ?? 'nextPage',
  };
}

interface PageRec { page: PDFPage; sec: Section; firstOfSection: boolean }

class Flow {
  pages: PageRec[] = [];
  page!: PDFPage; sec!: Section; y = 0; atTop = true; lastPara: ParaLayout | null = null;
  frameStack: { key: string; y: number } | null = null;
  private ctx: Ctx;
  constructor(ctx: Ctx) { this.ctx = ctx; }
  newPage(sec: Section, firstOfSection: boolean) {
    this.sec = sec;
    this.page = this.ctx.doc.addPage([sec.w, sec.h]);
    this.pages.push({ page: this.page, sec, firstOfSection });
    this.y = sec.h - (sec.bodyTop ?? sec.mt); this.atTop = true; this.lastPara = null;
  }
  get left() { return this.sec.ml; }
  get width() { return this.sec.w - this.sec.ml - this.sec.mr; }
  get bottom() { return this.sec.bodyBottom ?? this.sec.mb; }
}

/** ตำแหน่งของสิ่งที่ยึด (anchor) ในหน้า */
function anchorPos(a: Anchor, sec: Section, paraTop: number): { x: number; yTop: number } {
  const hBase = a.hRel === 'page' ? 0 : a.hRel === 'leftMargin' ? 0 : a.hRel === 'rightMargin' ? sec.w - sec.mr : sec.ml;
  const hSpan = a.hRel === 'page' ? sec.w : sec.w - sec.ml - sec.mr;
  let x = hBase + a.hOff;
  if (a.hAlign) x = a.hAlign === 'center' ? hBase + (hSpan - a.w) / 2 : a.hAlign === 'right' || a.hAlign === 'outside' ? hBase + hSpan - a.w : hBase;
  const vBase = a.vRel === 'page' ? sec.h : a.vRel === 'margin' || a.vRel === 'topMargin' ? sec.h - sec.mt : paraTop;
  const vSpan = a.vRel === 'page' ? sec.h : sec.h - sec.mt - sec.mb;
  let yTop = vBase - a.vOff;
  if (a.vAlign) yTop = a.vAlign === 'center' ? vBase - (vSpan - a.h) / 2 : a.vAlign === 'bottom' ? vBase - vSpan + a.h : vBase;
  return { x, yTop };
}

async function drawAnchors(ctx: Ctx, page: PDFPage, sec: Section, anchors: Anchor[], paraTop: number) {
  for (const a of anchors) {
    const { x, yTop } = anchorPos(a, sec, paraTop);
    if (a.kind === 'img') { if (a.img) page.drawImage(a.img, { x, y: yTop - a.h, width: a.w, height: a.h }); continue; }
    if (a.fill) page.drawRectangle({ x, y: yTop - a.h, width: a.w, height: a.h, color: toColor(a.fill) });
    if (a.line) page.drawRectangle({ x, y: yTop - a.h, width: a.w, height: a.h, borderColor: toColor(a.line.color), borderWidth: a.line.w });
    if (a.box) {
      const innerW = a.w - a.inset[0] - a.inset[2];
      let y = yTop - a.inset[1];
      for (const b of a.box) {
        if (b.n === 'w:p') {
          const pl = await layoutParagraph(ctx, b, innerW, { page: 1, pages: 1 });
          y -= pl.before;
          for (const ln of pl.lines) { drawLine(ctx, page, pl, ln, x + a.inset[0], y, innerW); y -= ln.h; }
          y -= pl.after;
        }
      }
    }
  }
}

/** วางย่อหน้าในเนื้อเรื่อง (แบ่งหน้าเมื่อเต็ม) */
async function placeParagraph(ctx: Ctx, flow: Flow, p: XNode, pageNo: () => number) {
  const pl = await layoutParagraph(ctx, p, flow.width, { page: pageNo(), pages: 0 });
  // กรอบข้อความ (framePr): วางตำแหน่งแน่นอน ไม่กินพื้นที่การไหล
  if (pl.frame) {
    const f = pl.frame;
    const key = JSON.stringify(f);
    const sec = flow.sec;
    const fw = f['w:w'] ? tw(f['w:w']) : flow.width;
    const hA = f['w:hAnchor'] ?? 'margin', vA = f['w:vAnchor'] ?? 'margin';
    const x = (hA === 'page' ? 0 : sec.ml) + tw(f['w:x']);
    let top = (vA === 'page' ? sec.h : sec.h - sec.mt) - tw(f['w:y']);
    if (flow.frameStack && flow.frameStack.key === key) top = flow.frameStack.y;
    await drawAnchors(ctx, flow.page, sec, pl.anchors, top);
    for (const ln of pl.lines) { drawLine(ctx, flow.page, pl, ln, x, top, fw); top -= ln.h; }
    flow.frameStack = { key, y: top };
    return;
  }
  flow.frameStack = null;
  if (pl.pageBreakBefore && !flow.atTop) flow.newPage(flow.sec, false);
  // ระยะก่อน (ไม่ใช้ที่หัวหน้า; contextualSpacing ระหว่างสไตล์เดียวกัน)
  // Word: ระยะระหว่างย่อหน้า = after ของย่อหน้าก่อน + before ของย่อหน้านี้
  // contextualSpacing: ย่อหน้าสไตล์เดียวกันติดกันไม่เว้น (ทั้ง after ของก่อนหน้าและ before ของนี้)
  const prev = flow.lastPara;
  let before = pl.before;
  if (prev && prev.styleId === pl.styleId) {
    if (pl.contextual) before = 0;
    if (prev.contextual) flow.y += prev.after;
  }
  if (!flow.atTop) flow.y -= before;
  const paraTop = flow.y;
  await drawAnchors(ctx, flow.page, flow.sec, pl.anchors.filter(a => a.behind), paraTop);
  let segTop = flow.y;
  const decorate: { top: number; bottom: number; page: PDFPage }[] = [];
  for (const ln of pl.lines) {
    if (flow.y - ln.h < flow.bottom - 0.5 && !flow.atTop) {
      decorate.push({ top: segTop, bottom: flow.y, page: flow.page });
      flow.newPage(flow.sec, false);
      segTop = flow.y;
    }
    if (pl.pp.shd) flow.page.drawRectangle({ x: flow.left + pl.indL, y: flow.y - ln.h, width: flow.width - pl.indL - pl.indR, height: ln.h, color: toColor(pl.pp.shd) });
    drawLine(ctx, flow.page, pl, ln, flow.left, flow.y, flow.width);
    flow.y -= ln.h;
    flow.atTop = false;
    if ((ln as any).pageAfter) { decorate.push({ top: segTop, bottom: flow.y, page: flow.page }); flow.newPage(flow.sec, false); segTop = flow.y; }
  }
  decorate.push({ top: segTop, bottom: flow.y, page: flow.page });
  // เส้นขอบย่อหน้า
  const bd = pl.pp.bdr;
  if (bd) {
    const x1 = flow.left + pl.indL, x2 = flow.left + flow.width - pl.indR;
    const firstSeg = decorate[0], lastSeg = decorate[decorate.length - 1];
    if (bd.top) drawBorderLine(firstSeg.page, x1, firstSeg.top + (bd.top.space || 1), x2, firstSeg.top + (bd.top.space || 1), bd.top);
    if (bd.bottom) drawBorderLine(lastSeg.page, x1, lastSeg.bottom - (bd.bottom.space || 1), x2, lastSeg.bottom - (bd.bottom.space || 1), bd.bottom);
    for (const sgm of decorate) {
      if (bd.left) drawBorderLine(sgm.page, x1 - 4, sgm.top, x1 - 4, sgm.bottom, bd.left);
      if (bd.right) drawBorderLine(sgm.page, x2 + 4, sgm.top, x2 + 4, sgm.bottom, bd.right);
    }
  }
  await drawAnchors(ctx, flow.page, flow.sec, pl.anchors.filter(a => !a.behind), paraTop);
  flow.y -= pl.after;
  flow.lastPara = pl;
}

// ---------------- ตาราง ----------------
interface TCell { node: XNode; gridStart: number; span: number; vMerge: 'restart' | 'continue' | null; shd: RGB | null; borders: Record<string, Border | null>; vAlign: string; mar: { l?: number; r?: number; t?: number; b?: number } }

function tblBordersOf(x: XNode | undefined): Record<string, Border | null | undefined> {
  const out: Record<string, Border | null | undefined> = {};
  if (!x) return out;
  for (const k of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV', 'start', 'end']) {
    const n = kid(x, `w:${k}`);
    if (n) out[k === 'start' ? 'left' : k === 'end' ? 'right' : k] = borderOf(n);
  }
  return out;
}

/** ความสูงของเนื้อหาในเซลล์/กล่อง: before ของย่อหน้าแรก + บรรทัด + after ของทุกย่อหน้า (Word นับ after ของย่อหน้าสุดท้ายในเซลล์ด้วย) */
async function measureBlocks(ctx: Ctx, blocks: XNode[], w: number): Promise<number> {
  let h = 0;
  for (const b of blocks) {
    if (b.n === 'w:p') {
      const pl = await layoutParagraph(ctx, b, w, { page: 1, pages: 1 });
      if (pl.frame) continue;
      h += pl.before + pl.lines.reduce((s, l) => s + l.h, 0) + pl.after;
    } else if (b.n === 'w:tbl') h += (await layoutTable(ctx, b, w)).rows.reduce((s, r) => s + r.h, 0);
  }
  return h;
}

async function drawBlocksAt(ctx: Ctx, page: PDFPage, blocks: XNode[], x: number, top: number, w: number, sec: Section) {
  let y = top;
  for (const b of blocks) {
    if (b.n === 'w:p') {
      const pl = await layoutParagraph(ctx, b, w, { page: 1, pages: 1 });
      y -= pl.before;
      await drawAnchors(ctx, page, sec, pl.anchors, y);
      for (const ln of pl.lines) {
        if (pl.pp.shd) page.drawRectangle({ x: x + pl.indL, y: y - ln.h, width: w - pl.indL - pl.indR, height: ln.h, color: toColor(pl.pp.shd) });
        drawLine(ctx, page, pl, ln, x, y, w); y -= ln.h;
      }
      y -= pl.after;
    } else if (b.n === 'w:tbl') {
      const t = await layoutTable(ctx, b, w);
      y = await drawTableRows(ctx, page, t, t.rows, x, y, sec);
    }
  }
}

interface TRow { cells: TCell[]; h: number; exact: boolean; header: boolean }
interface TLayout { x0: number; cols: number[]; rows: TRow[]; borders: Record<string, Border | null | undefined>; mar: { l: number; r: number; t: number; b: number } }

async function layoutTable(ctx: Ctx, tbl: XNode, availW: number): Promise<TLayout> {
  const tp = kid(tbl, 'w:tblPr');
  const styleId = val(kid(tp, 'w:tblStyle')) ?? ctx.styles.defaultTable;
  const chain = styleChain(ctx.styles, styleId);
  // เส้นขอบ/ระยะในเซลล์: สไตล์ตาราง → ค่าตรง
  let borders: Record<string, Border | null | undefined> = {};
  const mar = { l: 5.4, r: 5.4, t: 0, b: 0 };
  const readMar = (m: XNode | undefined) => {
    if (!m) return;
    const g = (k: string) => kid(m, `w:${k}`);
    if (g('left') ?? g('start')) mar.l = tw((g('left') ?? g('start'))!.a['w:w']);
    if (g('right') ?? g('end')) mar.r = tw((g('right') ?? g('end'))!.a['w:w']);
    if (g('top')) mar.t = tw(g('top')!.a['w:w']);
    if (g('bottom')) mar.b = tw(g('bottom')!.a['w:w']);
  };
  for (const d of chain) { borders = { ...borders, ...tblBordersOf(kid(d.tbl, 'w:tblBorders')) }; readMar(kid(d.tbl, 'w:tblCellMar')); }
  borders = { ...borders, ...tblBordersOf(kid(tp, 'w:tblBorders')) };
  readMar(kid(tp, 'w:tblCellMar'));
  // คอลัมน์
  let cols = kids(kid(tbl, 'w:tblGrid'), 'w:gridCol').map(g => tw(g.a['w:w']));
  const rowsX = kids(tbl, 'w:tr');
  if (!cols.length || cols.every(c => !c)) {
    const n = Math.max(1, ...rowsX.map(r => kids(r, 'w:tc').reduce((s, tc) => s + parseInt(val(kid(kid(tc, 'w:tcPr'), 'w:gridSpan')) ?? '1', 10), 0)));
    cols = Array(n).fill(availW / n);
  }
  const total = cols.reduce((a, b) => a + b, 0);
  const tblW = kid(tp, 'w:tblW');
  if (tblW?.a['w:type'] === 'pct') { const pct = parseFloat(tblW.a['w:w'] ?? '5000') / 5000; cols = cols.map(c => (c / total) * availW * pct); }
  else if (total > availW * 1.6) cols = cols.map(c => (c / total) * availW);
  const width = cols.reduce((a, b) => a + b, 0);
  const jc = val(kid(tp, 'w:jc'));
  const ind = tw(kid(tp, 'w:tblInd')?.a['w:w']);
  const x0 = jc === 'center' ? (availW - width) / 2 : jc === 'right' || jc === 'end' ? availW - width : ind - (mar.l > 0 ? 0 : 0);
  // แถว
  const rows: TRow[] = [];
  for (const tr of rowsX) {
    const trPr = kid(tr, 'w:trPr');
    const th = kid(trPr, 'w:trHeight');
    const cells: TCell[] = [];
    let g = parseInt(val(kid(trPr, 'w:gridBefore')) ?? '0', 10);
    for (const tc of kids(tr, 'w:tc')) {
      const pr = kid(tc, 'w:tcPr');
      const span = parseInt(val(kid(pr, 'w:gridSpan')) ?? '1', 10);
      const vm = kid(pr, 'w:vMerge');
      const shd = kid(pr, 'w:shd');
      const tcm = kid(pr, 'w:tcMar');
      const cm: TCell['mar'] = {};
      if (tcm) { const gg = (k: string) => kid(tcm, `w:${k}`); if (gg('left') ?? gg('start')) cm.l = tw((gg('left') ?? gg('start'))!.a['w:w']); if (gg('right') ?? gg('end')) cm.r = tw((gg('right') ?? gg('end'))!.a['w:w']); if (gg('top')) cm.t = tw(gg('top')!.a['w:w']); if (gg('bottom')) cm.b = tw(gg('bottom')!.a['w:w']); }
      cells.push({
        node: tc, gridStart: g, span, vMerge: vm ? (vm.a['w:val'] === 'restart' ? 'restart' : 'continue') : null,
        shd: shd ? hex(shd.a['w:fill']) : null, borders: tblBordersOf(kid(pr, 'w:tcBorders')) as Record<string, Border | null>,
        vAlign: val(kid(pr, 'w:vAlign')) ?? 'top', mar: cm,
      });
      g += span;
    }
    // ความสูงเนื้อหา
    let h = 0;
    for (const c of cells) {
      if (c.vMerge === 'continue') continue;
      const cw = cols.slice(c.gridStart, c.gridStart + c.span).reduce((a, b) => a + b, 0) - (c.mar.l ?? mar.l) - (c.mar.r ?? mar.r);
      if (c.vMerge === 'restart') continue; // ผสานแนวตั้ง: คิดทีหลัง
      h = Math.max(h, await measureBlocks(ctx, c.node.c.filter(n => n.n === 'w:p' || n.n === 'w:tbl'), Math.max(4, cw)) + (c.mar.t ?? mar.t) + (c.mar.b ?? mar.b));
    }
    const rule = th?.a['w:hRule'] ?? 'atLeast';
    const thV = tw(th?.a['w:val']);
    if (th) h = rule === 'exact' ? thV : Math.max(h, thV);
    rows.push({ cells, h: Math.max(h, 1), exact: rule === 'exact', header: !!onOff(kid(trPr, 'w:tblHeader')) });
  }
  // เซลล์ผสานแนวตั้ง: ถ้าเนื้อหาสูงกว่าแถวที่รวมกัน ขยายแถวสุดท้าย
  for (let ri = 0; ri < rows.length; ri++) {
    for (const c of rows[ri].cells) {
      if (c.vMerge !== 'restart') continue;
      let last = ri;
      while (last + 1 < rows.length && rows[last + 1].cells.some(x => x.gridStart === c.gridStart && x.vMerge === 'continue')) last++;
      const cw = cols.slice(c.gridStart, c.gridStart + c.span).reduce((a, b) => a + b, 0) - (c.mar.l ?? mar.l) - (c.mar.r ?? mar.r);
      const need = await measureBlocks(ctx, c.node.c.filter(n => n.n === 'w:p' || n.n === 'w:tbl'), Math.max(4, cw)) + (c.mar.t ?? mar.t) + (c.mar.b ?? mar.b);
      const have = rows.slice(ri, last + 1).reduce((s, r) => s + r.h, 0);
      if (need > have && !rows[last].exact) rows[last].h += need - have;
      (c as any).lastRow = last;
    }
  }
  return { x0, cols, rows, borders, mar };
}

async function drawTableRows(ctx: Ctx, page: PDFPage, t: TLayout, rows: TRow[], left: number, top: number, sec: Section): Promise<number> {
  const colX = [0]; for (const c of t.cols) colX.push(colX[colX.length - 1] + c);
  let y = top;
  const allRows = t.rows;
  for (const row of rows) {
    const ri = allRows.indexOf(row);
    for (const c of row.cells) {
      if (c.vMerge === 'continue') continue;
      const lastRow = c.vMerge === 'restart' ? ((c as any).lastRow ?? ri) : ri;
      const h = allRows.slice(ri, lastRow + 1).reduce((s, r) => s + r.h, 0);
      const x1 = left + t.x0 + colX[c.gridStart], x2 = left + t.x0 + colX[Math.min(colX.length - 1, c.gridStart + c.span)];
      if (c.shd) page.drawRectangle({ x: x1, y: y - h, width: x2 - x1, height: h, color: toColor(c.shd) });
      const ml = c.mar.l ?? t.mar.l, mr = c.mar.r ?? t.mar.r, mt = c.mar.t ?? t.mar.t, mb = c.mar.b ?? t.mar.b;
      const blocks = c.node.c.filter(n => n.n === 'w:p' || n.n === 'w:tbl');
      const innerW = Math.max(4, x2 - x1 - ml - mr);
      let ct = y - mt;
      if (c.vAlign !== 'top') {
        const ch = await measureBlocks(ctx, blocks, innerW);
        const free = h - mt - mb - ch;
        if (free > 0) ct -= c.vAlign === 'center' ? free / 2 : free;
      }
      await drawBlocksAt(ctx, page, blocks, x1 + ml, ct, innerW, sec);
    }
    // เส้นขอบ
    for (const c of row.cells) {
      const x1 = left + t.x0 + colX[c.gridStart], x2 = left + t.x0 + colX[Math.min(colX.length - 1, c.gridStart + c.span)];
      const isFirstRow = ri === 0, isLastRow = ri === allRows.length - 1;
      const nextContinues = ri + 1 < allRows.length && allRows[ri + 1].cells.some(x => x.gridStart === c.gridStart && x.vMerge === 'continue');
      const pick = (own: Border | null | undefined, edge: string, inside: string, outer: boolean) => (own !== undefined ? own : outer ? t.borders[edge] : t.borders[inside]) ?? null;
      const top = c.vMerge === 'continue' ? null : pick(c.borders.top, 'top', 'insideH', isFirstRow);
      const bottom = nextContinues ? null : pick(c.borders.bottom, 'bottom', 'insideH', isLastRow);
      const l = pick(c.borders.left, 'left', 'insideV', c.gridStart === 0);
      const r = pick(c.borders.right, 'right', 'insideV', c.gridStart + c.span >= t.cols.length);
      if (top) drawBorderLine(page, x1, y, x2, y, top);
      if (bottom) drawBorderLine(page, x1, y - row.h, x2, y - row.h, bottom);
      if (l) drawBorderLine(page, x1, y, x1, y - row.h, l);
      if (r) drawBorderLine(page, x2, y, x2, y - row.h, r);
    }
    y -= row.h;
  }
  return y;
}

async function placeTable(ctx: Ctx, flow: Flow, tbl: XNode) {
  flow.frameStack = null;
  const t = await layoutTable(ctx, tbl, flow.width);
  const headers = t.rows.filter((r, i) => r.header && t.rows.slice(0, i).every(x => x.header));
  let i = 0;
  while (i < t.rows.length) {
    const avail = flow.y - flow.bottom;
    // แถวที่ใส่ในหน้านี้ได้
    let n = 0, h = 0;
    while (i + n < t.rows.length && h + t.rows[i + n].h <= avail + 0.5) { h += t.rows[i + n].h; n++; }
    if (n === 0) {
      if (!flow.atTop) { flow.newPage(flow.sec, false); if (i > 0 && headers.length) { flow.y = await drawTableRows(ctx, flow.page, t, headers, flow.left, flow.y, flow.sec); } continue; }
      n = 1; // แถวสูงเกินหน้า: วางไปเลย
    }
    flow.y = await drawTableRows(ctx, flow.page, t, t.rows.slice(i, i + n), flow.left, flow.y, flow.sec);
    flow.atTop = false;
    i += n;
    if (i < t.rows.length) { flow.newPage(flow.sec, false); if (headers.length) flow.y = await drawTableRows(ctx, flow.page, t, headers, flow.left, flow.y, flow.sec); }
  }
  flow.lastPara = null;
}

// ============================================================================
// ทางเข้า
// ============================================================================
export interface DocxRenderOptions {
  /** ฟอนต์สำรอง (Sarabun) */
  fontBytes: Uint8Array;
  /**
   * โหลดไฟล์ฟอนต์จริงตามชื่อครอบครัว (จากเครื่องผู้ใช้) — คืน null ถ้าไม่มี
   * bytes อาจเป็นไฟล์รวม (.ttc) ให้ระบุ postscriptName ของแบบที่ต้องการ
   */
  loadFont?: LoadFontFn;
}

/** ชื่อฟอนต์ที่เอกสารใช้ (ตัดฟอนต์สัญลักษณ์) */
function fontFamiliesIn(xmls: string[], theme: Theme): string[] {
  const set = new Set<string>();
  for (const x of xmls) for (const m of x.matchAll(/w:(?:ascii|hAnsi|cs|eastAsia)="([^"]+)"/g)) set.add(m[1]);
  for (const t of [theme.major, theme.minor, theme.majorTh, theme.minorTh]) if (t) set.add(t);
  return [...set].filter(n => !/^(symbol|wingdings|webdings|marlett)/i.test(n));
}

export async function renderDocxToPdf(data: ArrayBuffer | Uint8Array, o: DocxRenderOptions): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  const docPath = 'word/document.xml';
  const docXml = await zip.file(docPath)?.async('text');
  if (!docXml) throw new Error('ไม่ใช่ไฟล์ Word (.docx) ที่ถูกต้อง');
  const rels = await readRels(zip, docPath);
  // ธีมฟอนต์
  const theme: Theme = { major: 'Calibri Light', minor: 'Calibri', majorTh: '', minorTh: '' };
  const themePath = [...rels.values()].find(p => /theme/.test(p));
  const thXml = themePath ? await zip.file(themePath)?.async('text') : undefined;
  if (thXml) {
    const tr = parseXml(thXml);
    const fs = desc(tr, 'a:fontScheme')[0];
    const mj = kid(fs, 'a:majorFont'), mn = kid(fs, 'a:minorFont');
    theme.major = kid(mj, 'a:latin')?.a.typeface || theme.major;
    theme.minor = kid(mn, 'a:latin')?.a.typeface || theme.minor;
    theme.majorTh = kid(mj, 'a:cs')?.a.typeface || kids(mj, 'a:font').find(f => f.a.script === 'Thai')?.a.typeface || '';
    theme.minorTh = kid(mn, 'a:cs')?.a.typeface || kids(mn, 'a:font').find(f => f.a.script === 'Thai')?.a.typeface || '';
  }
  const stylesPath = [...rels.values()].find(p => p.endsWith('styles.xml') && !p.includes('stylesWithEffects')) ?? 'word/styles.xml';
  const styles = readStyles(await zip.file(stylesPath)?.async('text'), theme);
  const numPath = [...rels.values()].find(p => p.endsWith('numbering.xml'));
  const numbering = readNumbering(numPath ? await zip.file(numPath)?.async('text') : undefined, theme);
  const settingsPath = [...rels.values()].find(p => p.endsWith('settings.xml'));
  const settingsXml = settingsPath ? await zip.file(settingsPath)?.async('text') : undefined;
  const defaultTab = settingsXml ? tw(/<w:defaultTabStop w:val="(\d+)"/.exec(settingsXml)?.[1], 36) : 36;

  const doc = await PDFDocument.create();
  const fontkit = await import('@pdf-lib/fontkit');
  doc.registerFontkit((fontkit as any).default || fontkit);
  const font = await doc.embedFont(o.fontBytes, { subset: true });
  const ctx: Ctx = { doc, font, supported: new Set<number>(font.getCharacterSet()), fonts: new FontBook(doc, font), styles, numbering, theme, zip, rels, defaultTab, images: new Map(), counters: new Map() };
  // ฟอนต์จริงจากเครื่อง (ถ้ามีให้) — ตัวอักษร ขนาด และระยะบรรทัดตรงกับที่ Word แสดง
  {
    const parts: string[] = [docXml];
    for (const p of [stylesPath, numPath, ...[...rels.values()].filter(v => /(header|footer)\d*\.xml$/.test(v))]) {
      const t = p ? await zip.file(p)?.async('text') : undefined;
      if (t) parts.push(t);
    }
    if (o.loadFont) for (const fam of fontFamiliesIn(parts, theme)) await ctx.fonts.addFamily(fam, o.loadFont);
    ctx.supported = ctx.fonts.supported;
  }

  const root = parseXml(docXml);
  const body = desc(root, 'w:body')[0];
  if (!body) throw new Error('ไม่พบเนื้อหาในไฟล์ Word');
  // ส่วน (section): sectPr ในย่อหน้า = จบส่วนนั้น; sectPr ท้าย body = ส่วนสุดท้าย
  const blocks = body.c.filter(c => c.n === 'w:p' || c.n === 'w:tbl' || c.n === 'w:sdt');
  const flatBlocks: XNode[] = [];
  for (const b of blocks) { if (b.n === 'w:sdt') flatBlocks.push(...(kid(b, 'w:sdtContent')?.c.filter(c => c.n === 'w:p' || c.n === 'w:tbl') ?? [])); else flatBlocks.push(b); }
  const sections: { sec: Section; blocks: XNode[] }[] = [];
  let curBlocks: XNode[] = [];
  for (const b of flatBlocks) {
    curBlocks.push(b);
    const sp = b.n === 'w:p' ? kid(kid(b, 'w:pPr'), 'w:sectPr') : undefined;
    if (sp) { sections.push({ sec: readSection(sp, rels), blocks: curBlocks }); curBlocks = []; }
  }
  sections.push({ sec: readSection(kid(body, 'w:sectPr'), rels), blocks: curBlocks });

  // หัว/ท้ายกระดาษ: โหลดล่วงหน้าเพื่อวัดความสูง
  const hfCache = new Map<string, XNode[]>();
  const hfBlocks = async (path: string | undefined) => {
    if (!path) return null;
    if (!hfCache.has(path)) {
      const x = await zip.file(path)?.async('text');
      const r = x ? parseXml(x) : null;
      const top = r ? r.c.find(c => c.n === 'w:hdr' || c.n === 'w:ftr') : undefined;
      hfCache.set(path, top ? top.c.filter(c => c.n === 'w:p' || c.n === 'w:tbl') : []);
    }
    return hfCache.get(path)!;
  };
  const measureHf = async (path: string | undefined, w: number) => {
    const bl = await hfBlocks(path);
    if (!bl?.length) return 0;
    const save = ctx.rels; ctx.rels = await readRels(zip, path!);
    const h = await measureBlocks(ctx, bl, w);
    ctx.rels = save;
    return h;
  };
  for (const { sec } of sections) {
    const w = sec.w - sec.ml - sec.mr;
    const hh = Math.max(await measureHf(sec.headers.default, w), await measureHf(sec.headers.first, w));
    const fh = Math.max(await measureHf(sec.footers.default, w), await measureHf(sec.footers.first, w));
    sec.bodyTop = Math.max(sec.mt, sec.mh + hh);
    sec.bodyBottom = Math.max(sec.mb, sec.mf + fh);
  }
  const flow = new Flow(ctx);
  for (let si = 0; si < sections.length; si++) {
    const { sec, blocks: bl } = sections[si];
    if (si === 0 || sec.type !== 'continuous' || !flow.page) flow.newPage(sec, true);
    else flow.sec = sec;
    for (const b of bl) {
      if (b.n === 'w:p') await placeParagraph(ctx, flow, b, () => flow.pages.length);
      else if (b.n === 'w:tbl') await placeTable(ctx, flow, b);
    }
  }
  // หน้าว่างท้ายเอกสาร (จากตัวแบ่งหน้าท้ายสุด) ตัดทิ้ง
  // หัว/ท้ายกระดาษ (รู้จำนวนหน้าแล้ว)
  const total = flow.pages.length;
  // ความสัมพันธ์ของหัว/ท้ายกระดาษใช้ไฟล์ rels ของส่วนหัวนั้นเอง (รูปโลโก้)
  for (let i = 0; i < flow.pages.length; i++) {
    const { page, sec, firstOfSection } = flow.pages[i];
    const kind = firstOfSection && sec.titlePg ? 'first' : (i + 1) % 2 === 0 && sec.headers.even ? 'even' : 'default';
    const tw2 = sec.w - sec.ml - sec.mr;
    for (const [paths, isHeader] of [[sec.headers, true], [sec.footers, false]] as [Record<string, string>, boolean][]) {
      const path = paths[kind] ?? (kind === 'first' ? undefined : paths.default);
      const bl = await hfBlocks(path);
      if (!bl?.length) continue;
      const saveRels = ctx.rels;
      ctx.rels = await readRels(zip, path!);
      const pageCtx = { page: i + 1, pages: total };
      // วัดความสูง (ท้ายกระดาษจัดชิดล่าง)
      let h = 0;
      const pls: ParaLayout[] = [];
      for (const b of bl) if (b.n === 'w:p') { const pl = await layoutParagraph(ctx, b, tw2, pageCtx); pls.push(pl); h += pl.before + pl.lines.reduce((s, l) => s + l.h, 0) + pl.after; }
      let y = isHeader ? sec.h - sec.mh : sec.mf + h;
      let k = 0;
      for (const b of bl) {
        if (b.n === 'w:p') {
          const pl = pls[k++];
          y -= pl.before;
          await drawAnchors(ctx, page, sec, pl.anchors, y);
          for (const ln of pl.lines) { drawLine(ctx, page, pl, ln, sec.ml, y, tw2); y -= ln.h; }
          y -= pl.after;
        } else if (b.n === 'w:tbl') {
          const t = await layoutTable(ctx, b, tw2);
          y = await drawTableRows(ctx, page, t, t.rows, sec.ml, y, sec);
        }
      }
      ctx.rels = saveRels;
    }
  }
  doc.setCreator('QS PDF Studio');
  ctx.fonts.prune(); // ไม่ฝังฟอนต์จริงที่โหลดมาแต่ไม่ได้ใช้
  return await doc.save();
}

async function readRels(zip: JSZip, partPath: string): Promise<Map<string, string>> {
  const dir = partPath.replace(/[^/]+$/, '');
  const relPath = `${dir}_rels/${partPath.slice(dir.length)}.rels`;
  const out = new Map<string, string>();
  const f = zip.file(relPath);
  if (!f) return out;
  const root = parseXml(await f.async('text'));
  for (const r of desc(root, 'Relationship')) {
    if (r.a.TargetMode === 'External') continue;
    let target = r.a.Target ?? '';
    if (target.startsWith('/')) target = target.slice(1);
    else {
      const parts = (dir + target).split('/');
      const norm: string[] = [];
      for (const p of parts) { if (p === '..') norm.pop(); else if (p !== '.' && p !== '') norm.push(p); }
      target = norm.join('/');
    }
    out.set(r.a.Id, target);
  }
  return out;
}
