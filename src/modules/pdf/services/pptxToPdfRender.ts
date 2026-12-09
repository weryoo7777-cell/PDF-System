/**
 * PowerPoint (.pptx) → PDF แบบ "เหมือนที่ส่งออกจาก PowerPoint" — วาดสไลด์เองจากโครงสร้างไฟล์ (ไม่ใช่ดึงข้อความเปล่า):
 * ขนาดสไลด์, พื้นหลัง (สีเดียว/ไล่สี/รูป, สืบทอดสไลด์ → เค้าโครง → ต้นแบบ), รูปร่างจากต้นแบบ/เค้าโครง,
 * ตัวยึด (placeholder) สืบทอดตำแหน่ง/สไตล์ข้อความ, สีธีม + ตัวปรับสี (lumMod/lumOff/tint/shade/alpha),
 * รูปร่างสำเร็จรูปที่ใช้บ่อย + รูปร่างอิสระ (custGeom), เส้น (หนา/ประ/หัวลูกศร), เติมรูปภาพ (ครอบตัด/ยืด/ตัดตามรูปร่าง),
 * กลุ่ม (สเกลพิกัดลูก), หมุน/พลิก, กล่องข้อความ (ระยะขอบใน, จัดแนวบน/กลาง/ล่าง, ตัดบรรทัดไทย, ระยะบรรทัด/ย่อหน้า,
 * สัญลักษณ์/ลำดับเลข, ปรับขนาดอัตโนมัติ, ข้อความแนวตั้ง), ตาราง (สไตล์ตาราง, ผสานเซลล์, เส้นขอบ, สีพื้น), SmartArt (จากภาพวาดสำรอง)
 * ฟอนต์: ฟอนต์ที่ฝังมาในไฟล์ (.fntdata) → ฟอนต์ในเครื่องผู้ใช้ → Sarabun (officeFonts.ts)
 * ยังไม่รองรับ: แผนภูมิ (chart), เอฟเฟกต์เงา/เรืองแสง/3 มิติ, WordArt แบบบิดตัวอักษร
 */
import JSZip from 'jszip';
import {
  PDFDocument, rgb, degrees, pushGraphicsState, popGraphicsState, setTextRenderingMode, TextRenderingMode, setLineWidth,
  setStrokingColor, setCharacterSpacing, concatTransformationMatrix, moveTo, lineTo, appendBezierCurve, closePath, clip, endPath,
  LineCapStyle, PDFName, PDFDict, PDFOperator, PDFOperatorNames, type PDFFont, type PDFPage, type PDFImage,
} from 'pdf-lib';
import { parseXml, type XNode } from './docxToPdfRender';
import { FontBook, visualScale, lineFactor, splitWords, eotToSfnt, type FaceKey, type LoadFontFn } from './officeFonts';

// ============================================================================
// ตัวช่วย XML / แพ็กเกจ
// ============================================================================
const EMU = 12700; // EMU ต่อ pt
const kid = (x: XNode | undefined, n: string) => x?.c.find(c => c.n === n);
const kids = (x: XNode | undefined, n: string) => x?.c.filter(c => c.n === n) ?? [];
const num = (v: string | undefined, d = 0) => { const n = v === undefined ? NaN : parseFloat(v); return Number.isFinite(n) ? n : d; };
const isOn = (v: string | undefined) => v === '1' || v === 'true' || v === 'on';
const textOf = (x: XNode): string => (x.n === '#text' ? x.t ?? '' : x.c.map(textOf).join(''));
function desc(x: XNode | undefined, n: string, out: XNode[] = []): XNode[] {
  if (!x) return out;
  for (const c of x.c) { if (c.n === n) out.push(c); desc(c, n, out); }
  return out;
}
const dirOf = (p: string) => p.slice(0, p.lastIndexOf('/') + 1);
function resolvePath(base: string, target: string) {
  if (target.startsWith('/')) return target.slice(1);
  const out: string[] = [];
  for (const s of (dirOf(base) + target).split('/')) { if (s === '..') out.pop(); else if (s && s !== '.') out.push(s); }
  return out.join('/');
}
interface Rel { target: string; type: string; external: boolean }
async function readRels(zip: JSZip, part: string): Promise<Map<string, Rel>> {
  const m = new Map<string, Rel>();
  const x = await zip.file(`${dirOf(part)}_rels/${part.slice(part.lastIndexOf('/') + 1)}.rels`)?.async('text');
  if (!x) return m;
  for (const r of desc(parseXml(x), 'Relationship')) {
    const external = r.a.TargetMode === 'External';
    m.set(r.a.Id, { target: external ? r.a.Target : resolvePath(part, r.a.Target), type: r.a.Type ?? '', external });
  }
  return m;
}
const relOfType = (rels: Map<string, Rel>, t: RegExp) => [...rels.values()].find(r => t.test(r.type) && !r.external)?.target;

// ============================================================================
// สี / ธีม
// ============================================================================
type RGB = [number, number, number];
interface Paint { c: RGB; a: number }
interface FontSet { latin: string; ea: string; cs: string }
interface Theme { colors: Record<string, RGB>; major: FontSet; minor: FontSet; fills: XNode[]; lines: XNode[]; bgFills: XNode[] }
interface ColorCtx { theme: Theme; map: Record<string, string>; ph?: Paint }

const hex = (h: string | undefined): RGB => {
  const v = /^[0-9a-f]{6}$/i.test(h ?? '') ? h! : '000000';
  return [parseInt(v.slice(0, 2), 16) / 255, parseInt(v.slice(2, 4), 16) / 255, parseInt(v.slice(4, 6), 16) / 255];
};
const PRESET: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080',
  orange: 'FFA500', purple: '800080', navy: '000080', silver: 'C0C0C0', maroon: '800000', lime: '00FF00', cyan: '00FFFF', magenta: 'FF00FF',
  ltGray: 'D3D3D3', dkGray: 'A9A9A9', darkBlue: '00008B', darkRed: '8B0000', lightBlue: 'ADD8E6',
};
function rgb2hsl([r, g, b]: RGB): [number, number, number] {
  const mx = Math.max(r, g, b), mn = Math.min(r, g, b), l = (mx + mn) / 2;
  if (mx === mn) return [0, 0, l];
  const d = mx - mn, s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
  const h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h / 6, s, l];
}
function hsl2rgb(h: number, s: number, l: number): RGB {
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  const f = (t: number) => { t = ((t % 1) + 1) % 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < 1 / 2 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  return [f(h + 1 / 3), f(h), f(h - 1 / 3)];
}
const clamp01 = (v: number) => Math.max(0, Math.min(1, v));
const lin2s = (v: number) => (v <= 0.0031308 ? 12.92 * v : 1.055 * Math.pow(v, 1 / 2.4) - 0.055);
const s2lin = (v: number) => (v <= 0.04045 ? v / 12.92 : Math.pow((v + 0.055) / 1.055, 2.4));

function colorOf(n: XNode | undefined, cc: ColorCtx): Paint | undefined {
  if (!n) return undefined;
  let c: RGB; let a = 1;
  switch (n.n) {
    case 'a:srgbClr': c = hex(n.a.val); break;
    case 'a:schemeClr': {
      const v = n.a.val;
      if (v === 'phClr') { c = cc.ph?.c ?? [0, 0, 0]; a = cc.ph?.a ?? 1; }
      else c = cc.theme.colors[cc.map[v] ?? v] ?? cc.theme.colors[v] ?? [0, 0, 0];
      break;
    }
    case 'a:sysClr': c = hex(n.a.lastClr ?? (/window$/i.test(n.a.val ?? '') ? 'FFFFFF' : '000000')); break;
    case 'a:prstClr': c = hex(PRESET[n.a.val] ?? '000000'); break;
    case 'a:scrgbClr': c = [lin2s(num(n.a.r) / 100000), lin2s(num(n.a.g) / 100000), lin2s(num(n.a.b) / 100000)]; break;
    case 'a:hslClr': c = hsl2rgb(num(n.a.hue) / 21600000, num(n.a.sat) / 100000, num(n.a.lum) / 100000); break;
    default: return undefined;
  }
  c = [...c] as RGB;
  for (const m of n.c) {
    const v = num(m.a.val) / 100000;
    switch (m.n) {
      case 'a:alpha': a = v; break;
      case 'a:alphaMod': a *= v; break;
      case 'a:alphaOff': a += v; break;
      // tint/shade ของ Office คำนวณในปริภูมิสีเชิงเส้น (linear RGB)
      case 'a:tint': c = c.map(x => lin2s(s2lin(x) * v + (1 - v))) as RGB; break;
      case 'a:shade': c = c.map(x => lin2s(s2lin(x) * v)) as RGB; break;
      case 'a:inv': c = c.map(x => 1 - x) as RGB; break;
      case 'a:gray': { const g = 0.3 * c[0] + 0.59 * c[1] + 0.11 * c[2]; c = [g, g, g]; break; }
      case 'a:comp': { const [h, s, l] = rgb2hsl(c); c = hsl2rgb(h + 0.5, s, l); break; }
      case 'a:lumMod': case 'a:lumOff': case 'a:satMod': case 'a:satOff': case 'a:hueMod': case 'a:hueOff': {
        let [h, s, l] = rgb2hsl(c);
        if (m.n === 'a:lumMod') l *= v; else if (m.n === 'a:lumOff') l += v;
        else if (m.n === 'a:satMod') s *= v; else if (m.n === 'a:satOff') s += v;
        else if (m.n === 'a:hueMod') h *= v; else h += num(m.a.val) / 21600000;
        c = hsl2rgb(h, clamp01(s), clamp01(l));
        break;
      }
      case 'a:red': c[0] = v; break;
      case 'a:green': c[1] = v; break;
      case 'a:blue': c[2] = v; break;
      default: break;
    }
  }
  return { c: c.map(clamp01) as RGB, a: clamp01(a) };
}
/** สีลูกตัวแรกของโหนด (เช่น a:solidFill) */
const colorIn = (n: XNode | undefined, cc: ColorCtx) => { for (const ch of n?.c ?? []) { const p = colorOf(ch, cc); if (p) return p; } return undefined; };
const toRgb = (p: Paint) => rgb(p.c[0], p.c[1], p.c[2]);

function readTheme(xml: string | undefined): Theme {
  const th: Theme = {
    colors: {
      dk1: [0, 0, 0], lt1: [1, 1, 1], dk2: hex('44546A'), lt2: hex('E7E6E6'), accent1: hex('4472C4'), accent2: hex('ED7D31'),
      accent3: hex('A5A5A5'), accent4: hex('FFC000'), accent5: hex('5B9BD5'), accent6: hex('70AD47'), hlink: hex('0563C1'), folHlink: hex('954F72'),
    },
    major: { latin: 'Calibri Light', ea: '', cs: '' }, minor: { latin: 'Calibri', ea: '', cs: '' }, fills: [], lines: [], bgFills: [],
  };
  if (!xml) return th;
  const r = parseXml(xml);
  const cs = desc(r, 'a:clrScheme')[0];
  const dummy: ColorCtx = { theme: th, map: {} };
  for (const c of cs?.c ?? []) {
    if (c.n === '#text') continue;
    const p = colorIn(c, dummy);
    if (p) th.colors[c.n.replace(/^a:/, '')] = p.c;
  }
  const fs = desc(r, 'a:fontScheme')[0];
  const fset = (n: XNode | undefined): FontSet => ({
    latin: kid(n, 'a:latin')?.a.typeface || '',
    ea: kid(n, 'a:ea')?.a.typeface || '',
    cs: kid(n, 'a:cs')?.a.typeface || kids(n, 'a:font').find(f => f.a.script === 'Thai')?.a.typeface || '',
  });
  if (fs) { th.major = fset(kid(fs, 'a:majorFont')); th.minor = fset(kid(fs, 'a:minorFont')); }
  th.fills = (desc(r, 'a:fillStyleLst')[0]?.c ?? []).filter(c => c.n !== '#text');
  th.lines = kids(desc(r, 'a:lnStyleLst')[0], 'a:ln');
  th.bgFills = (desc(r, 'a:bgFillStyleLst')[0]?.c ?? []).filter(c => c.n !== '#text');
  return th;
}

// ============================================================================
// เมทริกซ์ (พิกัด y ลง) : x' = a x + c y + e, y' = b x + d y + f
// ============================================================================
type M = [number, number, number, number, number, number];
const I: M = [1, 0, 0, 1, 0, 0];
const mul = (m: M, n: M): M => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
  m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];
const ap = (m: M, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
const T = (x: number, y: number): M => [1, 0, 0, 1, x, y];
const S = (x: number, y: number): M => [x, 0, 0, y, 0, 0];
const R = (deg: number): M => { const r = (deg * Math.PI) / 180, c = Math.cos(r), s = Math.sin(r); return [c, s, -s, c, 0, 0]; };

interface Xfrm { x: number; y: number; w: number; h: number; rot: number; flipH: boolean; flipV: boolean; chX: number; chY: number; chW: number; chH: number }
function readXfrm(n: XNode | undefined): Xfrm | null {
  if (!n) return null;
  const off = kid(n, 'a:off'), ext = kid(n, 'a:ext'), cho = kid(n, 'a:chOff'), che = kid(n, 'a:chExt');
  if (!off && !ext) return null;
  return {
    x: num(off?.a.x), y: num(off?.a.y), w: num(ext?.a.cx), h: num(ext?.a.cy), rot: num(n.a.rot) / 60000,
    flipH: isOn(n.a.flipH), flipV: isOn(n.a.flipV), chX: num(cho?.a.x), chY: num(cho?.a.y), chW: num(che?.a.cx), chH: num(che?.a.cy),
  };
}
/** พิกัดภายในรูปร่าง (0..w, 0..h) → พิกัดของแม่: หมุน/พลิกรอบจุดกึ่งกลาง */
const placeM = (x: Xfrm): M => mul(mul(mul(T(x.x + x.w / 2, x.y + x.h / 2), R(x.rot)), S(x.flipH ? -1 : 1, x.flipV ? -1 : 1)), T(-x.w / 2, -x.h / 2));

// ============================================================================
// รูปทรง
// ============================================================================
type Seg = { t: 'M' | 'L'; x: number; y: number } | { t: 'C'; x1: number; y1: number; x2: number; y2: number; x: number; y: number } | { t: 'Z' };
interface SubPath { segs: Seg[]; fill: boolean; stroke: boolean }

const K = 0.5522847498;
function ellipseSegs(cx: number, cy: number, rx: number, ry: number, rev = false): Seg[] {
  const s: Seg[] = [{ t: 'M', x: cx + rx, y: cy }];
  const q = rev ? -1 : 1;
  s.push({ t: 'C', x1: cx + rx, y1: cy + q * ry * K, x2: cx + rx * K, y2: cy + q * ry, x: cx, y: cy + q * ry });
  s.push({ t: 'C', x1: cx - rx * K, y1: cy + q * ry, x2: cx - rx, y2: cy + q * ry * K, x: cx - rx, y: cy });
  s.push({ t: 'C', x1: cx - rx, y1: cy - q * ry * K, x2: cx - rx * K, y2: cy - q * ry, x: cx, y: cy - q * ry });
  s.push({ t: 'C', x1: cx + rx * K, y1: cy - q * ry, x2: cx + rx, y2: cy - q * ry * K, x: cx + rx, y: cy });
  s.push({ t: 'Z' });
  return s;
}
/** ส่วนโค้งวงรี (มุมพารามิเตอร์ องศา, ตามเข็มนาฬิกาในพิกัด y ลง) → เบซิเยร์ */
function arcSegs(cx: number, cy: number, rx: number, ry: number, a0: number, sweep: number): Seg[] {
  const out: Seg[] = [];
  const n = Math.max(1, Math.ceil(Math.abs(sweep) / 90));
  const d = ((sweep / n) * Math.PI) / 180;
  let a = (a0 * Math.PI) / 180;
  const k = (4 / 3) * Math.tan(d / 4);
  for (let i = 0; i < n; i++) {
    const c0 = Math.cos(a), s0 = Math.sin(a), c1 = Math.cos(a + d), s1 = Math.sin(a + d);
    out.push({
      t: 'C', x1: cx + rx * (c0 - k * s0), y1: cy + ry * (s0 + k * c0), x2: cx + rx * (c1 + k * s1), y2: cy + ry * (s1 - k * c1),
      x: cx + rx * c1, y: cy + ry * s1,
    });
    a += d;
  }
  return out;
}
const polyPath = (pts: number[][], close = true): SubPath => ({
  segs: [...pts.map((p, i) => ({ t: (i ? 'L' : 'M') as 'L' | 'M', x: p[0], y: p[1] })), ...(close ? [{ t: 'Z' as const }] : [])],
  fill: close, stroke: true,
});
function roundRectSegs(w: number, h: number, r: [number, number, number, number] /* tl tr br bl */): Seg[] {
  const [tl, tr, br, bl] = r.map(v => Math.max(0, Math.min(v, w / 2, h / 2)));
  const s: Seg[] = [{ t: 'M', x: tl, y: 0 }, { t: 'L', x: w - tr, y: 0 }];
  if (tr) s.push(...arcSegs(w - tr, tr, tr, tr, 270, 90));
  s.push({ t: 'L', x: w, y: h - br });
  if (br) s.push(...arcSegs(w - br, h - br, br, br, 0, 90));
  s.push({ t: 'L', x: bl, y: h });
  if (bl) s.push(...arcSegs(bl, h - bl, bl, bl, 90, 90));
  s.push({ t: 'L', x: 0, y: tl });
  if (tl) s.push(...arcSegs(tl, tl, tl, tl, 180, 90));
  s.push({ t: 'Z' });
  return s;
}
function starPts(n: number, w: number, h: number, inner: number, cyF = 0.5): number[][] {
  const pts: number[][] = [];
  for (let i = 0; i < n * 2; i++) {
    const a = -Math.PI / 2 + (i * Math.PI) / n, r = i % 2 ? inner : 1;
    pts.push([w / 2 + (w / 2) * r * Math.cos(a), h * cyF + h * cyF * r * Math.sin(a) * (cyF === 0.5 ? 1 : 1)]);
  }
  return pts;
}

/** รูปร่างสำเร็จรูป (prstGeom) ที่ใช้บ่อย — ที่ไม่รู้จักใช้สี่เหลี่ยม */
function presetPath(name: string, w: number, h: number, av: Record<string, number>): SubPath[] {
  const ss = Math.min(w, h);
  const A = (k: string, d: number) => av[k] ?? d;
  const full = (segs: Seg[]): SubPath => ({ segs, fill: true, stroke: true });
  switch (name) {
    case 'rect': case 'flowChartProcess': case 'textBox': return [polyPath([[0, 0], [w, 0], [w, h], [0, h]])];
    case 'roundRect': case 'flowChartAlternateProcess': { const r = (ss * A('adj', 16667)) / 100000; return [full(roundRectSegs(w, h, [r, r, r, r]))]; }
    case 'round1Rect': { const r = (ss * A('adj', 16667)) / 100000; return [full(roundRectSegs(w, h, [0, r, 0, 0]))]; }
    case 'round2SameRect': { const r1 = (ss * A('adj1', 16667)) / 100000, r2 = (ss * A('adj2', 0)) / 100000; return [full(roundRectSegs(w, h, [r1, r1, r2, r2]))]; }
    case 'round2DiagRect': { const r1 = (ss * A('adj1', 16667)) / 100000, r2 = (ss * A('adj2', 0)) / 100000; return [full(roundRectSegs(w, h, [r1, r2, r1, r2]))]; }
    case 'flowChartTerminator': { const r = Math.min(w, h) / 2; return [full(roundRectSegs(w, h, [r, r, r, r]))]; }
    case 'snip1Rect': { const o = (ss * A('adj', 16667)) / 100000; return [polyPath([[0, 0], [w - o, 0], [w, o], [w, h], [0, h]])]; }
    case 'snip2SameRect': { const o = (ss * A('adj1', 16667)) / 100000; return [polyPath([[o, 0], [w - o, 0], [w, o], [w, h], [0, h], [0, o]])]; }
    case 'ellipse': case 'flowChartConnector': case 'circle': case 'cloud': case 'cloudCallout': case 'smileyFace': case 'flowChartOr': case 'flowChartSummingJunction':
      return [full(ellipseSegs(w / 2, h / 2, w / 2, h / 2))];
    case 'donut': {
      const t = (ss * A('adj', 25000)) / 100000;
      return [{ segs: [...ellipseSegs(w / 2, h / 2, w / 2, h / 2), ...ellipseSegs(w / 2, h / 2, Math.max(0, w / 2 - t), Math.max(0, h / 2 - t), true)], fill: true, stroke: true }];
    }
    case 'frame': {
      const t = (ss * A('adj1', 12500)) / 100000;
      return [{ segs: [...polyPath([[0, 0], [w, 0], [w, h], [0, h]]).segs, ...polyPath([[t, t], [t, h - t], [w - t, h - t], [w - t, t]]).segs], fill: true, stroke: true }];
    }
    case 'triangle': case 'flowChartExtract': { const x = (w * A('adj', 50000)) / 100000; return [polyPath([[x, 0], [w, h], [0, h]])]; }
    case 'flowChartMerge': return [polyPath([[0, 0], [w, 0], [w / 2, h]])];
    case 'rtTriangle': return [polyPath([[0, 0], [w, h], [0, h]])];
    case 'diamond': case 'flowChartDecision': return [polyPath([[w / 2, 0], [w, h / 2], [w / 2, h], [0, h / 2]])];
    case 'parallelogram': { const o = (ss * A('adj', 25000)) / 100000; return [polyPath([[o, 0], [w, 0], [w - o, h], [0, h]])]; }
    case 'flowChartInputOutput': { const o = w / 5; return [polyPath([[o, 0], [w, 0], [w - o, h], [0, h]])]; }
    case 'trapezoid': { const o = (ss * A('adj', 25000)) / 100000; return [polyPath([[o, 0], [w - o, 0], [w, h], [0, h]])]; }
    case 'flowChartManualOperation': return [polyPath([[0, 0], [w, 0], [w * 0.8, h], [w * 0.2, h]])];
    case 'pentagon': return [polyPath([[w / 2, 0], [w, h * 0.3804], [w * 0.809, h], [w * 0.191, h], [0, h * 0.3804]])];
    case 'hexagon': { const o = (ss * A('adj', 25000)) / 100000; return [polyPath([[o, 0], [w - o, 0], [w, h / 2], [w - o, h], [o, h], [0, h / 2]])]; }
    case 'flowChartPreparation': { const o = w / 5; return [polyPath([[o, 0], [w - o, 0], [w, h / 2], [w - o, h], [o, h], [0, h / 2]])]; }
    case 'octagon': { const o = (ss * A('adj', 29289)) / 100000; return [polyPath([[o, 0], [w - o, 0], [w, o], [w, h - o], [w - o, h], [o, h], [0, h - o], [0, o]])]; }
    case 'homePlate': { const o = (ss * A('adj', 50000)) / 100000; return [polyPath([[0, 0], [w - o, 0], [w, h / 2], [w - o, h], [0, h]])]; }
    case 'chevron': { const o = (ss * A('adj', 50000)) / 100000; return [polyPath([[0, 0], [w - o, 0], [w, h / 2], [w - o, h], [0, h], [o, h / 2]])]; }
    case 'rightArrow': case 'leftArrow': {
      const th = (h * A('adj1', 50000)) / 100000, hl = (ss * A('adj2', 50000)) / 100000, y1 = (h - th) / 2;
      const pts = [[0, y1], [w - hl, y1], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y1 + th], [0, y1 + th]];
      return [polyPath(name === 'leftArrow' ? pts.map(([x, y]) => [w - x, y]) : pts)];
    }
    case 'upArrow': case 'downArrow': {
      const th = (w * A('adj1', 50000)) / 100000, hl = (ss * A('adj2', 50000)) / 100000, x1 = (w - th) / 2;
      const pts = [[x1, h], [x1, hl], [0, hl], [w / 2, 0], [w, hl], [x1 + th, hl], [x1 + th, h]];
      return [polyPath(name === 'downArrow' ? pts.map(([x, y]) => [x, h - y]) : pts)];
    }
    case 'leftRightArrow': {
      const th = (h * A('adj1', 50000)) / 100000, hl = (ss * A('adj2', 50000)) / 100000, y1 = (h - th) / 2;
      return [polyPath([[0, h / 2], [hl, 0], [hl, y1], [w - hl, y1], [w - hl, 0], [w, h / 2], [w - hl, h], [w - hl, y1 + th], [hl, y1 + th], [hl, h]])];
    }
    case 'plus': case 'flowChartPredefinedProcess': {
      if (name === 'flowChartPredefinedProcess') return [polyPath([[0, 0], [w, 0], [w, h], [0, h]]), polyPath([[w / 8, 0], [w / 8, h]], false), polyPath([[w * 7 / 8, 0], [w * 7 / 8, h]], false)];
      const o = (ss * A('adj', 25000)) / 100000;
      return [polyPath([[o, 0], [w - o, 0], [w - o, o], [w, o], [w, h - o], [w - o, h - o], [w - o, h], [o, h], [o, h - o], [0, h - o], [0, o], [o, o]])];
    }
    case 'star4': return [polyPath(starPts(4, w, h, A('adj', 12500) / 50000))];
    case 'star5': return [polyPath(starPts(5, w, h, A('adj', 19098) / 50000))];
    case 'star6': return [polyPath(starPts(6, w, h, A('adj', 28868) / 50000))];
    case 'star8': return [polyPath(starPts(8, w, h, A('adj', 38250) / 50000))];
    case 'heart': return [full([
      { t: 'M', x: w / 2, y: h / 4 },
      { t: 'C', x1: w * 0.5, y1: -h / 12, x2: -w * 0.1, y2: 0, x: 0, y: h * 0.3 },
      { t: 'C', x1: w * 0.05, y1: h * 0.6, x2: w * 0.4, y2: h * 0.8, x: w / 2, y: h },
      { t: 'C', x1: w * 0.6, y1: h * 0.8, x2: w * 0.95, y2: h * 0.6, x: w, y: h * 0.3 },
      { t: 'C', x1: w * 1.1, y1: 0, x2: w * 0.5, y2: -h / 12, x: w / 2, y: h / 4 }, { t: 'Z' },
    ])];
    case 'flowChartDocument': return [full([
      { t: 'M', x: 0, y: 0 }, { t: 'L', x: w, y: 0 }, { t: 'L', x: w, y: h * 0.83 },
      { t: 'C', x1: w * 0.75, y1: h * 0.7, x2: w * 0.5, y2: h * 1.08, x: w * 0.25, y: h * 0.97 },
      { t: 'C', x1: w * 0.12, y1: h * 0.92, x2: w * 0.05, y2: h * 0.88, x: 0, y: h * 0.9 }, { t: 'Z' },
    ])];
    case 'wedgeRectCallout': case 'wedgeRoundRectCallout': case 'wedgeEllipseCallout': {
      const tx = w / 2 + (w * A('adj1', -20833)) / 100000, ty = h / 2 + (h * A('adj2', 62500)) / 100000;
      const body = name === 'wedgeEllipseCallout' ? ellipseSegs(w / 2, h / 2, w / 2, h / 2)
        : name === 'wedgeRoundRectCallout' ? roundRectSegs(w, h, [ss / 6, ss / 6, ss / 6, ss / 6]) : polyPath([[0, 0], [w, 0], [w, h], [0, h]]).segs;
      // ฐานหางอยู่ด้านที่ใกล้ปลายหาง
      const bx = Math.max(w * 0.2, Math.min(w * 0.8, tx)), base = ty > h ? h : ty < 0 ? 0 : null;
      const tail = base !== null ? polyPath([[bx - w * 0.08, base === h ? h * 0.98 : h * 0.02], [tx, ty], [bx + w * 0.08, base === h ? h * 0.98 : h * 0.02]])
        : polyPath([[tx < 0 ? w * 0.02 : w * 0.98, h / 2 - h * 0.1], [tx, ty], [tx < 0 ? w * 0.02 : w * 0.98, h / 2 + h * 0.1]]);
      return [{ segs: body, fill: true, stroke: true }, tail];
    }
    case 'line': case 'straightConnector1': return [{ segs: [{ t: 'M', x: 0, y: 0 }, { t: 'L', x: w, y: h }], fill: false, stroke: true }];
    case 'bentConnector2': return [{ ...polyPath([[0, 0], [w, 0], [w, h]], false), fill: false }];
    case 'bentConnector3': { const x1 = (w * A('adj1', 50000)) / 100000; return [{ ...polyPath([[0, 0], [x1, 0], [x1, h], [w, h]], false), fill: false }]; }
    case 'bentConnector4': { const x1 = (w * A('adj1', 50000)) / 100000, y2 = (h * A('adj2', 50000)) / 100000; return [{ ...polyPath([[0, 0], [x1, 0], [x1, y2], [w, y2], [w, h]], false), fill: false }]; }
    case 'curvedConnector2': return [{ segs: [{ t: 'M', x: 0, y: 0 }, { t: 'C', x1: w / 2, y1: 0, x2: w, y2: h / 2, x: w, y: h }], fill: false, stroke: true }];
    case 'curvedConnector3': case 'curvedConnector4': case 'curvedConnector5':
      return [{ segs: [{ t: 'M', x: 0, y: 0 }, { t: 'C', x1: w / 2, y1: 0, x2: w / 2, y2: h, x: w, y: h }], fill: false, stroke: true }];
    case 'arc': {
      const a1 = A('adj1', 16200000) / 60000, a2 = A('adj2', 0) / 60000;
      let sw = a2 - a1; if (sw <= 0) sw += 360;
      const r0 = (a1 * Math.PI) / 180;
      return [{ segs: [{ t: 'M', x: w / 2 + (w / 2) * Math.cos(r0), y: h / 2 + (h / 2) * Math.sin(r0) }, ...arcSegs(w / 2, h / 2, w / 2, h / 2, a1, sw)], fill: false, stroke: true }];
    }
    case 'leftBracket': return [{ ...polyPath([[w, 0], [0, 0], [0, h], [w, h]], false), fill: false }];
    case 'rightBracket': return [{ ...polyPath([[0, 0], [w, 0], [w, h], [0, h]], false), fill: false }];
    case 'bracketPair': return [{ ...polyPath([[w * 0.15, 0], [0, 0], [0, h], [w * 0.15, h]], false), fill: false }, { ...polyPath([[w * 0.85, 0], [w, 0], [w, h], [w * 0.85, h]], false), fill: false }];
    case 'can': case 'flowChartMagneticDisk': {
      const ry = Math.min(h / 2, (ss * A('adj', 25000)) / 200000);
      return [full([{ t: 'M', x: 0, y: ry }, ...arcSegs(w / 2, ry, w / 2, ry, 180, 180), { t: 'L', x: w, y: h - ry }, ...arcSegs(w / 2, h - ry, w / 2, ry, 0, 180), { t: 'Z' }]),
        { segs: [{ t: 'M', x: 0, y: ry }, ...arcSegs(w / 2, ry, w / 2, ry, 180, -180)], fill: false, stroke: true }];
    }
    default: return [polyPath([[0, 0], [w, 0], [w, h], [0, h]])];
  }
}

/** สูตรตัวแปร (gdLst) สำหรับรูปร่างอิสระ */
function evalGuides(gds: XNode[], w: number, h: number, av: Record<string, number>): Record<string, number> {
  const v: Record<string, number> = {
    w, h, l: 0, t: 0, r: w, b: h, hc: w / 2, vc: h / 2, ss: Math.min(w, h), ls: Math.max(w, h),
    cd2: 10800000, cd4: 5400000, cd8: 2700000, '3cd4': 16200000, '3cd8': 8100000, '5cd8': 13500000, '7cd8': 18900000, ...av,
  };
  for (const d of [2, 3, 4, 5, 6, 8, 10, 12, 16, 32]) { v[`wd${d}`] = w / d; v[`hd${d}`] = h / d; v[`ssd${d}`] = v.ss / d; }
  const g = (s: string) => (s in v ? v[s] : num(s));
  const ang = (x: number) => (x / 60000) * (Math.PI / 180);
  for (const gd of gds) {
    const f = (gd.a.fmla ?? '').trim().split(/\s+/);
    const [op, x, y, z] = [f[0], g(f[1] ?? '0'), g(f[2] ?? '0'), g(f[3] ?? '0')];
    let r = 0;
    switch (op) {
      case 'val': r = x; break;
      case '*/': r = z ? (x * y) / z : 0; break;
      case '+-': r = x + y - z; break;
      case '+/': r = z ? (x + y) / z : 0; break;
      case '?:': r = x > 0 ? y : z; break;
      case 'abs': r = Math.abs(x); break;
      case 'at2': r = (Math.atan2(y, x) * 180 / Math.PI) * 60000; break;
      case 'cat2': r = x * Math.cos(Math.atan2(z, y)); break;
      case 'sat2': r = x * Math.sin(Math.atan2(z, y)); break;
      case 'cos': r = x * Math.cos(ang(y)); break;
      case 'sin': r = x * Math.sin(ang(y)); break;
      case 'tan': r = x * Math.tan(ang(y)); break;
      case 'max': r = Math.max(x, y); break;
      case 'min': r = Math.min(x, y); break;
      case 'mod': r = Math.sqrt(x * x + y * y + z * z); break;
      case 'pin': r = y < x ? x : y > z ? z : y; break;
      case 'sqrt': r = Math.sqrt(Math.max(0, x)); break;
      default: r = 0;
    }
    v[gd.a.name] = r;
  }
  return v;
}
function adjValues(geom: XNode | undefined): Record<string, number> {
  const av: Record<string, number> = {};
  for (const gd of kids(kid(geom, 'a:avLst'), 'a:gd')) { const m = /val\s+(-?[\d.]+)/.exec(gd.a.fmla ?? ''); if (m) av[gd.a.name] = parseFloat(m[1]); }
  return av;
}
function customPath(geom: XNode, w: number, h: number): SubPath[] {
  const gv = evalGuides(kids(kid(geom, 'a:gdLst'), 'a:gd'), w, h, adjValues(geom));
  const out: SubPath[] = [];
  for (const p of kids(kid(geom, 'a:pathLst'), 'a:path')) {
    const pw = num(p.a.w, 0) || w, ph = num(p.a.h, 0) || h;
    const sx = pw ? w / pw : 1, sy = ph ? h / ph : 1;
    const pv = (pw === w && ph === h) ? gv : evalGuides(kids(kid(geom, 'a:gdLst'), 'a:gd'), pw, ph, adjValues(geom));
    const G = (s: string | undefined) => (s === undefined ? 0 : s in pv ? pv[s] : num(s));
    const pt = (n: XNode | undefined): [number, number] => [G(n?.a.x) * sx, G(n?.a.y) * sy];
    const segs: Seg[] = [];
    let cur: [number, number] = [0, 0], start: [number, number] = [0, 0];
    for (const c of p.c) {
      if (c.n === 'a:moveTo') { cur = pt(kid(c, 'a:pt')); start = cur; segs.push({ t: 'M', x: cur[0], y: cur[1] }); }
      else if (c.n === 'a:lnTo') { cur = pt(kid(c, 'a:pt')); segs.push({ t: 'L', x: cur[0], y: cur[1] }); }
      else if (c.n === 'a:cubicBezTo') {
        const [a, b, d] = kids(c, 'a:pt').map(pt);
        if (a && b && d) { segs.push({ t: 'C', x1: a[0], y1: a[1], x2: b[0], y2: b[1], x: d[0], y: d[1] }); cur = d; }
      } else if (c.n === 'a:quadBezTo') {
        const [a, d] = kids(c, 'a:pt').map(pt);
        if (a && d) {
          segs.push({ t: 'C', x1: cur[0] + (2 / 3) * (a[0] - cur[0]), y1: cur[1] + (2 / 3) * (a[1] - cur[1]), x2: d[0] + (2 / 3) * (a[0] - d[0]), y2: d[1] + (2 / 3) * (a[1] - d[1]), x: d[0], y: d[1] });
          cur = d;
        }
      } else if (c.n === 'a:arcTo') {
        const wR = G(c.a.wR) * sx, hR = G(c.a.hR) * sy, st = G(c.a.stAng) / 60000, sw = G(c.a.swAng) / 60000;
        // มุมที่มองเห็น → มุมพารามิเตอร์ของวงรี
        const par = (deg: number) => { const r = (deg * Math.PI) / 180; return (Math.atan2(wR * Math.sin(r), hR * Math.cos(r)) * 180) / Math.PI; };
        const p0 = par(st);
        let p1 = par(st + sw);
        if (sw > 0 && p1 < p0) p1 += 360; else if (sw < 0 && p1 > p0) p1 -= 360;
        if (Math.abs(sw) >= 360) p1 = p0 + Math.sign(sw) * 360;
        const cx = cur[0] - wR * Math.cos((p0 * Math.PI) / 180), cy = cur[1] - hR * Math.sin((p0 * Math.PI) / 180);
        const arc = arcSegs(cx, cy, wR, hR, p0, p1 - p0);
        segs.push(...arc);
        const last = arc[arc.length - 1];
        if (last && last.t === 'C') cur = [last.x, last.y];
      } else if (c.n === 'a:close') { segs.push({ t: 'Z' }); cur = start; }
    }
    out.push({ segs, fill: p.a.fill !== 'none', stroke: p.a.stroke !== '0' && p.a.stroke !== 'false' });
  }
  return out;
}
/** พื้นที่ข้อความในรูปร่าง [ซ้าย, บน, ขวา, ล่าง] (ตามนิยามรูปร่างของ Office โดยประมาณ) */
function textRectOf(spPr: XNode | undefined, w: number, h: number): [number, number, number, number] {
  const cg = kid(spPr, 'a:custGeom');
  if (cg) {
    const r = kid(cg, 'a:rect');
    if (!r) return [0, 0, w, h];
    const gv = evalGuides(kids(kid(cg, 'a:gdLst'), 'a:gd'), w, h, adjValues(cg));
    const G = (s: string | undefined, d: number) => (s === undefined ? d : s in gv ? gv[s] : num(s, d));
    return [G(r.a.l, 0), G(r.a.t, 0), G(r.a.r, w), G(r.a.b, h)];
  }
  const pg = kid(spPr, 'a:prstGeom');
  const av = adjValues(pg);
  const ss = Math.min(w, h);
  const A = (k: string, d: number) => av[k] ?? d;
  switch (pg?.a.prst) {
    case 'ellipse': case 'flowChartConnector': case 'circle': case 'cloud': case 'cloudCallout': case 'smileyFace':
      return [w * 0.1464, h * 0.1464, w * 0.8536, h * 0.8536];
    case 'roundRect': case 'flowChartAlternateProcess': { const i = ((ss * A('adj', 16667)) / 100000) * 0.29289; return [i, i, w - i, h - i]; }
    case 'triangle': { const x = (w * A('adj', 50000)) / 100000; return [x / 2, h / 2, (x + w) / 2, h]; }
    case 'rtTriangle': return [w / 12, h * 7 / 12, w * 7 / 12, h * 11 / 12];
    case 'diamond': case 'flowChartDecision': return [w / 4, h / 4, w * 3 / 4, h * 3 / 4];
    case 'parallelogram': { const o = (ss * A('adj', 25000)) / 100000; return [o * 0.5 + w * 0.08, h * 0.08, w - o * 0.5 - w * 0.08, h * 0.92]; }
    case 'trapezoid': { const o = (ss * A('adj', 25000)) / 100000; return [o * 0.67, o * 0.67 * h / w, w - o * 0.67, h]; }
    case 'hexagon': { const o = (ss * A('adj', 25000)) / 100000; return [o * 0.5 + w * 0.04, h * 0.08, w - o * 0.5 - w * 0.04, h * 0.92]; }
    case 'octagon': { const o = (ss * A('adj', 29289)) / 100000; return [o / 2, o / 2, w - o / 2, h - o / 2]; }
    case 'pentagon': return [w * 0.191, h * 0.3804, w * 0.809, h];
    case 'homePlate': { const o = (ss * A('adj', 50000)) / 100000; return [0, 0, w - o / 2, h]; }
    case 'chevron': { const o = (ss * A('adj', 50000)) / 100000; return [o, 0, w - o, h]; }
    case 'rightArrow': { const th = (h * A('adj1', 50000)) / 100000, hl = (ss * A('adj2', 50000)) / 100000, y1 = (h - th) / 2; return [0, y1, w - (hl * th) / h, y1 + th]; }
    case 'leftArrow': { const th = (h * A('adj1', 50000)) / 100000, hl = (ss * A('adj2', 50000)) / 100000, y1 = (h - th) / 2; return [(hl * th) / h, y1, w, y1 + th]; }
    case 'star5': return [w * 0.31, h * 0.38, w * 0.69, h * 0.73];
    case 'star4': return [w * 0.33, h * 0.33, w * 0.67, h * 0.67];
    case 'plus': { const o = (ss * A('adj', 25000)) / 100000; return [0, o, w, h - o]; }
    case 'flowChartTerminator': return [w * 0.1, h * 0.15, w * 0.9, h * 0.85];
    case 'can': { const ry = Math.min(h / 2, (ss * A('adj', 25000)) / 200000); return [0, ry * 2, w, h]; }
    case 'heart': return [w * 0.15, h * 0.2, w * 0.85, h * 0.7];
    default: return [0, 0, w, h];
  }
}
function geometryOf(spPr: XNode | undefined, w: number, h: number): SubPath[] {
  const cg = kid(spPr, 'a:custGeom');
  if (cg) return customPath(cg, w, h);
  const pg = kid(spPr, 'a:prstGeom');
  return presetPath(pg?.a.prst ?? 'rect', w, h, adjValues(pg));
}

// ============================================================================
// บริบทการวาด
// ============================================================================
interface Part { path: string; rels: Map<string, Rel>; root: XNode; cc: ColorCtx }
interface PhRef { type: string; idx?: string }
interface PhEntry { ph: PhRef; node: XNode }
interface Ctx {
  doc: PDFDocument; zip: JSZip; fonts: FontBook; theme: Theme; pageH: number; slideNo: number;
  images: Map<string, PDFImage | null>; opts: PptxRenderOptions; defaultTextStyle?: XNode;
  master?: { part: Part; phs: PhEntry[]; txStyles?: XNode };
  layout?: { part: Part; phs: PhEntry[] };
  tableStyles: Map<string, XNode>;
}

const phOf = (n: XNode): PhRef | null => {
  const nv = n.c.find(c => /^p:nv.*Pr$/.test(c.n));
  const ph = kid(kid(nv, 'p:nvPr'), 'p:ph');
  return ph ? { type: ph.a.type ?? 'obj', idx: ph.a.idx } : null;
};
const normType = (t: string) => (t === 'ctrTitle' || t === 'title' ? 'title' : /^(subTitle|body|obj|pic|tbl|chart|clipArt|dgm|media)$/.test(t) ? 'body' : t);
function findPh(list: PhEntry[] | undefined, ph: PhRef, byIdx: boolean): XNode | undefined {
  if (!list) return undefined;
  if (byIdx && ph.idx !== undefined) { const m = list.find(e => e.ph.idx === ph.idx); if (m) return m.node; }
  return list.find(e => e.ph.type === ph.type)?.node ?? list.find(e => normType(e.ph.type) === normType(ph.type))?.node;
}
function collectPhs(root: XNode): PhEntry[] {
  const tree = desc(root, 'p:spTree')[0];
  const out: PhEntry[] = [];
  const walk = (x: XNode) => { for (const c of x.c) { const ph = /^p:(sp|pic|graphicFrame)$/.test(c.n) ? phOf(c) : null; if (ph) out.push({ ph, node: c }); else if (c.n === 'p:grpSp') walk(c); } };
  if (tree) walk(tree);
  return out;
}

// ============================================================================
// เติมสี / เส้น
// ============================================================================
type Fill =
  | { k: 'none' }
  | { k: 'solid'; p: Paint }
  | { k: 'grad'; stops: { pos: number; p: Paint }[]; ang: number; radial: boolean; ftr: [number, number, number, number] }
  | { k: 'blip'; n: XNode; part: Part }
  | { k: 'grp' };
const FILL_TAGS = /^a:(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/;
const fillEl = (n: XNode | undefined) => n?.c.find(c => FILL_TAGS.test(c.n));
function fillOf(el: XNode | undefined, cc: ColorCtx, part: Part): Fill | undefined {
  if (!el) return undefined;
  switch (el.n) {
    case 'a:noFill': return { k: 'none' };
    case 'a:solidFill': { const p = colorIn(el, cc); return p ? { k: 'solid', p } : { k: 'none' }; }
    case 'a:gradFill': {
      const stops = kids(kid(el, 'a:gsLst'), 'a:gs').map(g => ({ pos: num(g.a.pos) / 100000, p: colorIn(g, cc) ?? { c: [0, 0, 0] as RGB, a: 1 } })).sort((a, b) => a.pos - b.pos);
      if (!stops.length) return { k: 'none' };
      const path = kid(el, 'a:path'), ftr = kid(path, 'a:fillToRect');
      return {
        k: 'grad', stops, ang: num(kid(el, 'a:lin')?.a.ang, 5400000) / 60000 * (kid(el, 'a:lin') ? 1 : 0), radial: !!path,
        ftr: [num(ftr?.a.l, 50000) / 100000, num(ftr?.a.t, 50000) / 100000, num(ftr?.a.r, 50000) / 100000, num(ftr?.a.b, 50000) / 100000],
      };
    }
    case 'a:blipFill': return { k: 'blip', n: el, part };
    case 'a:pattFill': {
      const fg = colorIn(kid(el, 'a:fgClr'), cc), bg = colorIn(kid(el, 'a:bgClr'), cc);
      if (!fg && !bg) return { k: 'none' };
      if (!fg || !bg) return { k: 'solid', p: (fg ?? bg)! };
      return { k: 'solid', p: { c: fg.c.map((v, i) => v * 0.35 + bg.c[i] * 0.65) as RGB, a: bg.a } };
    }
    case 'a:grpFill': return { k: 'grp' };
  }
  return undefined;
}
/** เติมจากสไตล์ธีม (fillRef / bgRef idx) */
function themeFill(ref: XNode | undefined, ctx: Ctx, cc: ColorCtx, part: Part): Fill | undefined {
  if (!ref) return undefined;
  const idx = num(ref.a.idx);
  if (!idx) return { k: 'none' };
  const el = idx >= 1001 ? ctx.theme.bgFills[idx - 1001] : ctx.theme.fills[idx - 1];
  return fillOf(el, { ...cc, ph: colorIn(ref, cc) }, part);
}

interface LineEnd { type: string; w: number; len: number }
interface Line { p: Paint; w: number; dash?: number[]; cap: LineCapStyle; head?: LineEnd; tail?: LineEnd }
function lineOf(lns: { n: XNode; cc: ColorCtx }[]): Line | null {
  let p: Paint | null | undefined, w: number | undefined, dash: number[] | undefined, cap = LineCapStyle.Butt;
  let head: LineEnd | undefined, tail: LineEnd | undefined;
  const sz = (v: string | undefined) => (v === 'sm' ? 2 : v === 'lg' ? 5 : 3);
  for (const { n, cc } of lns) {
    if (n.a.w !== undefined) w = num(n.a.w) / EMU;
    if (n.a.cap) cap = n.a.cap === 'rnd' ? LineCapStyle.Round : n.a.cap === 'sq' ? LineCapStyle.Projecting : LineCapStyle.Butt;
    const f = fillEl(n);
    if (f?.n === 'a:noFill') p = null;
    else if (f?.n === 'a:solidFill') p = colorIn(f, cc) ?? p;
    else if (f?.n === 'a:gradFill') p = colorIn(kid(kid(f, 'a:gsLst'), 'a:gs'), cc) ?? p;
    const pd = kid(n, 'a:prstDash')?.a.val;
    if (pd) {
      dash = ({
        solid: undefined, dot: [1, 1], sysDot: [1, 1], dash: [4, 3], sysDash: [3, 1], lgDash: [8, 3], dashDot: [4, 3, 1, 3],
        sysDashDot: [3, 1, 1, 1], lgDashDot: [8, 3, 1, 3], lgDashDotDot: [8, 3, 1, 3, 1, 3], sysDashDotDot: [3, 1, 1, 1, 1, 1],
      } as Record<string, number[] | undefined>)[pd];
    }
    const cd = kid(n, 'a:custDash');
    if (cd) dash = kids(cd, 'a:ds').flatMap(d => [num(d.a.d) / 100000, num(d.a.sp) / 100000]);
    const he = kid(n, 'a:headEnd'), te = kid(n, 'a:tailEnd');
    if (he) head = he.a.type && he.a.type !== 'none' ? { type: he.a.type, w: sz(he.a.w), len: sz(he.a.len) } : undefined;
    if (te) tail = te.a.type && te.a.type !== 'none' ? { type: te.a.type, w: sz(te.a.w), len: sz(te.a.len) } : undefined;
  }
  if (!p) return null;
  const lw = w ?? 0.75;
  return { p, w: lw, dash: dash?.map(d => Math.max(0.5, d * lw)), cap, head, tail };
}

// ============================================================================
// การวาดพื้นฐาน (พิกัดหน้า y ลง หน่วย pt)
// ============================================================================
const f3 = (v: number) => (Math.round(v * 1000) / 1000).toString();
function svgD(subs: SubPath[], m: M, which: 'fill' | 'stroke'): string {
  let d = '';
  for (const sp of subs) {
    if (which === 'fill' ? !sp.fill : !sp.stroke) continue;
    for (const s of sp.segs) {
      if (s.t === 'Z') { d += 'Z'; continue; }
      if (s.t === 'C') {
        const [a, b] = ap(m, s.x1, s.y1), [c, e] = ap(m, s.x2, s.y2), [x, y] = ap(m, s.x, s.y);
        d += `C${f3(a)} ${f3(b)} ${f3(c)} ${f3(e)} ${f3(x)} ${f3(y)}`;
      } else { const [x, y] = ap(m, s.x, s.y); d += `${s.t}${f3(x)} ${f3(y)}`; }
    }
  }
  return d;
}
function clipOps(subs: SubPath[], m: M, H: number): PDFOperator[] {
  const ops: PDFOperator[] = [];
  for (const sp of subs) {
    if (!sp.fill) continue;
    for (const s of sp.segs) {
      if (s.t === 'Z') { ops.push(closePath()); continue; }
      if (s.t === 'C') {
        const [a, b] = ap(m, s.x1, s.y1), [c, e] = ap(m, s.x2, s.y2), [x, y] = ap(m, s.x, s.y);
        ops.push(appendBezierCurve(a, H - b, c, H - e, x, H - y));
      } else { const [x, y] = ap(m, s.x, s.y); ops.push(s.t === 'M' ? moveTo(x, H - y) : lineTo(x, H - y)); }
    }
  }
  return ops;
}
const gradAt = (stops: { pos: number; p: Paint }[], f: number): Paint => {
  if (f <= stops[0].pos) return stops[0].p;
  for (let i = 1; i < stops.length; i++) {
    if (f <= stops[i].pos) {
      const a = stops[i - 1], b = stops[i], t = (f - a.pos) / Math.max(1e-6, b.pos - a.pos);
      return { c: a.p.c.map((v, k) => v + (b.p.c[k] - v) * t) as RGB, a: a.p.a + (b.p.a - a.p.a) * t };
    }
  }
  return stops[stops.length - 1].p;
};

/** สร้าง shading (เส้นตรง ShadingType 2 / วงกลม ShadingType 3) ใส่ทรัพยากรของหน้า แล้วคืนชื่อ */
let shadingSeq = 0;
function shadingName(ctx: Ctx, page: PDFPage, stops: { pos: number; p: Paint }[], coords: number[], radial: boolean): PDFName {
  const c = ctx.doc.context;
  const st = [...stops];
  if (st[0].pos > 0) st.unshift({ pos: 0, p: st[0].p });
  if (st[st.length - 1].pos < 1) st.push({ pos: 1, p: st[st.length - 1].p });
  const fn = (a: Paint, b: Paint) => c.obj({ FunctionType: 2, Domain: [0, 1], C0: [...a.c], C1: [...b.c], N: 1 });
  let func;
  if (st.length === 2) func = fn(st[0].p, st[1].p);
  else {
    const parts = st.slice(1).map((s, i) => fn(st[i].p, s.p));
    func = c.obj({
      FunctionType: 3, Domain: [0, 1], Functions: parts,
      Bounds: st.slice(1, -1).map(s => s.pos), Encode: parts.flatMap(() => [0, 1]),
    });
  }
  const ref = c.register(c.obj({ ShadingType: radial ? 3 : 2, ColorSpace: 'DeviceRGB', Coords: coords, Function: func, Extend: [true, true] }));
  const { Resources } = page.node.normalizedEntries();
  let dict = Resources.lookupMaybe(PDFName.of('Shading'), PDFDict);
  if (!dict) { dict = c.obj({}); Resources.set(PDFName.of('Shading'), dict); }
  const name = PDFName.of(`QsSh${++shadingSeq}`);
  dict.set(name, ref);
  return name;
}

async function imageOf(ctx: Ctx, part: Part, rId: string | undefined): Promise<PDFImage | null> {
  const rel = rId ? part.rels.get(rId) : undefined;
  if (!rel || rel.external) return null;
  if (ctx.images.has(rel.target)) return ctx.images.get(rel.target)!;
  let img: PDFImage | null = null;
  try {
    const b = await ctx.zip.file(rel.target)?.async('uint8array');
    if (b) {
      if (b[0] === 0x89 && b[1] === 0x50) img = await ctx.doc.embedPng(b);
      else if (b[0] === 0xff && b[1] === 0xd8) img = await ctx.doc.embedJpg(b);
      else if (ctx.opts.convertImage) {
        const ext = rel.target.split('.').pop()?.toLowerCase() ?? '';
        const mime = ({ svg: 'image/svg+xml', gif: 'image/gif', bmp: 'image/bmp', tif: 'image/tiff', tiff: 'image/tiff', webp: 'image/webp', emf: 'image/emf', wmf: 'image/wmf' } as Record<string, string>)[ext] ?? 'application/octet-stream';
        const png = await ctx.opts.convertImage(b, mime);
        if (png) img = await ctx.doc.embedPng(png);
      }
    }
  } catch { img = null; }
  ctx.images.set(rel.target, img);
  return img;
}

/** วาดรูปลงสี่เหลี่ยม (ix,iy,iw,ih) ในพิกัดภายในรูปร่าง */
function drawImageLocal(ctx: Ctx, page: PDFPage, img: PDFImage, m: M, ix: number, iy: number, iw: number, ih: number, opacity: number) {
  const full = mul(mul([1, 0, 0, -1, 0, ctx.pageH], m), [iw, 0, 0, -ih, ix, iy + ih]);
  page.pushOperators(pushGraphicsState(), concatTransformationMatrix(...full));
  page.drawImage(img, { x: 0, y: 0, width: 1, height: 1, opacity });
  page.pushOperators(popGraphicsState());
}

async function paintFill(ctx: Ctx, page: PDFPage, subs: SubPath[], m: M, w: number, h: number, fill: Fill | undefined) {
  if (!fill || fill.k === 'none' || fill.k === 'grp') return;
  const H = ctx.pageH;
  if (fill.k === 'solid') {
    const d = svgD(subs, m, 'fill');
    if (d && fill.p.a > 0) page.drawSvgPath(d, { x: 0, y: H, color: toRgb(fill.p), opacity: fill.p.a, borderWidth: 0 });
    return;
  }
  const cops = clipOps(subs, m, H);
  if (!cops.length) return;
  if (fill.k === 'grad') {
    page.pushOperators(pushGraphicsState(), ...cops, clip(), endPath());
    if (fill.stops.every(s => s.p.a >= 0.999)) {
      // ไล่สีทึบ: ใช้ shading ของ PDF (เนียน ไม่มีรอยต่อ) ในพิกัดภายในรูปร่าง
      page.pushOperators(concatTransformationMatrix(...mul([1, 0, 0, -1, 0, H], m)));
      let coords: number[];
      if (fill.radial) {
        const cx = w * fill.ftr[0], cy = h * fill.ftr[1];
        const rx = Math.max(cx, w - cx) * Math.SQRT2 || 1, ry = Math.max(cy, h - cy) * Math.SQRT2 || 1;
        page.pushOperators(concatTransformationMatrix(rx, 0, 0, ry, cx, cy));
        coords = [0, 0, 0, 0, 0, 1];
      } else {
        const a = (fill.ang * Math.PI) / 180, co = Math.cos(a), si = Math.sin(a);
        const ts = [[0, 0], [w, 0], [w, h], [0, h]].map(([x, y]) => x * co + y * si);
        const t0 = Math.min(...ts), t1 = Math.max(...ts);
        coords = [t0 * co, t0 * si, t1 * co, t1 * si];
      }
      const name = shadingName(ctx, page, fill.stops, coords, fill.radial);
      page.pushOperators(PDFOperator.of(PDFOperatorNames.ShadingFill, [name]));
      page.pushOperators(popGraphicsState());
      return;
    }
    if (fill.radial) {
      const cx = w * fill.ftr[0], cy = h * fill.ftr[1];
      const rx = Math.max(cx, w - cx) * Math.SQRT2, ry = Math.max(cy, h - cy) * Math.SQRT2;
      const outer = gradAt(fill.stops, 1);
      const box = svgD([polyPath([[0, 0], [w, 0], [w, h], [0, h]])], m, 'fill');
      page.drawSvgPath(box, { x: 0, y: H, color: toRgb(outer), opacity: outer.a, borderWidth: 0 });
      const N = 40;
      for (let k = N - 1; k >= 1; k--) {
        const p = gradAt(fill.stops, k / N);
        page.drawSvgPath(svgD([{ segs: ellipseSegs(cx, cy, (rx * k) / N, (ry * k) / N), fill: true, stroke: false }], m, 'fill'), { x: 0, y: H, color: toRgb(p), opacity: p.a, borderWidth: 0 });
      }
    } else {
      const a = (fill.ang * Math.PI) / 180, co = Math.cos(a), si = Math.sin(a);
      const cs = [[0, 0], [w, 0], [w, h], [0, h]];
      const ts = cs.map(([x, y]) => x * co + y * si), ns = cs.map(([x, y]) => -x * si + y * co);
      const t0 = Math.min(...ts), t1 = Math.max(...ts), n0 = Math.min(...ns), n1 = Math.max(...ns);
      const N = 48, step = (t1 - t0) / N;
      for (let i = 0; i < N; i++) {
        const ta = t0 + i * step, tb = ta + step * 1.08;
        const p = gradAt(fill.stops, (i + 0.5) / N);
        const pt = (t: number, n: number) => [t * co - n * si, t * si + n * co];
        page.drawSvgPath(svgD([polyPath([pt(ta, n0), pt(tb, n0), pt(tb, n1), pt(ta, n1)])], m, 'fill'), { x: 0, y: H, color: toRgb(p), opacity: p.a, borderWidth: 0 });
      }
    }
    page.pushOperators(popGraphicsState());
    return;
  }
  // รูปภาพ
  const blip = kid(fill.n, 'a:blip');
  const img = await imageOf(ctx, fill.part, blip?.a['r:embed']);
  if (!img) return;
  const amf = kid(blip, 'a:alphaModFix');
  const opacity = amf ? num(amf.a.amt, 100000) / 100000 : 1;
  const src = kid(fill.n, 'a:srcRect');
  const sl = num(src?.a.l) / 100000, st = num(src?.a.t) / 100000, sr = num(src?.a.r) / 100000, sb = num(src?.a.b) / 100000;
  const fr = kid(kid(fill.n, 'a:stretch'), 'a:fillRect');
  const fl = num(fr?.a.l) / 100000, ft = num(fr?.a.t) / 100000, frr = num(fr?.a.r) / 100000, fb = num(fr?.a.b) / 100000;
  const fx = w * fl, fy = h * ft, fw = w * (1 - fl - frr), fh = h * (1 - ft - fb);
  const iw = fw / Math.max(1e-6, 1 - sl - sr), ih = fh / Math.max(1e-6, 1 - st - sb);
  page.pushOperators(pushGraphicsState(), ...cops, clip(), endPath());
  if (kid(fill.n, 'a:tile') && !kid(fill.n, 'a:stretch')) {
    // ปูกระเบื้อง: ขนาดจริงของรูป (96 dpi) × สเกล
    const tile = kid(fill.n, 'a:tile')!;
    const sx = num(tile.a.sx, 100000) / 100000, sy = num(tile.a.sy, 100000) / 100000;
    const scl = Math.hypot(m[0], m[1]) || 1;
    const tw = (img.width * 0.75 * sx) / scl, th = (img.height * 0.75 * sy) / scl;
    if (tw > 0 && th > 0 && (w / tw) * (h / th) < 2500) {
      for (let y = num(tile.a.ty) / EMU; y < h; y += th) for (let x = num(tile.a.tx) / EMU; x < w; x += tw) drawImageLocal(ctx, page, img, m, x, y, tw, th, opacity);
    } else drawImageLocal(ctx, page, img, m, 0, 0, w, h, opacity);
  } else drawImageLocal(ctx, page, img, m, fx - sl * iw, fy - st * ih, iw, ih, opacity);
  page.pushOperators(popGraphicsState());
}

function strokeShape(ctx: Ctx, page: PDFPage, subs: SubPath[], m: M, line: Line | null) {
  if (!line || line.p.a <= 0) return;
  const d = svgD(subs, m, 'stroke');
  if (!d) return;
  const col = toRgb(line.p);
  page.drawSvgPath(d, { x: 0, y: ctx.pageH, borderColor: col, borderWidth: line.w, borderOpacity: line.p.a, borderDashArray: line.dash, borderLineCap: line.cap });
  // หัว/ท้ายลูกศร (บนเส้นทางเปิดเส้นแรก)
  const sp = subs.find(s => s.stroke && !s.segs.some(x => x.t === 'Z')) ?? (line.head || line.tail ? subs.find(s => s.stroke) : undefined);
  if (!sp || (!line.head && !line.tail)) return;
  const pts: [number, number][] = [];
  for (const s of sp.segs) {
    if (s.t === 'Z') continue;
    if (s.t === 'C') { pts.push(ap(m, s.x1, s.y1), ap(m, s.x2, s.y2), ap(m, s.x, s.y)); } else pts.push(ap(m, s.x, s.y));
  }
  const end = (tip: [number, number], from: [number, number] | undefined, e: LineEnd) => {
    if (!from) return;
    let dx = tip[0] - from[0], dy = tip[1] - from[1];
    const L = Math.hypot(dx, dy); if (L < 1e-6) return;
    dx /= L; dy /= L;
    const lw = Math.max(line.w, 0.75), len = lw * e.len, hw = (lw * e.w) / 2;
    const bx = tip[0] - dx * len, by = tip[1] - dy * len, nx = -dy, ny = dx;
    const o = { x: 0, y: ctx.pageH, color: col, opacity: line.p.a, borderWidth: 0 };
    if (e.type === 'oval') { page.drawSvgPath(svgD([{ segs: ellipseSegs(tip[0] - dx * len / 2, tip[1] - dy * len / 2, hw, hw), fill: true, stroke: false }], I, 'fill'), o); return; }
    if (e.type === 'diamond') { page.drawSvgPath(svgD([polyPath([tip, [bx + dx * len / 2 + nx * hw, by + dy * len / 2 + ny * hw], [bx, by], [bx + dx * len / 2 - nx * hw, by + dy * len / 2 - ny * hw]])], I, 'fill'), o); return; }
    if (e.type === 'arrow') {
      page.drawSvgPath(svgD([{ ...polyPath([[bx + nx * hw, by + ny * hw], tip, [bx - nx * hw, by - ny * hw]], false), fill: false }], I, 'stroke'), { x: 0, y: ctx.pageH, borderColor: col, borderWidth: line.w, borderOpacity: line.p.a });
      return;
    }
    const notch = e.type === 'stealth' ? [[bx + dx * len * 0.35, by + dy * len * 0.35]] : [];
    page.drawSvgPath(svgD([polyPath([tip, [bx + nx * hw, by + ny * hw], ...notch, [bx - nx * hw, by - ny * hw]])], I, 'fill'), o);
  };
  if (line.tail && pts.length > 1) end(pts[pts.length - 1], pts[pts.length - 2], line.tail);
  if (line.head && pts.length > 1) end(pts[0], pts[1], line.head);
}

// ============================================================================
// ข้อความ
// ============================================================================
interface RPr { sz: number; b: boolean; i: boolean; u: string; strike: boolean; color: Paint; latin?: string; ea?: string; cs?: string; sym?: string; baseline: number; cap: string; spc: number; hl?: Paint }
type Spc = { pct: number } | { pts: number };
interface Bu { kind: 'none' | 'char' | 'auto'; ch?: string; font?: string; color?: Paint; szPct?: number; szPts?: number; auto?: string; start?: number }
interface PPr { algn: string; marL: number; indent: number; lnSpc?: Spc; spcBef?: Spc; spcAft?: Spc; bu: Bu; defTab: number; tabs: { pos: number; algn: string }[]; rp: RPr }
/** ห่วงโซ่สไตล์ข้อความ: โหนดรายการสไตล์ (มี a:lvlNpPr) หรือฟังก์ชันปรับค่า — เรียงจากความสำคัญต่ำ → สูง */
type ChainItem = XNode | ((p: PPr) => void);

function applyR(r: RPr, n: XNode | undefined, cc: ColorCtx) {
  if (!n) return;
  if (n.a.sz) r.sz = num(n.a.sz) / 100;
  if (n.a.b !== undefined) r.b = isOn(n.a.b);
  if (n.a.i !== undefined) r.i = isOn(n.a.i);
  if (n.a.u !== undefined) r.u = n.a.u;
  if (n.a.strike !== undefined) r.strike = n.a.strike !== 'noStrike';
  if (n.a.baseline !== undefined) r.baseline = num(n.a.baseline) / 100000;
  if (n.a.cap !== undefined) r.cap = n.a.cap;
  if (n.a.spc !== undefined) r.spc = num(n.a.spc) / 100;
  for (const c of n.c) {
    if (c.n === 'a:solidFill') { const p = colorIn(c, cc); if (p) r.color = p; }
    else if (c.n === 'a:gradFill') { const p = colorIn(kid(kid(c, 'a:gsLst'), 'a:gs'), cc); if (p) r.color = p; }
    else if (c.n === 'a:noFill') r.color = { c: r.color.c, a: 0 };
    else if (c.n === 'a:latin') r.latin = c.a.typeface;
    else if (c.n === 'a:ea') r.ea = c.a.typeface;
    else if (c.n === 'a:cs') r.cs = c.a.typeface;
    else if (c.n === 'a:sym') r.sym = c.a.typeface;
    else if (c.n === 'a:highlight') r.hl = colorIn(c, cc);
    else if (c.n === 'a:hlinkClick' && c.a['r:id']) { r.color = { c: cc.theme.colors[cc.map.hlink ?? 'hlink'] ?? cc.theme.colors.hlink, a: 1 }; if (n.a.u === undefined) r.u = 'sng'; }
  }
}
const spcOf = (n: XNode | undefined): Spc | undefined => {
  const p = kid(n, 'a:spcPct'), t = kid(n, 'a:spcPts');
  return p ? { pct: num(p.a.val) / 100000 } : t ? { pts: num(t.a.val) / 100 } : undefined;
};
function applyP(p: PPr, n: XNode | undefined, cc: ColorCtx) {
  if (!n) return;
  if (n.a.algn) p.algn = n.a.algn;
  if (n.a.marL !== undefined) p.marL = num(n.a.marL) / EMU;
  if (n.a.indent !== undefined) p.indent = num(n.a.indent) / EMU;
  if (n.a.defTabSz !== undefined) p.defTab = num(n.a.defTabSz) / EMU;
  for (const c of n.c) {
    switch (c.n) {
      case 'a:lnSpc': p.lnSpc = spcOf(c); break;
      case 'a:spcBef': p.spcBef = spcOf(c); break;
      case 'a:spcAft': p.spcAft = spcOf(c); break;
      case 'a:buNone': p.bu = { kind: 'none' }; break;
      case 'a:buChar': p.bu = { ...p.bu, kind: 'char', ch: c.a.char }; break;
      case 'a:buAutoNum': p.bu = { ...p.bu, kind: 'auto', auto: c.a.type, start: num(c.a.startAt, 1) }; break;
      case 'a:buFont': p.bu = { ...p.bu, font: c.a.typeface }; break;
      case 'a:buFontTx': p.bu = { ...p.bu, font: undefined }; break;
      case 'a:buClr': p.bu = { ...p.bu, color: colorIn(c, cc) }; break;
      case 'a:buClrTx': p.bu = { ...p.bu, color: undefined }; break;
      case 'a:buSzPct': p.bu = { ...p.bu, szPct: num(c.a.val) / 100000, szPts: undefined }; break;
      case 'a:buSzPts': p.bu = { ...p.bu, szPts: num(c.a.val) / 100, szPct: undefined }; break;
      case 'a:buSzTx': p.bu = { ...p.bu, szPct: undefined, szPts: undefined }; break;
      case 'a:tabLst': p.tabs = kids(c, 'a:tab').map(t => ({ pos: num(t.a.pos) / EMU, algn: t.a.algn ?? 'l' })); break;
      case 'a:defRPr': applyR(p.rp, c, cc); break;
    }
  }
}
function paraProps(chain: ChainItem[], lvl: number, pPr: XNode | undefined, cc: ColorCtx): PPr {
  const p: PPr = {
    algn: 'l', marL: 0, indent: 0, bu: { kind: 'none' }, defTab: 72, tabs: [],
    rp: { sz: 18, b: false, i: false, u: 'none', strike: false, color: { c: [0, 0, 0], a: 1 }, baseline: 0, cap: 'none', spc: 0 },
  };
  for (const it of chain) {
    if (typeof it === 'function') { it(p); continue; }
    applyP(p, kid(it, 'a:defPPr'), cc);
    applyP(p, kid(it, `a:lvl${lvl + 1}pPr`), cc);
  }
  applyP(p, pPr, cc);
  return p;
}

/** sz = ขนาดตัวอักษร (pt หลังปรับอัตโนมัติ), wd = winDescent/upm ของฟอนต์ (ใช้หาเส้นฐานแบบ PowerPoint) */
interface Eff { pf: PDFFont; draw: number; asc: number; dsc: number; sz: number; wd: number; fakeBold: boolean; fakeItalic: boolean; r: RPr }
const thaiRe = /[\u0E00-\u0E7F]/;
const cjkRe = /[\u3000-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/;
/** อักษรละติน (รวมตัวมีเครื่องหมาย) — ที่เหลือในข้อความไทยถือเป็นส่วนของภาษาไทย */
const latinRe = /^[A-Za-zÀ-ɏ]/;
const latinSplitRe = /[A-Za-zÀ-ɏ]+|[^A-Za-zÀ-ɏ]+/g;
function typefaceFor(ctx: Ctx, r: RPr, text: string): string {
  const th = ctx.theme;
  const res = (t: string | undefined) => {
    if (!t) return undefined;
    const m = /^\+(mj|mn)-(lt|ea|cs)$/.exec(t);
    if (!m) return t;
    const fs = m[1] === 'mj' ? th.major : th.minor;
    return (m[2] === 'lt' ? fs.latin : m[2] === 'ea' ? fs.ea : fs.cs) || undefined;
  };
  const f = thaiRe.test(text) ? res(r.cs) ?? res(r.latin) : cjkRe.test(text) ? res(r.ea) ?? res(r.latin) : res(r.latin) ?? res(r.cs);
  return f || th.minor.latin || 'Calibri';
}
function effFor(ctx: Ctx, r: RPr, text: string, scale: number, fallback = false): Eff {
  const fam = typefaceFor(ctx, r, text);
  const size = r.sz * scale * (r.baseline ? 0.67 : 1);
  const real = fallback ? null : ctx.fonts.pick(fam, r.b, r.i);
  if (real) return { pf: real.fe.pf, draw: size, asc: real.fe.asc * size, dsc: real.fe.dsc * size, sz: size, wd: real.fe.dsc, fakeBold: real.fakeBold, fakeItalic: real.fakeItalic, r };
  const draw = size * visualScale(fam);
  // ไม่มีฟอนต์จริง: ฟอนต์ไทยตระกูล Angsana/Cordia มีส่วนใต้เส้นฐานลึก
  return { pf: ctx.fonts.fallback, draw, asc: draw * 0.95, dsc: draw * 0.3, sz: size, wd: lineFactor(fam) < 1.2 ? 0.42 : 0.25, fakeBold: r.b, fakeItalic: r.i, r };
}
const widthOf = (e: Eff, s: string) => { let w = 0; try { w = e.pf.widthOfTextAtSize(s, e.draw); } catch { w = s.length * e.draw * 0.5; } return w + e.r.spc * [...s].length; };

interface Piece { k: 'text' | 'tab' | 'br'; s: string; w: number; e: Eff; space: boolean }
/** lh = ความสูงบรรทัด, bOff = ระยะจากบนบรรทัดถึงเส้นฐาน */
interface LineOut { items: { p: Piece; x: number }[]; w: number; asc: number; dsc: number; lh: number; bOff: number; sz: number; wd: number; startX: number }
interface ParaOut { p: PPr; lines: LineOut[]; bullet?: { s: string; e: Eff; x: number }; spcBef: number; spcAft: number; height: number }

function autoNumText(type: string, n: number): string {
  const m = /^(arabic|alphaLc|alphaUc|romanLc|romanUc|thaiAlpha|thaiNum|circleNumDbPlain|circleNumWdBlackPlain|circleNumWdWhitePlain)(.*)$/.exec(type) ?? ['', 'arabic', 'Period'];
  const roman = (v: number) => { let s = '', x = v; for (const [k, r] of [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']] as [number, string][]) while (x >= k) { s += r; x -= k; } return s; };
  const alpha = (v: number) => { let s = ''; let x = v; while (x > 0) { x--; s = String.fromCharCode(97 + (x % 26)) + s; x = Math.floor(x / 26); } return s; };
  const thaiA = 'กขคงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ';
  let core: string;
  switch (m[1]) {
    case 'alphaLc': core = alpha(n); break;
    case 'alphaUc': core = alpha(n).toUpperCase(); break;
    case 'romanLc': core = roman(n); break;
    case 'romanUc': core = roman(n).toUpperCase(); break;
    case 'thaiAlpha': core = thaiA[(n - 1) % thaiA.length]; break;
    case 'thaiNum': core = String(n).replace(/\d/g, d => String.fromCharCode(0x0e50 + +d)); break;
    case 'circleNumDbPlain': case 'circleNumWdBlackPlain': case 'circleNumWdWhitePlain': return n <= 20 ? String.fromCharCode(0x2460 + n - 1) : `${n}`;
    default: core = String(n);
  }
  const suf = m[2];
  if (/ParenBoth/.test(suf)) return `(${core})`;
  if (/ParenR/.test(suf)) return `${core})`;
  if (/Period/.test(suf)) return `${core}.`;
  if (/Minus/.test(suf)) return `- ${core} -`;
  return core;
}
/** อักษรสัญลักษณ์จากฟอนต์ Wingdings/Symbol → Unicode */
function bulletChar(ch: string, font: string | undefined): string {
  const f = (font ?? '').toLowerCase();
  if (/wingdings/.test(f)) return ({ '§': '▪', 'Ø': '➢', 'ü': '✓', 'q': '❑', 'v': '❖', 'n': '■', 'l': '●', 'o': '□', 'p': '◆', 'u': '◆', 'ð': '➔', 'à': '➔', 'è': '➔', 'Ÿ': '•' } as Record<string, string>)[ch] ?? '•';
  if (/symbol/.test(f)) return ch === '·' ? '•' : ch === 'Þ' ? '⇒' : ch;
  return ch;
}

interface BodyProps { l: number; t: number; r: number; b: number; anchor: string; anchorCtr: boolean; wrap: boolean; vert: string; rot: number; fontScale: number; lnRed: number }
function bodyProps(nodes: (XNode | undefined)[]): BodyProps {
  const bp: BodyProps = { l: 7.2, t: 3.6, r: 7.2, b: 3.6, anchor: 't', anchorCtr: false, wrap: true, vert: 'horz', rot: 0, fontScale: 1, lnRed: 0 };
  for (const n of nodes) {
    if (!n) continue;
    if (n.a.lIns !== undefined) bp.l = num(n.a.lIns) / EMU;
    if (n.a.tIns !== undefined) bp.t = num(n.a.tIns) / EMU;
    if (n.a.rIns !== undefined) bp.r = num(n.a.rIns) / EMU;
    if (n.a.bIns !== undefined) bp.b = num(n.a.bIns) / EMU;
    if (n.a.anchor) bp.anchor = n.a.anchor;
    if (n.a.anchorCtr !== undefined) bp.anchorCtr = isOn(n.a.anchorCtr);
    if (n.a.wrap) bp.wrap = n.a.wrap !== 'none';
    if (n.a.vert) bp.vert = n.a.vert;
    if (n.a.rot) bp.rot = num(n.a.rot) / 60000;
    const na = kid(n, 'a:normAutofit');
    if (na) { bp.fontScale = num(na.a.fontScale, 100000) / 100000; bp.lnRed = num(na.a.lnSpcReduction) / 100000; }
    else if (kid(n, 'a:noAutofit') || kid(n, 'a:spAutoFit')) { bp.fontScale = 1; bp.lnRed = 0; }
  }
  return bp;
}

/** จัดบรรทัดข้อความในกล่องกว้าง innerW (pt) */
function layoutText(ctx: Ctx, txBody: XNode, chain: ChainItem[], bp: BodyProps, innerW: number, cc: ColorCtx): ParaOut[] {
  const out: ParaOut[] = [];
  const counters: { lvl: number; type: string; n: number }[] = [];
  for (const pn of kids(txBody, 'a:p')) {
    const pPr = kid(pn, 'a:pPr');
    const lvl = num(pPr?.a.lvl);
    const p = paraProps(chain, lvl, pPr, cc);
    // ย่อหน้าแบบห้อยที่ติดลบเกินขอบ: PowerPoint วางสัญลักษณ์ที่ 0 และข้อความที่ −indent
    if (p.marL + p.indent < 0) p.marL = -p.indent;
    const pieces: Piece[] = [];
    const add = (raw: string, rPrN: XNode | undefined) => {
      const r: RPr = { ...p.rp, color: { ...p.rp.color } };
      applyR(r, rPrN, cc);
      let s = raw.replace(/\r?\n|\v/g, '\u2028');
      if (r.cap === 'all') s = s.toUpperCase();
      for (const seg of s.split(/(\t|\u2028)/)) {
        if (!seg) continue;
        const e0 = effFor(ctx, r, seg || 'x', bp.fontScale);
        if (seg === '\t') { pieces.push({ k: 'tab', s: '', w: 0, e: e0, space: true }); continue; }
        if (seg === '\u2028') { pieces.push({ k: 'br', s: '', w: 0, e: e0, space: true }); continue; }
        // ข้อความที่มีภาษาไทย: ตัวเลข/เครื่องหมาย/ช่องว่างใช้ฟอนต์ไทย (แบบ PowerPoint) — อักษรละตินใช้ฟอนต์ละติน
        const hasThai = thaiRe.test(seg);
        const parts = hasThai ? seg.match(latinSplitRe) ?? [seg] : [seg];
        for (const part of parts) {
          const key = hasThai && !latinRe.test(part) ? 'ก' : part;
          const e = effFor(ctx, r, key, bp.fontScale);
          // อักษรที่ฟอนต์จริงไม่มี → Sarabun
          const chunks: { s: string; e: Eff }[] = [];
          if (e.pf !== ctx.fonts.fallback) {
            const fe = ctx.fonts.pick(typefaceFor(ctx, r, key), r.b, r.i)!.fe;
            let buf = '', ok = true;
            for (const ch of part) {
              const has = /\s/.test(ch) || fe.cmap.has(ch.codePointAt(0)!);
              if (buf && has !== ok) { chunks.push({ s: buf, e: ok ? e : effFor(ctx, r, key, bp.fontScale, true) }); buf = ''; }
              ok = has; buf += ch;
            }
            if (buf) chunks.push({ s: buf, e: ok ? e : effFor(ctx, r, key, bp.fontScale, true) });
          } else chunks.push({ s: part, e });
          for (const c of chunks) {
            const clean = [...c.s].filter(ch => /\s/.test(ch) || ctx.fonts.supported.has(ch.codePointAt(0)!)).join('');
            for (const wd of splitWords(clean)) pieces.push({ k: 'text', s: wd, w: widthOf(c.e, wd), e: c.e, space: !wd.trim() });
          }
        }
      }
    };
    for (const c of pn.c) {
      if (c.n === 'a:r') add(desc(c, 'a:t').map(textOf).join(''), kid(c, 'a:rPr'));
      else if (c.n === 'a:fld') {
        const t = c.a.type === 'slidenum' ? String(ctx.slideNo) : desc(c, 'a:t').map(textOf).join('');
        add(t, kid(c, 'a:rPr'));
      } else if (c.n === 'a:br') {
        const r: RPr = { ...p.rp }; applyR(r, kid(c, 'a:rPr'), cc);
        pieces.push({ k: 'br', s: '', w: 0, e: effFor(ctx, r, 'x', bp.fontScale), space: true });
      }
    }
    const hasText = pieces.some(x => x.k === 'text' && !x.space);
    // สัญลักษณ์/ลำดับเลข
    let bullet: ParaOut['bullet'];
    while (counters.length && counters[counters.length - 1].lvl > lvl) counters.pop();
    if (hasText && p.bu.kind !== 'none') {
      const first = pieces.find(x => x.k === 'text')!;
      let s: string;
      if (p.bu.kind === 'auto') {
        const top = counters[counters.length - 1];
        if (top && top.lvl === lvl && top.type === p.bu.auto) top.n++;
        else { if (top && top.lvl === lvl) counters.pop(); counters.push({ lvl, type: p.bu.auto ?? 'arabicPeriod', n: p.bu.start ?? 1 }); }
        s = autoNumText(p.bu.auto ?? 'arabicPeriod', counters[counters.length - 1].n);
      } else s = bulletChar(p.bu.ch ?? '•', p.bu.font);
      if (![...s].every(ch => ctx.fonts.supported.has(ch.codePointAt(0)!))) s = '•';
      const br: RPr = { ...first.e.r, color: p.bu.color ?? first.e.r.color, u: 'none', strike: false, spc: 0 };
      if (p.bu.font && !/wingdings|symbol/i.test(p.bu.font) && p.bu.kind === 'char') br.latin = p.bu.font;
      br.sz = p.bu.szPts ?? first.e.r.sz * (p.bu.szPct ?? 1);
      const e = effFor(ctx, br, s, bp.fontScale);
      bullet = { s, e, x: p.marL + p.indent };
    } else if (hasText && counters.length && counters[counters.length - 1].lvl === lvl) counters.pop();
    // ตัดบรรทัด
    const endR: RPr = { ...p.rp }; applyR(endR, kid(pn, 'a:endParaRPr'), cc);
    const endE = effFor(ctx, endR, 'x', bp.fontScale);
    const lines: LineOut[] = [];
    const firstX = bullet ? Math.max(p.marL, bullet.x + widthOf(bullet.e, bullet.s) + 2) : p.marL + p.indent;
    const newLine = (): LineOut => ({ items: [], w: 0, asc: 0, dsc: 0, lh: 0, bOff: 0, sz: 0, wd: 0, startX: lines.length ? p.marL : firstX });
    let cur = newLine();
    const maxW = (l: LineOut) => (bp.wrap ? innerW - l.startX : Infinity);
    const push = () => {
      const vis = cur.items.filter(it => !it.p.space || it.p.k === 'tab');
      const lastVis = vis[vis.length - 1];
      cur.w = lastVis ? lastVis.x + lastVis.p.w : 0;
      const ms = cur.items.length ? cur.items.map(i => i.p.e) : [endE];
      cur.asc = Math.max(...ms.map(e => e.asc)); cur.dsc = Math.max(...ms.map(e => e.dsc));
      const big = ms.reduce((a, e) => (e.sz > a.sz ? e : a), ms[0]);
      cur.sz = big.sz; cur.wd = big.wd;
      lines.push(cur); cur = newLine();
    };
    let x = 0;
    const tabTo = (xx: number) => {
      const abs = cur.startX + xx;
      const st = p.tabs.find(t => t.pos > abs + 0.01);
      const next = st ? st.pos : (Math.floor(abs / p.defTab) + 1) * p.defTab;
      return next - cur.startX;
    };
    for (const pc of pieces) {
      if (pc.k === 'br') { if (!cur.items.length) cur.items.push({ p: { ...pc, space: true }, x: 0 }); push(); x = 0; continue; }
      if (pc.k === 'tab') { const nx = tabTo(x); cur.items.push({ p: { ...pc, w: nx - x }, x }); x = nx; continue; }
      if (!pc.space && x + pc.w > maxW(cur) + 0.01 && cur.items.some(i => !i.p.space)) { push(); x = 0; }
      if (pc.space && !cur.items.length && lines.length) continue; // ช่องว่างต้นบรรทัดที่ตัดใหม่
      if (!pc.space && pc.w > maxW(cur) && !cur.items.length) {
        // คำยาวกว่ากล่อง: ตัดทีละตัวอักษร
        let buf = '';
        for (const g of [...new (Intl as any).Segmenter('th', { granularity: 'grapheme' }).segment(pc.s)].map((z: any) => z.segment as string)) {
          if (buf && widthOf(pc.e, buf + g) > maxW(cur)) { cur.items.push({ p: { ...pc, s: buf, w: widthOf(pc.e, buf) }, x: 0 }); push(); buf = ''; }
          buf += g;
        }
        if (buf) { const w = widthOf(pc.e, buf); cur.items.push({ p: { ...pc, s: buf, w }, x: 0 }); x = w; }
        continue;
      }
      cur.items.push({ p: pc, x }); x += pc.w;
    }
    if (cur.items.length || !lines.length) push();
    const sizeRef = Math.max(...pieces.filter(z => z.k === 'text').map(z => z.e.r.sz * bp.fontScale), endR.sz * bp.fontScale);
    const spc = (s: Spc | undefined) => (!s ? 0 : 'pts' in s ? s.pts : s.pct * sizeRef * 1.2);
    // ความสูงบรรทัด
    // วัดจาก PowerPoint: ระยะบรรทัดแบบเท่า = v × 1.2 × ขนาด; เส้นฐานบรรทัดแรก ≈ 0.75 × ความสูงบรรทัด
    // (ฟอนต์ไทยที่ส่วนล่างลึกยกขึ้นเล็กน้อย) และที่ระยะ ~1 เท่า = max(0.75L, L − winDescent)
    for (const l of lines) {
      const c = l.wd > 0.3 ? 0.06 * l.sz : 0;
      if (p.lnSpc && 'pts' in p.lnSpc) { l.lh = p.lnSpc.pts; l.bOff = 0.75 * l.lh - c; }
      else {
        const v = Math.max(0.1, (p.lnSpc ? p.lnSpc.pct : 1) - bp.lnRed);
        l.lh = v * 1.2 * l.sz;
        l.bOff = 0.75 * l.lh - c;
        if (v <= 1.05) l.bOff = Math.max(l.bOff, l.lh - l.wd * l.sz);
      }
    }
    const height = lines.reduce((a, l) => a + l.lh, 0);
    out.push({ p, lines, bullet, spcBef: spc(p.spcBef), spcAft: spc(p.spcAft), height });
  }
  return out;
}
const textHeight = (ps: ParaOut[]) => ps.reduce((a, p, i) => a + (i ? p.spcBef : 0) + p.height + (i < ps.length - 1 ? p.spcAft : 0), 0);

/** กรอบข้อความบนหน้า: จุดกึ่งกลาง ขนาด และมุม (พิกัดหน้า y ลง) */
interface Frame { cx: number; cy: number; w: number; h: number; cos: number; sin: number; deg: number }
function frameOf(m: M, x: number, y: number, w: number, h: number, extraRot = 0): Frame {
  const [cx, cy] = ap(m, x + w / 2, y + h / 2);
  const W = Math.hypot(m[0], m[1]) * w, Hh = Math.hypot(m[2], m[3]) * h;
  const deg = (Math.atan2(-m[2], m[3]) * 180) / Math.PI + extraRot;
  const r = (deg * Math.PI) / 180;
  return { cx, cy, w: W, h: Hh, cos: Math.cos(r), sin: Math.sin(r), deg };
}
const fpt = (f: Frame, u: number, v: number): [number, number] => {
  const du = u - f.w / 2, dv = v - f.h / 2;
  return [f.cx + f.cos * du - f.sin * dv, f.cy + f.sin * du + f.cos * dv];
};

function drawTextBody(ctx: Ctx, page: PDFPage, txBody: XNode, chain: ChainItem[], bpNodes: (XNode | undefined)[], frame0: Frame, cc: ColorCtx) {
  const bp = bodyProps(bpNodes);
  if (!desc(txBody, 'a:t').some(t => textOf(t).trim()) && !desc(txBody, 'a:fld').length) return;
  let frame = frame0;
  if (bp.rot) frame = { ...frame, deg: frame.deg + bp.rot, cos: Math.cos(((frame.deg + bp.rot) * Math.PI) / 180), sin: Math.sin(((frame.deg + bp.rot) * Math.PI) / 180) };
  if (bp.vert === 'vert' || bp.vert === 'eaVert' || bp.vert === 'vert270') {
    const d = frame.deg + (bp.vert === 'vert270' ? -90 : 90);
    frame = { ...frame, w: frame.h, h: frame.w, deg: d, cos: Math.cos((d * Math.PI) / 180), sin: Math.sin((d * Math.PI) / 180) };
  }
  const innerW = Math.max(1, frame.w - bp.l - bp.r), innerH = frame.h - bp.t - bp.b;
  const paras = layoutText(ctx, txBody, chain, bp, innerW, cc);
  const total = textHeight(paras);
  let y = bp.t + (bp.anchor === 'ctr' ? (innerH - total) / 2 : bp.anchor === 'b' ? innerH - total : 0);
  // anchorCtr: จัดกลางแนวนอนทั้งก้อน
  let shiftX = 0;
  if (bp.anchorCtr) { const mw = Math.max(...paras.flatMap(p => p.lines.map(l => l.startX + l.w))); shiftX = Math.max(0, (innerW - mw) / 2); }
  const H = ctx.pageH;
  paras.forEach((pa, pi) => {
    if (pi) y += pa.spcBef;
    pa.lines.forEach((l, li) => {
      const avail = (bp.wrap ? innerW : Math.max(innerW, l.w + l.startX)) - l.startX;
      let x0 = bp.l + l.startX + shiftX;
      const algn = pa.p.algn;
      if (algn === 'ctr') x0 += (bp.wrap ? avail - l.w : innerW - l.startX - l.w) / 2;
      else if (algn === 'r') x0 += bp.wrap ? avail - l.w : innerW - l.startX - l.w;
      // เต็มบรรทัด: กระจายช่องว่าง (ยกเว้นบรรทัดสุดท้าย)
      let extra = 0, spaces = 0;
      if ((algn === 'just' || algn === 'dist') && li < pa.lines.length - 1 && bp.wrap) {
        spaces = l.items.filter((it, k) => it.p.space && it.p.k === 'text' && k < l.items.length - 1).length;
        if (spaces) extra = Math.max(0, (avail - l.w) / spaces);
      }
      // ระยะบรรทัดแน่นอนหรือเป็นเท่า: ส่วนที่เกิน/ขาดอยู่เหนือตัวอักษร (แบบ PowerPoint)
      const base = y + l.bOff;
      if (li === 0 && pa.bullet) drawRun(ctx, page, frame, pa.bullet.s, bp.l + pa.bullet.x + shiftX + (algn === 'ctr' ? (avail - l.w) / 2 : algn === 'r' ? avail - l.w : 0), base, pa.bullet.e, H);
      let add = 0;
      for (const it of l.items) {
        if (it.p.k !== 'text' || !it.p.s) { if (it.p.space && it.p.k === 'text' && extra) add += extra; continue; }
        const x = x0 + it.x + add;
        if (it.p.space) { if (extra) add += extra; drawDecor(ctx, page, frame, x, base, it.p.w + (extra || 0), it.p.e, H); continue; }
        drawRun(ctx, page, frame, it.p.s, x, base, it.p.e, H);
        drawDecor(ctx, page, frame, x, base, it.p.w, it.p.e, H);
      }
      y += l.lh;
    });
    y += pa.spcAft;
  });
}
function drawRun(ctx: Ctx, page: PDFPage, f: Frame, s: string, u: number, base: number, e: Eff, H: number) {
  if (!s.trim() || e.r.color.a <= 0) return;
  ctx.fonts.used.add(e.pf);
  const shift = e.r.baseline ? -e.r.baseline * e.r.sz : 0;
  if (e.r.hl) {
    const pts = [fpt(f, u, base - e.asc + shift), fpt(f, u + widthOf(e, s), base - e.asc + shift), fpt(f, u + widthOf(e, s), base + e.dsc + shift), fpt(f, u, base + e.dsc + shift)];
    page.drawSvgPath(svgD([polyPath(pts)], I, 'fill'), { x: 0, y: H, color: toRgb(e.r.hl), opacity: e.r.hl.a, borderWidth: 0 });
  }
  const [px, py] = fpt(f, u, base + shift);
  const color = toRgb(e.r.color);
  const ops: PDFOperator[] = [];
  if (e.r.spc) ops.push(setCharacterSpacing(e.r.spc));
  if (e.fakeBold) ops.push(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.FillAndOutline), setLineWidth(e.draw * 0.035), setStrokingColor(color));
  if (ops.length) page.pushOperators(...ops);
  try {
    page.drawText(s, { x: px, y: H - py, size: e.draw, font: e.pf, color, opacity: e.r.color.a, rotate: degrees(-f.deg), ySkew: e.fakeItalic ? degrees(12) : undefined });
  } catch { /* ข้าม */ }
  if (e.fakeBold) page.pushOperators(popGraphicsState());
  if (e.r.spc) page.pushOperators(setCharacterSpacing(0));
}
function drawDecor(ctx: Ctx, page: PDFPage, f: Frame, u: number, base: number, w: number, e: Eff, H: number) {
  const lines: number[] = [];
  if (e.r.u && e.r.u !== 'none') lines.push(base + e.draw * 0.12);
  if (e.r.u === 'dbl') lines.push(base + e.draw * 0.2);
  if (e.r.strike) lines.push(base - e.draw * 0.3);
  for (const ly of lines) {
    const [x1, y1] = fpt(f, u, ly), [x2, y2] = fpt(f, u + w, ly);
    page.drawLine({ start: { x: x1, y: H - y1 }, end: { x: x2, y: H - y2 }, thickness: Math.max(0.5, e.draw * 0.06), color: toRgb(e.r.color), opacity: e.r.color.a });
  }
}

// ============================================================================
// รูปร่าง / กลุ่ม / ตาราง
// ============================================================================
interface ShapeEnv { part: Part; isSlide: boolean; grpFill?: Fill }

/** ห่วงโซ่สไตล์ข้อความของรูปร่าง (สืบทอดจากตัวยึดในเค้าโครง/ต้นแบบ) */
function textChain(ctx: Ctx, n: XNode, ph: PhRef | null, layoutPh: XNode | undefined, masterPh: XNode | undefined, cc: ColorCtx): ChainItem[] {
  const chain: ChainItem[] = [];
  const tx = ctx.master?.txStyles;
  if (ph) {
    const t = normType(ph.type);
    chain.push(...[t === 'title' ? kid(tx, 'p:titleStyle') : t === 'body' ? kid(tx, 'p:bodyStyle') : kid(tx, 'p:otherStyle')].filter(Boolean) as XNode[]);
  } else if (ctx.defaultTextStyle) chain.push(ctx.defaultTextStyle);
  const fontRef = kid(kid(n, 'p:style'), 'a:fontRef') ?? kid(kid(layoutPh, 'p:style'), 'a:fontRef') ?? kid(kid(masterPh, 'p:style'), 'a:fontRef');
  if (fontRef) {
    chain.push(p => {
      const col = colorIn(fontRef, cc);
      if (col) p.rp.color = col;
      if (fontRef.a.idx === 'major') { p.rp.latin = '+mj-lt'; p.rp.cs = '+mj-cs'; p.rp.ea = '+mj-ea'; }
      else if (fontRef.a.idx === 'minor') { p.rp.latin = p.rp.latin ?? '+mn-lt'; }
    });
  }
  for (const x of [masterPh, layoutPh, n]) { const ls = kid(kid(x, 'p:txBody'), 'a:lstStyle'); if (ls) chain.push(ls); }
  return chain;
}

async function drawShape(ctx: Ctx, page: PDFPage, n: XNode, M0: M, env: ShapeEnv) {
  const nv = n.c.find(c => /^p:nv.*Pr$/.test(c.n));
  if (isOn(kid(nv, 'p:cNvPr')?.a.hidden)) return;
  const ph = phOf(n);
  if (ph && !env.isSlide) return; // ตัวยึดในเค้าโครง/ต้นแบบ = ข้อความแนะนำ ไม่ต้องวาด
  const layoutPh = ph ? findPh(ctx.layout?.phs, ph, true) : undefined;
  const masterPh = ph ? findPh(ctx.master?.phs, ph, false) : undefined;
  const sp = (x: XNode | undefined) => kid(x, 'p:spPr');
  const spPr = sp(n);
  const xf = readXfrm(kid(spPr, 'a:xfrm')) ?? readXfrm(kid(sp(layoutPh), 'a:xfrm')) ?? readXfrm(kid(sp(masterPh), 'a:xfrm'));
  if (!xf) return;
  const m = mul(M0, placeM(xf));
  const cc = env.part.cc;
  const geomSrc = kid(spPr, 'a:custGeom') || kid(spPr, 'a:prstGeom') ? spPr : kid(sp(layoutPh), 'a:custGeom') || kid(sp(layoutPh), 'a:prstGeom') ? sp(layoutPh) : sp(masterPh);
  const subs = geometryOf(geomSrc, xf.w, xf.h);
  // เติม
  const style = kid(n, 'p:style') ?? kid(layoutPh, 'p:style') ?? kid(masterPh, 'p:style');
  let fill: Fill | undefined;
  for (const src of [spPr, sp(layoutPh), sp(masterPh)]) { const el = fillEl(src); if (el) { fill = fillOf(el, cc, env.part); break; } }
  if (!fill) fill = themeFill(kid(style, 'a:fillRef'), ctx, cc, env.part);
  if (fill?.k === 'grp') fill = env.grpFill;
  if (n.n === 'p:pic') fill = { k: 'blip', n: kid(n, 'p:blipFill') ?? { n: 'a:blipFill', a: {}, c: [] }, part: env.part };
  if (n.n === 'p:cxnSp' && fill && fill.k !== 'none' && !fillEl(spPr)) fill = undefined;
  await paintFill(ctx, page, subs, m, xf.w, xf.h, fill);
  // เส้น
  const lns: { n: XNode; cc: ColorCtx }[] = [];
  const lnRef = kid(style, 'a:lnRef');
  if (lnRef && num(lnRef.a.idx) > 0) { const tl = ctx.theme.lines[num(lnRef.a.idx) - 1]; if (tl) lns.push({ n: tl, cc: { ...cc, ph: colorIn(lnRef, cc) } }); }
  for (const src of [sp(masterPh), sp(layoutPh), spPr]) { const l = kid(src, 'a:ln'); if (l) lns.push({ n: l, cc }); }
  strokeShape(ctx, page, subs, m, lns.length ? lineOf(lns) : null);
  // ข้อความ
  const txBody = kid(n, 'p:txBody');
  if (txBody) {
    const tx = readXfrm(kid(n, 'p:txXfrm'));
    let frame: Frame;
    if (tx) {
      // SmartArt: กรอบข้อความแยก (หมุนตามรูปร่างแม่)
      frame = frameOf(mul(M0, placeM({ ...tx, flipH: false, flipV: false })), 0, 0, tx.w, tx.h);
    } else { const [tl, tt, tr, tb] = textRectOf(geomSrc, xf.w, xf.h); frame = frameOf(m, tl, tt, Math.max(1, tr - tl), Math.max(1, tb - tt)); }
    const chain = textChain(ctx, n, ph, layoutPh, masterPh, cc);
    const bpNodes = [kid(kid(masterPh, 'p:txBody'), 'a:bodyPr'), kid(kid(layoutPh, 'p:txBody'), 'a:bodyPr'), kid(txBody, 'a:bodyPr')];
    drawTextBody(ctx, page, txBody, chain, bpNodes, frame, cc);
  }
}

async function drawGroup(ctx: Ctx, page: PDFPage, g: XNode, M0: M, env: ShapeEnv) {
  const gp = kid(g, 'p:grpSpPr');
  const xf = readXfrm(kid(gp, 'a:xfrm'));
  let m = M0;
  if (xf) {
    const sx = xf.chW ? xf.w / xf.chW : 1, sy = xf.chH ? xf.h / xf.chH : 1;
    m = mul(mul(mul(M0, placeM(xf)), S(sx, sy)), T(-xf.chX, -xf.chY));
  }
  const el = fillEl(gp);
  const grpFill = el ? fillOf(el, env.part.cc, env.part) : env.grpFill;
  await drawTree(ctx, page, g, m, { ...env, grpFill });
}

async function drawTree(ctx: Ctx, page: PDFPage, tree: XNode, m: M, env: ShapeEnv) {
  for (const c of tree.c) {
    try {
      switch (c.n) {
        case 'p:sp': case 'p:pic': case 'p:cxnSp': await drawShape(ctx, page, c, m, env); break;
        case 'p:grpSp': await drawGroup(ctx, page, c, m, env); break;
        case 'p:graphicFrame': await drawGraphicFrame(ctx, page, c, m, env); break;
        case 'mc:AlternateContent': {
          const alt = kid(c, 'mc:Fallback') ?? kid(c, 'mc:Choice');
          if (alt) await drawTree(ctx, page, alt, m, env);
          break;
        }
        default: break;
      }
    } catch { /* รูปร่างที่อ่านไม่ได้ → ข้าม */ }
  }
}

async function drawGraphicFrame(ctx: Ctx, page: PDFPage, gf: XNode, M0: M, env: ShapeEnv) {
  const ph = phOf(gf);
  if (ph && !env.isSlide) return;
  const xf = readXfrm(kid(gf, 'p:xfrm'));
  if (!xf) return;
  const data = desc(gf, 'a:graphicData')[0];
  const uri = data?.a.uri ?? '';
  if (uri.endsWith('table')) { const tbl = kid(data, 'a:tbl'); if (tbl) await drawTable(ctx, page, tbl, mul(M0, placeM(xf)), env); return; }
  if (uri.endsWith('diagram')) {
    // SmartArt: ใช้ภาพวาดสำเร็จ (drawingN.xml) ที่ PowerPoint บันทึกไว้
    const relIds = kid(data, 'dgm:relIds');
    const dm = relIds ? env.part.rels.get(relIds.a['r:dm']) : undefined;
    let drawPath: string | undefined;
    if (dm) {
      const dx = await ctx.zip.file(dm.target)?.async('text');
      const rid = dx ? /dataModelExt[^>]*relId="([^"]+)"/.exec(dx)?.[1] : undefined;
      drawPath = rid ? env.part.rels.get(rid)?.target : undefined;
    }
    drawPath = drawPath ?? relOfType(env.part.rels, /diagramDrawing$/);
    const x = drawPath ? await ctx.zip.file(drawPath)?.async('text') : undefined;
    if (!x) return;
    const root = parseXml(x.replace(/<(\/?)dsp:/g, '<$1p:'));
    const tree = desc(root, 'p:spTree')[0];
    if (!tree) return;
    const part: Part = { ...env.part, path: drawPath!, rels: await readRels(ctx.zip, drawPath!), root };
    await drawTree(ctx, page, tree, mul(M0, T(xf.x, xf.y)), { ...env, part, isSlide: true });
    return;
  }
  // แผนภูมิ/อ็อบเจ็กต์ฝัง: ถ้ามีรูปสำรองให้ใช้
  const pic = desc(gf, 'p:pic')[0];
  if (pic) await drawShape(ctx, page, pic, M0, env);
}

// ---------- ตาราง
const BUILTIN_TABLE_STYLES: Record<string, string> = {
  '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}': (() => {
    const b = (w: number, c = 'lt1') => `<a:ln w="${w}"><a:solidFill><a:schemeClr val="${c}"/></a:solidFill></a:ln>`;
    const all = `<a:left>${b(12700)}</a:left><a:right>${b(12700)}</a:right><a:top>${b(12700)}</a:top><a:bottom>${b(12700)}</a:bottom><a:insideH>${b(12700)}</a:insideH><a:insideV>${b(12700)}</a:insideV>`;
    const acc = (t?: number) => `<a:fill><a:solidFill><a:schemeClr val="accent1">${t ? `<a:tint val="${t}"/>` : ''}</a:schemeClr></a:solidFill></a:fill>`;
    const head = `<a:tcTxStyle b="on"><a:schemeClr val="lt1"/></a:tcTxStyle>`;
    return `<a:tblStyle><a:wholeTbl><a:tcTxStyle><a:schemeClr val="dk1"/></a:tcTxStyle><a:tcStyle><a:tcBdr>${all}</a:tcBdr>${acc(20000)}</a:tcStyle></a:wholeTbl>`
      + `<a:band1H><a:tcStyle>${acc(40000)}</a:tcStyle></a:band1H><a:band1V><a:tcStyle>${acc(40000)}</a:tcStyle></a:band1V>`
      + `<a:lastCol>${head}<a:tcStyle>${acc()}</a:tcStyle></a:lastCol><a:firstCol>${head}<a:tcStyle>${acc()}</a:tcStyle></a:firstCol>`
      + `<a:lastRow>${head}<a:tcStyle><a:tcBdr><a:top>${b(38100)}</a:top></a:tcBdr>${acc()}</a:tcStyle></a:lastRow>`
      + `<a:firstRow>${head}<a:tcStyle><a:tcBdr><a:bottom>${b(38100)}</a:bottom></a:tcBdr>${acc()}</a:tcStyle></a:firstRow></a:tblStyle>`;
  })(),
  '{5940675A-B579-460E-94D1-54222C63F5DA}': (() => {
    const b = `<a:ln w="12700"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln>`;
    return `<a:tblStyle><a:wholeTbl><a:tcTxStyle><a:schemeClr val="tx1"/></a:tcTxStyle><a:tcStyle><a:tcBdr><a:left>${b}</a:left><a:right>${b}</a:right><a:top>${b}</a:top><a:bottom>${b}</a:bottom><a:insideH>${b}</a:insideH><a:insideV>${b}</a:insideV></a:tcBdr></a:tcStyle></a:wholeTbl></a:tblStyle>`;
  })(),
  '{2D5ABB26-0587-4C30-8999-92F81FD0307C}': '<a:tblStyle><a:wholeTbl><a:tcTxStyle><a:schemeClr val="tx1"/></a:tcTxStyle></a:wholeTbl></a:tblStyle>',
};

async function drawTable(ctx: Ctx, page: PDFPage, tbl: XNode, m: M, env: ShapeEnv) {
  const cc = env.part.cc;
  const tp = kid(tbl, 'a:tblPr');
  const sid = textOf(kid(tp, 'a:tableStyleId') ?? { n: '', a: {}, c: [] }).trim() || '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
  let style = ctx.tableStyles.get(sid);
  if (!style && BUILTIN_TABLE_STYLES[sid]) style = parseXml(BUILTIN_TABLE_STYLES[sid]).c[0];
  if (!style && !ctx.tableStyles.size) style = parseXml(BUILTIN_TABLE_STYLES['{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}']).c[0];
  const flags = { firstRow: isOn(tp?.a.firstRow), lastRow: isOn(tp?.a.lastRow), firstCol: isOn(tp?.a.firstCol), lastCol: isOn(tp?.a.lastCol), bandRow: isOn(tp?.a.bandRow), bandCol: isOn(tp?.a.bandCol) };
  const cols = kids(kid(tbl, 'a:tblGrid'), 'a:gridCol').map(c => num(c.a.w));
  const rows = kids(tbl, 'a:tr');
  const R = rows.length, C = cols.length;
  if (!R || !C) return;
  const colX = [0]; for (const w of cols) colX.push(colX[colX.length - 1] + w);
  const sc = Math.hypot(m[0], m[1]) || 1; // EMU → pt ตามสเกลของเฟรม
  // ส่วนของสไตล์ที่ใช้กับเซลล์ (ต่ำ → สูง) + ขอบเขตของส่วนนั้น
  type Region = { n: XNode; r0: number; r1: number; c0: number; c1: number };
  const regionsFor = (r: number, c: number): Region[] => {
    if (!style) return [];
    const out: Region[] = [];
    const pushR = (name: string, r0: number, r1: number, c0: number, c1: number) => { const n = kid(style, `a:${name}`); if (n) out.push({ n, r0, r1, c0, c1 }); };
    pushR('wholeTbl', 0, R - 1, 0, C - 1);
    const br = r - (flags.firstRow ? 1 : 0), bc = c - (flags.firstCol ? 1 : 0);
    if (flags.bandCol && bc >= 0 && !(flags.lastCol && c === C - 1)) pushR(bc % 2 ? 'band2V' : 'band1V', 0, R - 1, c, c);
    if (flags.bandRow && br >= 0 && !(flags.lastRow && r === R - 1)) pushR(br % 2 ? 'band2H' : 'band1H', r, r, 0, C - 1);
    if (flags.lastCol && c === C - 1) pushR('lastCol', 0, R - 1, c, c);
    if (flags.firstCol && c === 0) pushR('firstCol', 0, R - 1, 0, 0);
    if (flags.lastRow && r === R - 1) pushR('lastRow', r, r, 0, C - 1);
    if (flags.firstRow && r === 0) pushR('firstRow', 0, 0, 0, C - 1);
    return out;
  };
  // เซลล์ + ความสูงแถว
  interface Cell { r: number; c: number; gs: number; rs: number; tc: XNode; regs: Region[] }
  const cells: Cell[] = [];
  rows.forEach((tr, r) => {
    let c = 0;
    for (const tc of kids(tr, 'a:tc')) {
      if (c >= C) break;
      if (!isOn(tc.a.hMerge) && !isOn(tc.a.vMerge)) cells.push({ r, c, gs: Math.max(1, num(tc.a.gridSpan, 1)), rs: Math.max(1, num(tc.a.rowSpan, 1)), tc, regs: regionsFor(r, c) });
      c++;
    }
  });
  const chainFor = (cell: Cell): ChainItem[] => {
    const ch: ChainItem[] = [];
    if (ctx.defaultTextStyle) ch.push(ctx.defaultTextStyle);
    for (const rg of cell.regs) {
      const ts = kid(rg.n, 'a:tcTxStyle');
      if (!ts) continue;
      ch.push(p => {
        if (ts.a.b !== undefined) p.rp.b = isOn(ts.a.b);
        if (ts.a.i !== undefined) p.rp.i = isOn(ts.a.i);
        const col = ts.c.map(x => colorOf(x, cc)).find(Boolean) ?? colorIn(kid(ts, 'a:fontRef'), cc);
        if (col) p.rp.color = col;
      });
    }
    return ch;
  };
  const margins = (tc: XNode) => {
    const pr = kid(tc, 'a:tcPr');
    return { l: num(pr?.a.marL, 91440) / EMU, r: num(pr?.a.marR, 91440) / EMU, t: num(pr?.a.marT, 45720) / EMU, b: num(pr?.a.marB, 45720) / EMU, anchor: pr?.a.anchor ?? 't' };
  };
  const rowH = rows.map(tr => num(tr.a.h) * sc);
  for (const cell of cells) {
    if (cell.rs !== 1) continue;
    const mg = margins(cell.tc);
    const w = (colX[cell.c + cell.gs > C ? C : cell.c + cell.gs] - colX[cell.c]) * sc;
    const tb = kid(cell.tc, 'a:txBody');
    if (!tb) continue;
    const bp = { ...bodyProps([kid(tb, 'a:bodyPr')]), l: mg.l, r: mg.r, t: mg.t, b: mg.b };
    const hgt = textHeight(layoutText(ctx, tb, chainFor(cell), bp, Math.max(1, w - mg.l - mg.r), cc)) + mg.t + mg.b;
    rowH[cell.r] = Math.max(rowH[cell.r], hgt);
  }
  const rowY = [0]; for (const h of rowH) rowY.push(rowY[rowY.length - 1] + h / sc);
  // เติมสี
  for (const cell of cells) {
    const x0 = colX[cell.c], x1 = colX[Math.min(C, cell.c + cell.gs)], y0 = rowY[cell.r], y1 = rowY[Math.min(R, cell.r + cell.rs)];
    const pr = kid(cell.tc, 'a:tcPr');
    let fill: Fill | undefined = fillOf(fillEl(pr), cc, env.part);
    if (!fill) for (const rg of [...cell.regs].reverse()) {
      const ts = kid(rg.n, 'a:tcStyle');
      const f = fillOf(fillEl(kid(ts, 'a:fill')), cc, env.part) ?? themeFill(kid(ts, 'a:fillRef'), ctx, cc, env.part);
      if (f) { fill = f; break; }
    }
    await paintFill(ctx, page, [polyPath([[0, 0], [x1 - x0, 0], [x1 - x0, y1 - y0], [0, y1 - y0]])], mul(m, T(x0, y0)), x1 - x0, y1 - y0, fill);
  }
  // เส้นขอบ
  for (const cell of cells) {
    const x0 = colX[cell.c], x1 = colX[Math.min(C, cell.c + cell.gs)], y0 = rowY[cell.r], y1 = rowY[Math.min(R, cell.r + cell.rs)];
    const rEnd = cell.r + cell.rs - 1, cEnd = cell.c + cell.gs - 1;
    const pr = kid(cell.tc, 'a:tcPr');
    const edge = (side: 'top' | 'bottom' | 'left' | 'right', own: string): Line | null => {
      const lns: { n: XNode; cc: ColorCtx }[] = [];
      for (const rg of cell.regs) {
        const bdr = kid(kid(rg.n, 'a:tcStyle'), 'a:tcBdr');
        if (!bdr) continue;
        const outer = side === 'top' ? cell.r === rg.r0 : side === 'bottom' ? rEnd === rg.r1 : side === 'left' ? cell.c === rg.c0 : cEnd === rg.c1;
        const b = kid(bdr, `a:${outer ? side : side === 'top' || side === 'bottom' ? 'insideH' : 'insideV'}`);
        const ln = kid(b, 'a:ln');
        if (ln) lns.push({ n: ln, cc });
        const lr = kid(b, 'a:lnRef');
        if (lr && num(lr.a.idx) > 0 && ctx.theme.lines[num(lr.a.idx) - 1]) lns.push({ n: ctx.theme.lines[num(lr.a.idx) - 1], cc: { ...cc, ph: colorIn(lr, cc) } });
      }
      const o = kid(pr, own);
      if (o) lns.push({ n: o, cc });
      return lns.length ? lineOf(lns) : null;
    };
    const seg = (ax: number, ay: number, bx: number, by: number, l: Line | null) => strokeShape(ctx, page, [{ segs: [{ t: 'M', x: ax, y: ay }, { t: 'L', x: bx, y: by }], fill: false, stroke: true }], m, l);
    seg(x0, y0, x1, y0, edge('top', 'a:lnT'));
    seg(x0, y1, x1, y1, edge('bottom', 'a:lnB'));
    seg(x0, y0, x0, y1, edge('left', 'a:lnL'));
    seg(x1, y0, x1, y1, edge('right', 'a:lnR'));
  }
  // ข้อความ
  for (const cell of cells) {
    const tb = kid(cell.tc, 'a:txBody');
    if (!tb) continue;
    const x0 = colX[cell.c], x1 = colX[Math.min(C, cell.c + cell.gs)], y0 = rowY[cell.r], y1 = rowY[Math.min(R, cell.r + cell.rs)];
    const mg = margins(cell.tc);
    const bpNode: XNode = { n: 'a:bodyPr', a: { lIns: String(mg.l * EMU), rIns: String(mg.r * EMU), tIns: String(mg.t * EMU), bIns: String(mg.b * EMU), anchor: mg.anchor }, c: [] };
    drawTextBody(ctx, page, tb, chainFor(cell), [kid(tb, 'a:bodyPr'), bpNode], frameOf(m, x0, y0, x1 - x0, y1 - y0), cc);
  }
}

// ============================================================================
// พื้นหลัง
// ============================================================================
async function drawBackground(ctx: Ctx, page: PDFPage, parts: Part[], W: number, H: number) {
  const m: M = S(1 / EMU, 1 / EMU);
  const w = W * EMU, h = H * EMU;
  const rect = [polyPath([[0, 0], [w, 0], [w, h], [0, h]])];
  for (const part of parts) {
    const bg = kid(kid(part.root.c.find(c => /^p:(sld|sldLayout|sldMaster)$/.test(c.n)), 'p:cSld'), 'p:bg');
    if (!bg) continue;
    const bgPr = kid(bg, 'p:bgPr'), bgRef = kid(bg, 'p:bgRef');
    const fill = bgPr ? fillOf(fillEl(bgPr), part.cc, part) : themeFill(bgRef, ctx, part.cc, part);
    if (fill) {
      if (fill.k !== 'solid' || fill.p.a < 1) page.drawRectangle({ x: 0, y: 0, width: W, height: H, color: rgb(1, 1, 1) });
      await paintFill(ctx, page, rect, m, w, h, fill);
      return;
    }
  }
  page.drawRectangle({ x: 0, y: 0, width: W, height: H, color: rgb(1, 1, 1) });
}

// ============================================================================
// ทางเข้า
// ============================================================================
export interface PptxRenderOptions {
  /** ฟอนต์สำรอง (Sarabun) */
  fontBytes: Uint8Array;
  /** โหลดฟอนต์จากเครื่องผู้ใช้ตามชื่อ (ดู officeFonts.ts) */
  loadFont?: LoadFontFn;
  /** แปลงรูปที่ pdf-lib ฝังตรงไม่ได้ (svg/gif/bmp/tiff/webp…) เป็น PNG — คืน null ถ้าแปลงไม่ได้ */
  convertImage?: (bytes: Uint8Array, mime: string) => Promise<Uint8Array | null>;
}

function clrMapOf(n: XNode | undefined): Record<string, string> | undefined {
  if (!n) return undefined;
  const m: Record<string, string> = {};
  for (const [k, v] of Object.entries(n.a)) m[k] = v;
  return Object.keys(m).length ? m : undefined;
}

export async function renderPptxToPdf(data: ArrayBuffer | Uint8Array, o: PptxRenderOptions): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  const presPath = 'ppt/presentation.xml';
  const presXml = await zip.file(presPath)?.async('text');
  if (!presXml) throw new Error('ไม่ใช่ไฟล์ PowerPoint (.pptx) ที่ถูกต้อง');
  const pres = parseXml(presXml);
  const presRels = await readRels(zip, presPath);
  const sz = desc(pres, 'p:sldSz')[0];
  const W = num(sz?.a.cx, 9144000) / EMU, H = num(sz?.a.cy, 6858000) / EMU;

  const doc = await PDFDocument.create();
  const fontkit = await import('@pdf-lib/fontkit');
  doc.registerFontkit((fontkit as any).default || fontkit);
  const fallback = await doc.embedFont(o.fontBytes, { subset: true });
  const fonts = new FontBook(doc, fallback);

  // ธีมของต้นแบบแรก (ใช้กับทั้งไฟล์ ถ้าต้นแบบอื่นมีธีมต่างจะอ่านแยก)
  const themeCache = new Map<string, Theme>();
  const themeFor = async (path: string | undefined) => {
    const key = path ?? '';
    if (!themeCache.has(key)) themeCache.set(key, readTheme(path ? await zip.file(path)?.async('text') : undefined));
    return themeCache.get(key)!;
  };

  // ฟอนต์ที่ฝังมาในไฟล์ → ฟอนต์ในเครื่อง
  for (const ef of desc(pres, 'p:embeddedFont')) {
    const face = kid(ef, 'p:font')?.a.typeface;
    if (!face) continue;
    for (const [tag, key] of [['p:regular', 'r'], ['p:bold', 'b'], ['p:italic', 'i'], ['p:boldItalic', 'bi']] as [string, FaceKey][]) {
      const rel = presRels.get(kid(ef, tag)?.a['r:id'] ?? '');
      const b = rel ? await zip.file(rel.target)?.async('uint8array') : undefined;
      const sfnt = b ? eotToSfnt(b) : null;
      if (sfnt) await fonts.addBytes(face, key, sfnt);
    }
  }
  const allXml = await Promise.all(Object.keys(zip.files).filter(p => /^ppt\/(slides|slideLayouts|slideMasters|theme|diagrams)\/[^/]+\.xml$/.test(p) || p === presPath).map(p => zip.file(p)!.async('text')));
  if (o.loadFont) {
    const fams = new Set<string>();
    for (const x of allXml) for (const m of x.matchAll(/typeface="([^"]+)"/g)) if (!m[1].startsWith('+')) fams.add(m[1]);
    for (const f of [...fams].filter(n => !/^(symbol|wingdings|webdings|marlett)/i.test(n))) await fonts.addFamily(f, o.loadFont);
  }

  const tableStyles = new Map<string, XNode>();
  const tsPath = relOfType(presRels, /tableStyles$/);
  const tsXml = tsPath ? await zip.file(tsPath)?.async('text') : undefined;
  if (tsXml) for (const s of desc(parseXml(tsXml), 'a:tblStyle')) tableStyles.set(s.a.styleId, s);

  const ctx: Ctx = { doc, zip, fonts, theme: await themeFor(undefined), pageH: H, slideNo: 0, images: new Map(), opts: o, defaultTextStyle: desc(pres, 'p:defaultTextStyle')[0], tableStyles };

  const slideIds = desc(pres, 'p:sldId');
  const masterCache = new Map<string, { part: Part; phs: PhEntry[]; txStyles?: XNode; theme: Theme }>();
  let slideNo = 0;
  for (const sid of slideIds) {
    slideNo++;
    const sPath = presRels.get(sid.a['r:id'])?.target;
    if (!sPath) continue;
    const sXml = await zip.file(sPath)?.async('text');
    if (!sXml) continue;
    const sRoot = parseXml(sXml);
    const sld = sRoot.c.find(c => c.n === 'p:sld');
    if (sld?.a.show === '0') continue; // สไลด์ที่ซ่อน — PowerPoint ไม่ส่งออก
    const sRels = await readRels(zip, sPath);
    const lPath = relOfType(sRels, /slideLayout$/);
    const lXml = lPath ? await zip.file(lPath)?.async('text') : undefined;
    const lRoot = lXml ? parseXml(lXml) : undefined;
    const lRels = lPath ? await readRels(zip, lPath) : new Map<string, Rel>();
    const mPath = relOfType(lRels, /slideMaster$/);
    let master = mPath ? masterCache.get(mPath) : undefined;
    if (mPath && !master) {
      const mRels = await readRels(zip, mPath);
      const theme = await themeFor(relOfType(mRels, /theme$/));
      const mRoot = parseXml((await zip.file(mPath)?.async('text')) ?? '');
      const mEl = mRoot.c.find(c => c.n === 'p:sldMaster');
      const map = clrMapOf(kid(mEl, 'p:clrMap')) ?? { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
      const part: Part = { path: mPath, rels: mRels, root: mRoot, cc: { theme, map } };
      master = { part, phs: collectPhs(mRoot), txStyles: kid(mEl, 'p:txStyles'), theme };
      masterCache.set(mPath, master);
    }
    const theme = master?.theme ?? ctx.theme;
    const mMap = master?.part.cc.map ?? { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
    const lEl = lRoot?.c.find(c => c.n === 'p:sldLayout');
    const lMap = clrMapOf(kid(kid(lEl, 'p:clrMapOvr'), 'a:overrideClrMapping')) ?? mMap;
    const sMap = clrMapOf(kid(kid(sld, 'p:clrMapOvr'), 'a:overrideClrMapping')) ?? lMap;
    const layoutPart: Part | undefined = lRoot && lPath ? { path: lPath, rels: lRels, root: lRoot, cc: { theme, map: lMap } } : undefined;
    const slidePart: Part = { path: sPath, rels: sRels, root: sRoot, cc: { theme, map: sMap } };
    ctx.theme = theme;
    ctx.master = master ? { part: master.part, phs: master.phs, txStyles: master.txStyles } : undefined;
    ctx.layout = layoutPart ? { part: layoutPart, phs: collectPhs(lRoot!) } : undefined;
    ctx.slideNo = slideNo;

    const page = doc.addPage([W, H]);
    await drawBackground(ctx, page, [slidePart, ...(layoutPart ? [layoutPart] : []), ...(master ? [master.part] : [])], W, H);
    const base: M = S(1 / EMU, 1 / EMU);
    const showMaster = sld?.a.showMasterSp !== '0';
    if (showMaster) {
      if (master && lEl?.a.showMasterSp !== '0') { const t = desc(master.part.root, 'p:spTree')[0]; if (t) await drawTree(ctx, page, t, base, { part: master.part, isSlide: false }); }
      if (layoutPart) { const t = desc(layoutPart.root, 'p:spTree')[0]; if (t) await drawTree(ctx, page, t, base, { part: layoutPart, isSlide: false }); }
    }
    const tree = desc(sRoot, 'p:spTree')[0];
    if (tree) await drawTree(ctx, page, tree, base, { part: slidePart, isSlide: true });
  }
  if (!doc.getPageCount()) throw new Error('ไม่พบสไลด์ในไฟล์ PowerPoint');
  doc.setCreator('QS PDF Studio');
  fonts.prune();
  return await doc.save();
}
