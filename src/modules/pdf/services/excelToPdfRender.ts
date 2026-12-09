/**
 * Excel (.xlsx) → PDF แบบ "เหมือนที่พิมพ์จาก Excel" — อ่านโครงสร้างจริงของไฟล์ (ไม่ใช่แค่ค่าในเซลล์):
 * ความกว้างคอลัมน์/ความสูงแถว, เซลล์ผสาน, เส้นขอบทุกแบบ, สีพื้น, ฟอนต์ (ขนาด/หนา/เอียง/ขีดเส้นใต้/สี),
 * การจัดแนวแนวนอน/แนวตั้ง, ตัดบรรทัด, ย่อให้พอดี, ข้อความล้นไปเซลล์ว่างข้างเคียง, รูปแบบตัวเลข/วันที่ (รวม พ.ศ.),
 * ขอบเขตการพิมพ์ (Print Area), ขนาดกระดาษ/แนวกระดาษ/ระยะขอบ, Fit to page / Scale, จัดกึ่งกลาง, ตัวแบ่งหน้า,
 * เส้นตาราง (เมื่อตั้งให้พิมพ์), หัว/ท้ายกระดาษ, รูปภาพ (โลโก้) และทุกชีตที่ไม่ซ่อน
 * ฟอนต์: ใช้ Sarabun ตัวเดียว (ตัวหนาด้วยเส้นขอบ, ตัวเอียงด้วยการเอียง) ปรับขนาดตามขนาดที่ "มองเห็น" ของฟอนต์ต้นฉบับ
 */
import JSZip from 'jszip';
import {
  PDFDocument, rgb, degrees, pushGraphicsState, popGraphicsState, setTextRenderingMode, TextRenderingMode, setLineWidth,
  setStrokingColor, rectangle, clip, endPath, type Color, type PDFFont, type PDFPage, type PDFImage,
} from 'pdf-lib';

// ============================================================================
// XML เล็ก ๆ (ใช้ regex ให้ทำงานได้ทั้งเบราว์เซอร์และ Node)
// ============================================================================
const decodeXml = (s: string) => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
  .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
  .replace(/&amp;/g, '&');

function attrs(tag: string | undefined): Record<string, string> {
  const out: Record<string, string> = {};
  if (!tag) return out;
  // ชื่อแอตทริบิวต์มีขีดได้ (ODS: style-name, column-width, font-size…) — ตัด namespace ออก ยกเว้น r:
  for (const m of tag.matchAll(/(?:^|\s)([\w:.-]+)\s*=\s*"([^"]*)"/g)) out[m[1].replace(/^[\w.-]+:/, m[1].startsWith('r:') ? 'r:' : '')] = decodeXml(m[2]);
  return out;
}
/** แท็กเปิด (รวมแบบปิดในตัว) ทั้งหมดชื่อ name */
const tagsOf = (xml: string, name: string) => xml.match(new RegExp(`<${name}\\b[^>]*?/?>`, 'g')) ?? [];
/** บล็อก <name ...>...</name> หรือ <name .../> */
const blocksOf = (xml: string, name: string) => xml.match(new RegExp(`<${name}\\b(?:[^>]*?/>|[^>]*?>[\\s\\S]*?</${name}>)`, 'g')) ?? [];
const firstBlock = (xml: string, name: string) => blocksOf(xml, name)[0] ?? '';
/** ข้อความใน <t> (ไม่นับคำอ่าน <rPh>) */
const textOf = (xml: string) => [...xml.replace(/<rPh\b[\s\S]*?<\/rPh>/g, '').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m => decodeXml(m[1])).join('');

const colToIndex = (letters: string) => [...letters.toUpperCase()].reduce((n, c) => n * 26 + (c.charCodeAt(0) - 64), 0) - 1;
function parseRef(ref: string): { c: number; r: number } | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref.trim());
  return m ? { c: colToIndex(m[1]), r: parseInt(m[2], 10) - 1 } : null;
}
function parseRange(ref: string): { c0: number; r0: number; c1: number; r1: number } | null {
  const [a, b] = ref.replace(/^.*!/, '').split(':');
  const p = parseRef(a);
  const q = parseRef(b ?? a);
  if (!p || !q) return null;
  return { c0: Math.min(p.c, q.c), r0: Math.min(p.r, q.r), c1: Math.max(p.c, q.c), r1: Math.max(p.r, q.r) };
}

// ============================================================================
// สี (rgb / theme + tint / indexed)
// ============================================================================
type RGB = [number, number, number];
const INDEXED: string[] = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];
const hexToRgb = (h: string): RGB => [parseInt(h.slice(0, 2), 16) / 255, parseInt(h.slice(2, 4), 16) / 255, parseInt(h.slice(4, 6), 16) / 255];

function applyTint([r, g, b]: RGB, tint: number): RGB {
  if (!tint) return [r, g, b];
  // HSL lightness ตามสเปก Office
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
    h /= 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1; if (t > 1) t -= 1;
    if (t < 1 / 6) return p + (q - p) * 6 * t;
    if (t < 1 / 2) return q;
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
    return p;
  };
  if (s === 0) return [l, l, l];
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  return [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)];
}

function resolveColor(tag: string | undefined, theme: string[], fallback: RGB | null): RGB | null {
  if (!tag) return fallback;
  const a = attrs(tag);
  let c: RGB | null = null;
  if (a.rgb && a.rgb.length >= 6) c = hexToRgb(a.rgb.slice(-6));
  else if (a.theme !== undefined) {
    const t = parseInt(a.theme, 10);
    // ลำดับ theme ของ Excel: 0=lt1 1=dk1 2=lt2 3=dk2 4..9=accent1..6 10=hlink 11=folHlink
    const map = [1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11];
    const hex = theme[map[t] ?? t];
    if (hex) c = hexToRgb(hex);
  } else if (a.indexed !== undefined) {
    const i = parseInt(a.indexed, 10);
    if (i === 64) c = [0, 0, 0];
    else if (i === 65) c = [1, 1, 1];
    else if (INDEXED[i]) c = hexToRgb(INDEXED[i]);
  } else if (a.auto === '1') c = [0, 0, 0];
  if (!c) return fallback;
  return a.tint ? applyTint(c, parseFloat(a.tint)) : c;
}

// ============================================================================
// สไตล์
// ============================================================================
interface FontStyle { name: string; size: number; bold: boolean; italic: boolean; underline: boolean; strike: boolean; color: RGB }
type BorderSide = { style: string; color: RGB } | null;
interface CellStyle {
  font: FontStyle;
  fill: RGB | null;
  border: { left: BorderSide; right: BorderSide; top: BorderSide; bottom: BorderSide };
  numFmt: string;
  hAlign: string; vAlign: string; wrap: boolean; shrink: boolean; indent: number; rotation: number;
}

const BUILTIN_FMT: Record<number, string> = {
  0: 'General', 1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  14: 'd/m/yyyy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss', 22: 'd/m/yyyy h:mm',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)', 42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)', 44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0', 49: '@',
  // วันที่แบบไทย (ไฟล์ภาษาไทย)
  59: 't0', 60: 't0.00', 61: 't#,##0', 62: 't#,##0.00', 67: 't0%', 68: 't0.00%', 69: 't# ?/?', 70: 't# ??/??',
  71: 'd/m/bbbb', 72: 'd-mmm-bb', 73: 'd-mmm', 74: 'mmm-bb', 75: 'h:mm', 76: 'h:mm:ss', 77: 'd/m/bbbb h:mm', 78: 'mm:ss', 79: '[h]:mm:ss', 80: 'mm:ss.0', 81: 'd/m/bbbb',
};

interface Styles { xfs: CellStyle[]; defaultFont: FontStyle }

function parseStyles(xml: string, theme: string[]): Styles {
  const numFmts = new Map<number, string>();
  for (const t of tagsOf(xml, 'numFmt')) { const a = attrs(t); numFmts.set(parseInt(a.numFmtId, 10), a.formatCode); }
  const fonts: FontStyle[] = blocksOf(firstBlock(xml, 'fonts'), 'font').map(f => {
    const val = (n: string) => { const t = tagsOf(f, n)[0]; return t ? attrs(t).val ?? '1' : undefined; };
    const b = val('b'), i = val('i'), u = val('u'), s = val('strike');
    return {
      name: val('name') ?? 'Calibri', size: parseFloat(val('sz') ?? '11'),
      bold: b !== undefined && b !== '0' && b !== 'false', italic: i !== undefined && i !== '0' && i !== 'false',
      underline: u !== undefined && u !== 'none', strike: s !== undefined && s !== '0',
      color: resolveColor(tagsOf(f, 'color')[0], theme, [0, 0, 0]) ?? [0, 0, 0],
    };
  });
  const fills: (RGB | null)[] = blocksOf(firstBlock(xml, 'fills'), 'fill').map(f => {
    const pf = tagsOf(f, 'patternFill')[0];
    const type = pf ? attrs(pf).patternType : undefined;
    if (!type || type === 'none') {
      // gradient: ใช้สีแรก
      const stop = blocksOf(f, 'stop')[0];
      return stop ? resolveColor(tagsOf(stop, 'color')[0], theme, null) : null;
    }
    if (type === 'gray125' || type === 'gray0625') return null;
    const fg = resolveColor(tagsOf(f, 'fgColor')[0], theme, null);
    if (type === 'solid') return fg ?? resolveColor(tagsOf(f, 'bgColor')[0], theme, null);
    // ลวดลายอื่น ๆ: ผสมสีหน้า/หลังโดยประมาณ
    const bg = resolveColor(tagsOf(f, 'bgColor')[0], theme, [1, 1, 1]) ?? [1, 1, 1];
    return fg ? [(fg[0] + bg[0]) / 2, (fg[1] + bg[1]) / 2, (fg[2] + bg[2]) / 2] : null;
  });
  const borders = blocksOf(firstBlock(xml, 'borders'), 'border').map(b => {
    const side = (n: string): BorderSide => {
      const blk = blocksOf(b, n)[0];
      if (!blk) return null;
      const st = attrs(tagsOf(blk, n)[0]).style;
      if (!st || st === 'none') return null;
      return { style: st, color: resolveColor(tagsOf(blk, 'color')[0], theme, [0, 0, 0]) ?? [0, 0, 0] };
    };
    return { left: side('left') ?? side('start'), right: side('right') ?? side('end'), top: side('top'), bottom: side('bottom') };
  });
  const xfs: CellStyle[] = blocksOf(firstBlock(xml, 'cellXfs'), 'xf').map(x => {
    const a = attrs(tagsOf(x, 'xf')[0]);
    const al = tagsOf(x, 'alignment')[0];
    const aa = al ? attrs(al) : {};
    const id = parseInt(a.numFmtId ?? '0', 10);
    return {
      font: fonts[parseInt(a.fontId ?? '0', 10)] ?? fonts[0],
      fill: fills[parseInt(a.fillId ?? '0', 10)] ?? null,
      border: borders[parseInt(a.borderId ?? '0', 10)] ?? { left: null, right: null, top: null, bottom: null },
      numFmt: numFmts.get(id) ?? BUILTIN_FMT[id] ?? 'General',
      hAlign: aa.horizontal ?? 'general', vAlign: aa.vertical ?? 'bottom',
      wrap: aa.wrapText === '1' || aa.wrapText === 'true', shrink: aa.shrinkToFit === '1' || aa.shrinkToFit === 'true',
      indent: parseInt(aa.indent ?? '0', 10), rotation: parseInt(aa.textRotation ?? '0', 10),
    };
  });
  const defaultFont = fonts[0] ?? { name: 'Calibri', size: 11, bold: false, italic: false, underline: false, strike: false, color: [0, 0, 0] };
  if (!xfs.length) xfs.push({ font: defaultFont, fill: null, border: { left: null, right: null, top: null, bottom: null }, numFmt: 'General', hAlign: 'general', vAlign: 'bottom', wrap: false, shrink: false, indent: 0, rotation: 0 });
  return { xfs, defaultFont };
}

// ============================================================================
// รูปแบบตัวเลข / วันที่
// ============================================================================
const TH_MONTHS = ['มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน', 'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'];
const TH_MON = ['ม.ค.', 'ก.พ.', 'มี.ค.', 'เม.ย.', 'พ.ค.', 'มิ.ย.', 'ก.ค.', 'ส.ค.', 'ก.ย.', 'ต.ค.', 'พ.ย.', 'ธ.ค.'];
const EN_MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const TH_DAYS = ['อาทิตย์', 'จันทร์', 'อังคาร', 'พุธ', 'พฤหัสบดี', 'ศุกร์', 'เสาร์'];
const EN_DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

/** แบ่งส่วนรูปแบบด้วย ; (ไม่นับใน "…" หรือหลัง \) */
function splitSections(fmt: string): string[] {
  const out: string[] = [];
  let cur = '', q = false;
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i];
    if (ch === '"') q = !q;
    if (ch === '\\' && !q) { cur += ch + (fmt[i + 1] ?? ''); i++; continue; }
    if (ch === ';' && !q) { out.push(cur); cur = ''; continue; }
    cur += ch;
  }
  out.push(cur);
  return out;
}

/** ตัดส่วนควบคุม: [สี] [เงื่อนไข] [$สัญลักษณ์-ภาษา] _x *x — คืนส่วนที่เหลือ + ข้อมูลภาษา */
function cleanSection(sec: string): { body: string; thai: boolean; buddhist: boolean } {
  let thai = false, buddhist = false;
  let body = sec.replace(/\[\$([^\]-]*)-?([0-9A-Fa-f]*)\]/g, (_m, sym: string, code: string) => {
    const c = code.toUpperCase();
    if (c.endsWith('41E') || c.startsWith('D07') || c.startsWith('107') || c.includes('07041E')) thai = true;
    if (/^(D|1)07/.test(c) || c.endsWith('07041E')) buddhist = true;
    return sym ? `"${sym}"` : '';
  });
  if (/\[\$-th-TH\]|\[\$-TH\]/i.test(sec)) thai = true;
  body = body.replace(/\[(?:Red|Black|Blue|Green|Cyan|Magenta|Yellow|White|Color\s*\d+|[<>=]+[-\d.]+)\]/gi, '');
  return { body, thai, buddhist };
}

const isDateFormat = (body: string) => {
  const stripped = body.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
  return /[dmyhsb]/i.test(stripped) && !/[#0?]/.test(stripped.replace(/\.0+/g, ''));
};

function excelSerialToDate(serial: number): Date {
  const ms = Math.round((serial - 25569) * 86400 * 1000); // 1970-01-01 = 25569
  return new Date(ms);
}

function formatDate(serial: number, body: string, thai: boolean, buddhist: boolean): string {
  const d = excelSerialToDate(serial);
  const Y = d.getUTCFullYear(), M = d.getUTCMonth(), D = d.getUTCDate(), wd = d.getUTCDay();
  const h = d.getUTCHours(), mi = d.getUTCMinutes(), s = d.getUTCSeconds();
  const ampm = /AM\/PM|A\/P/i.test(body);
  let out = '';
  const toks = body.match(/"[^"]*"|\\.|yyyy|yy|bbbb|bb|e+|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM\/PM|A\/P|\[h+\]|\[m+\]|\[s+\]|./gi) ?? [];
  let lastWasHour = false;
  toks.forEach((t, i) => {
    const lower = t.toLowerCase();
    const yearBE = (y: number) => (buddhist ? y + 543 : y);
    if (t.startsWith('"')) { out += t.slice(1, -1); return; }
    if (t.startsWith('\\')) { out += t.slice(1); return; }
    switch (lower) {
      case 'yyyy': out += String(yearBE(Y)); break;
      case 'yy': out += String(yearBE(Y)).slice(-2); break;
      case 'bbbb': out += String(Y + 543); break;
      case 'bb': out += String(Y + 543).slice(-2); break;
      case 'mmmmm': out += (thai ? TH_MONTHS : EN_MONTHS)[M][0]; break;
      case 'mmmm': out += (thai ? TH_MONTHS : EN_MONTHS)[M]; break;
      case 'mmm': out += thai ? TH_MON[M] : EN_MONTHS[M].slice(0, 3); break;
      case 'mm': case 'm': {
        // m หลัง h หรือก่อน s = นาที
        const next = toks.slice(i + 1).find(x => /[a-z]/i.test(x) && !x.startsWith('"'));
        const isMin = lastWasHour || (next && /^s/i.test(next));
        const v = isMin ? mi : M + 1;
        out += lower === 'mm' ? String(v).padStart(2, '0') : String(v);
        break;
      }
      case 'dddd': out += (thai ? TH_DAYS : EN_DAYS)[wd]; break;
      case 'ddd': out += thai ? TH_DAYS[wd] : EN_DAYS[wd].slice(0, 3); break;
      case 'dd': out += String(D).padStart(2, '0'); break;
      case 'd': out += String(D); break;
      case 'hh': out += String(ampm ? ((h + 11) % 12) + 1 : h).padStart(2, '0'); break;
      case 'h': out += String(ampm ? ((h + 11) % 12) + 1 : h); break;
      case 'ss': out += String(s).padStart(2, '0'); break;
      case 's': out += String(s); break;
      case 'am/pm': out += h < 12 ? 'AM' : 'PM'; break;
      case 'a/p': out += h < 12 ? 'A' : 'P'; break;
      default:
        if (/^\[h+\]$/i.test(t)) out += String(Math.floor(serial * 24));
        else if (/^\[m+\]$/i.test(t)) out += String(Math.floor(serial * 1440));
        else if (/^\[s+\]$/i.test(t)) out += String(Math.floor(serial * 86400));
        else if (/^e+$/i.test(t)) out += String(Y + 543);
        else out += t;
    }
    if (/^h/i.test(t) || /^\[h/i.test(t)) lastWasHour = true;
    else if (/[a-z]/i.test(t)) lastWasHour = false;
  });
  return out;
}

function generalNumber(v: number): string {
  if (!Number.isFinite(v)) return String(v);
  if (v === 0) return '0';
  const a = Math.abs(v);
  if (a >= 1e11 || a < 1e-9) return v.toExponential(5).replace(/\.?0+e/, 'E').replace('E+', 'E+').toUpperCase();
  let s = v.toPrecision(11);
  if (s.includes('.')) s = s.replace(/\.?0+$/, '');
  return s;
}

function formatNumberBody(v: number, body: string): string {
  // ส่วนข้อความตายตัว / เติมช่องว่าง
  const lit = (s: string) => s.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_./g, ' ').replace(/\*./g, '');
  const m = /[#0?,.]*[#0?](?:[#0?,.]*)(?:E[+-][0#]+)?%?/i.exec(body.replace(/"[^"]*"/g, s => '\u0001'.repeat(s.length)));
  if (!m) return lit(body);
  const pat = body.slice(m.index, m.index + m[0].length);
  const before = lit(body.slice(0, m.index)), after = lit(body.slice(m.index + m[0].length));
  let val = v;
  const percent = (body.replace(/"[^"]*"/g, '').match(/%/g) ?? []).length;
  for (let i = 0; i < percent; i++) val *= 100;
  if (/E[+-]/i.test(pat)) {
    const dec = (pat.split(/E/i)[0].split('.')[1] ?? '').replace(/[^0#?]/g, '').length;
    return before + val.toExponential(dec).toUpperCase().replace(/E([+-])(\d)$/, 'E$10$2') + after;
  }
  // ตัวคั่นท้าย (,) = หารพัน
  const p = pat.replace(/%/g, '');
  const trailingCommas = /(,+)(?=[^#0?]*$)/.exec(p.split('.')[0]);
  if (trailingCommas && !/[#0?]/.test(p.split('.')[0].slice(trailingCommas.index + trailingCommas[1].length))) {
    val /= 1000 ** trailingCommas[1].length;
  }
  const [intPat, decPat = ''] = p.split('.');
  const decDigits = decPat.replace(/[^0#?]/g, '');
  const minDec = (decDigits.match(/0/g) ?? []).length;
  const maxDec = decDigits.length;
  const thousands = /[#0?],[#0?]/.test(intPat);
  const minInt = (intPat.replace(/[^0]/g, '')).length;
  let s = Math.abs(val).toFixed(maxDec);
  let [ip, dp = ''] = s.split('.');
  // ทศนิยม # ตัดศูนย์ท้าย
  while (dp.length > minDec && dp.endsWith('0')) dp = dp.slice(0, -1);
  if (ip === '0' && minInt === 0) ip = '';
  ip = ip.padStart(minInt, '0');
  if (thousands) ip = ip.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  s = ip + (maxDec ? (dp.length ? '.' + dp : minDec ? '.' : '') : '');
  if (s.endsWith('.') && !decPat.includes('0')) s = s.slice(0, -1);
  return before + s + '%'.repeat(percent) + after;
}

/** จัดรูปแบบค่าตัวเลขตาม format code ของ Excel */
export function formatCellNumber(v: number, fmt: string): string {
  if (!fmt || /^general$/i.test(fmt.trim())) return generalNumber(v);
  const sections = splitSections(fmt);
  let sec = sections[0];
  let neg = false;
  if (v < 0 && sections.length >= 2 && sections[1] !== '') { sec = sections[1]; neg = true; }
  else if (v === 0 && sections.length >= 3) sec = sections[2];
  const { body, thai, buddhist } = cleanSection(sec);
  if (isDateFormat(body)) return formatDate(v, body, thai, buddhist);
  if (/^general$/i.test(body.trim())) return (v < 0 && !neg ? '-' : '') + generalNumber(Math.abs(v));
  if (!/[#0?]/.test(body.replace(/"[^"]*"/g, ''))) return body.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_./g, ' ').replace(/\*./g, '').replace(/@/g, '').trim();
  // เศษส่วน เช่น "# ?/?", "# ??/??", "# ?/4"
  const fr = /([#0?]+)\s*\/\s*([#0?]+|\d+)/.exec(body.replace(/"[^"]*"/g, ''));
  if (fr) {
    const a = Math.abs(v), whole = /[#0]\s+[#0?]+\s*\//.test(body) ? Math.floor(a) : 0;
    const frac = a - whole;
    let num = 0, den = 1;
    if (/^\d+$/.test(fr[2])) { den = parseInt(fr[2], 10); num = Math.round(frac * den); }
    else {
      const maxDen = 10 ** fr[2].length - 1;
      let best = Infinity;
      for (let d = 1; d <= maxDen; d++) { const n = Math.round(frac * d); const e = Math.abs(frac - n / d); if (e < best - 1e-12) { best = e; num = n; den = d; } }
    }
    const sign = v < 0 ? '-' : '';
    if (num === 0) return sign + String(whole);
    if (num === den) return sign + String(whole + 1);
    return sign + (whole ? `${whole} ` : '') + `${num}/${den}`;
  }
  const out = formatNumberBody(neg ? Math.abs(v) : Math.abs(v), body);
  return (v < 0 && !neg ? '-' : '') + out;
}
function formatCellText(v: string, fmt: string): string {
  const sections = splitSections(fmt);
  const sec = sections[3] ?? (sections.length === 1 && sections[0].includes('@') ? sections[0] : null);
  if (!sec) return v;
  const { body } = cleanSection(sec);
  return body.replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1').replace(/_./g, ' ').replace(/\*./g, '').replace(/@/g, v);
}

// ============================================================================
// แบบจำลองชีต
// ============================================================================
interface Cell { r: number; c: number; text: string; isNum: boolean; isBool: boolean; isErr: boolean; style: CellStyle }
interface Anchor { c: number; cOff: number; r: number; rOff: number }
interface SheetImage { from: Anchor; to?: Anchor; ext?: { w: number; h: number }; abs?: { x: number; y: number }; bytes: Uint8Array; png: boolean }
interface SheetModel {
  name: string;
  cells: Map<string, Cell>;
  colW: (c: number) => number; // pt
  rowH: (r: number) => number; // pt
  /** แถวที่ไม่ได้กำหนดความสูงเอง (Excel ปรับสูงอัตโนมัติตามข้อความที่ตัดบรรทัด) */
  rowAuto: (r: number) => boolean;
  merges: { c0: number; r0: number; c1: number; r1: number }[];
  range: { c0: number; r0: number; c1: number; r1: number } | null;
  page: { w: number; h: number; ml: number; mr: number; mt: number; mb: number; mh: number; mf: number; scale: number; fit: { w: number; h: number } | null; hCenter: boolean; vCenter: boolean; grid: boolean; downThenOver: boolean };
  rowBreaks: Set<number>; colBreaks: Set<number>;
  header: string; footer: string;
  images: SheetImage[];
  styleOfEmpty: (r: number, c: number) => CellStyle | null;
}

const PAPER: Record<number, [number, number]> = {
  1: [612, 792], 3: [792, 1224], 5: [612, 1008], 7: [522, 756], 8: [842, 1191], 9: [595.28, 841.89], 11: [420, 595], 12: [729, 1032], 13: [516, 729], 14: [612, 936],
};

/** ความกว้างตัวเลขมากสุด (px) ของฟอนต์ปกติ — ใช้แปลงหน่วยความกว้างคอลัมน์ */
function maxDigitWidth(font: FontStyle): number {
  const n = font.name.toLowerCase();
  const sz = font.size;
  const ratio = /angsana|cordia|browallia|th ?sarabun|eucrosia|jasmine|lily|iris|freesia|kodchiang|dillenia/.test(n) ? 0.38
    : /calibri/.test(n) ? 0.636 : /tahoma|verdana/.test(n) ? 0.70 : /arial|helvetica|sarabun/.test(n) ? 0.70 : /times/.test(n) ? 0.64 : /cambria/.test(n) ? 0.66 : 0.66;
  return Math.max(4, Math.round(sz * ratio * (96 / 72)));
}
/** ขนาดที่ "มองเห็น" เมื่อแทนด้วย Sarabun (ฟอนต์ไทยตระกูล UPC/TH ตัวเล็กกว่ามากที่ pt เดียวกัน) */
function visualScale(name: string): number {
  const n = name.toLowerCase();
  if (/angsana|cordia|browallia|th ?sarabun|eucrosia|jasmine|lily|iris|freesia|kodchiang|dillenia|th ?niramit|th ?k2d|th ?chakra/.test(n)) return 0.68;
  if (/calibri/.test(n)) return 0.9;
  if (/cambria|times/.test(n)) return 0.88;
  return 0.92;
}

async function parseSheet(zip: JSZip, path: string, name: string, sheetIndex: number, ctx: {
  shared: string[]; styles: Styles; printAreas: Map<number, string>; workbookRels: Map<string, string>;
}): Promise<SheetModel> {
  const xml = await zip.file(path)!.async('text');
  const { styles } = ctx;
  const mdw = maxDigitWidth(styles.defaultFont);
  const widthToPt = (w: number) => Math.trunc(((256 * w + Math.trunc(128 / mdw)) / 256) * mdw) * 0.75;

  // คอลัมน์
  const fmtPr = attrs(tagsOf(xml, 'sheetFormatPr')[0] ?? '');
  const defColW = fmtPr.defaultColWidth ? parseFloat(fmtPr.defaultColWidth) : (parseFloat(fmtPr.baseColWidth ?? '8') + Math.round((5 / mdw) * 100) / 100);
  const defRowH = fmtPr.defaultRowHeight ? parseFloat(fmtPr.defaultRowHeight) : styles.defaultFont.size * 1.36;
  const colDefs: { min: number; max: number; w: number; hidden: boolean; style: number | null }[] = tagsOf(firstBlock(xml, 'cols'), 'col').map(t => {
    const a = attrs(t);
    return { min: parseInt(a.min, 10) - 1, max: parseInt(a.max, 10) - 1, w: a.width ? parseFloat(a.width) : defColW, hidden: a.hidden === '1' || a.hidden === 'true', style: a.style ? parseInt(a.style, 10) : null };
  });
  const colDef = (c: number) => colDefs.find(d => c >= d.min && c <= d.max);
  const colWCache = new Map<number, number>();
  const colW = (c: number) => {
    let v = colWCache.get(c);
    if (v === undefined) { const d = colDef(c); v = d?.hidden ? 0 : widthToPt(d ? d.w : defColW); colWCache.set(c, v); }
    return v;
  };

  // แถว + เซลล์
  const rowH = new Map<number, number>();
  const customRows = new Set<number>();
  const rowStyle = new Map<number, number>();
  const cells = new Map<string, Cell>();
  for (const rowBlk of blocksOf(firstBlock(xml, 'sheetData'), 'row')) {
    const ra = attrs(tagsOf(rowBlk, 'row')[0]);
    const r = parseInt(ra.r, 10) - 1;
    if (ra.customHeight === '1' || ra.customHeight === 'true') customRows.add(r);
    if (ra.hidden === '1' || ra.hidden === 'true') rowH.set(r, 0);
    else if (ra.ht) rowH.set(r, parseFloat(ra.ht));
    if (ra.s && (ra.customFormat === '1' || ra.customFormat === 'true')) rowStyle.set(r, parseInt(ra.s, 10));
    let nextC = 0;
    for (const cBlk of blocksOf(rowBlk, 'c')) {
      const ca = attrs(tagsOf(cBlk, 'c')[0]);
      const pos = ca.r ? parseRef(ca.r) : { c: nextC, r };
      if (!pos) continue;
      nextC = pos.c + 1;
      const style = styles.xfs[parseInt(ca.s ?? '0', 10)] ?? styles.xfs[0];
      const t = ca.t ?? 'n';
      const vM = /<v>([\s\S]*?)<\/v>/.exec(cBlk);
      const raw = vM ? decodeXml(vM[1]) : '';
      let text = '', isNum = false, isBool = false, isErr = false;
      if (t === 's') text = ctx.shared[parseInt(raw, 10)] ?? '';
      else if (t === 'inlineStr') text = textOf(firstBlock(cBlk, 'is'));
      else if (t === 'str') text = raw;
      else if (t === 'b') { text = raw === '1' ? 'TRUE' : 'FALSE'; isBool = true; }
      else if (t === 'e') { text = raw; isErr = true; }
      else if (raw !== '') {
        const n = parseFloat(raw);
        if (Number.isFinite(n)) { text = formatCellNumber(n, style.numFmt); isNum = true; } else text = raw;
      }
      if (!isNum && !isBool && !isErr && text && style.numFmt.includes('@')) text = formatCellText(text, style.numFmt);
      cells.set(`${pos.r}:${pos.c}`, { r: pos.r, c: pos.c, text, isNum, isBool, isErr, style });
    }
  }

  const merges = tagsOf(firstBlock(xml, 'mergeCells'), 'mergeCell').map(t => parseRange(attrs(t).ref)).filter((x): x is NonNullable<typeof x> => !!x);

  // สไตล์ของเซลล์ว่าง (รับจากแถว/คอลัมน์) — เส้นขอบ/สีพื้นของแบบฟอร์มที่ไม่มีค่า
  const styleOfEmpty = (r: number, c: number): CellStyle | null => {
    const rs = rowStyle.get(r);
    if (rs !== undefined) return styles.xfs[rs] ?? null;
    const cd = colDef(c);
    return cd?.style !== null && cd?.style !== undefined ? styles.xfs[cd.style] ?? null : null;
  };

  // ขอบเขตการพิมพ์
  let range = ctx.printAreas.has(sheetIndex) ? parseRange(ctx.printAreas.get(sheetIndex)!.split(',')[0]) : null;
  if (!range) {
    let c0 = Infinity, r0 = Infinity, c1 = -1, r1 = -1;
    const visible = (s: CellStyle) => !!s.fill || !!(s.border.left || s.border.right || s.border.top || s.border.bottom);
    for (const cell of cells.values()) {
      if (!cell.text && !visible(cell.style)) continue;
      c0 = Math.min(c0, cell.c); r0 = Math.min(r0, cell.r); c1 = Math.max(c1, cell.c); r1 = Math.max(r1, cell.r);
    }
    for (const m of merges) { c0 = Math.min(c0, m.c0); r0 = Math.min(r0, m.r0); c1 = Math.max(c1, m.c1); r1 = Math.max(r1, m.r1); }
    range = c1 >= 0 ? { c0: Math.min(c0, 0) === 0 ? 0 : c0, r0: 0, c1, r1 } : null;
    if (range) { range.c0 = 0; range.r0 = 0; } // Excel พิมพ์ตั้งแต่ A1 ถึงเซลล์สุดท้ายที่ใช้
  }

  // ตั้งค่าหน้า
  const ps = attrs(tagsOf(xml, 'pageSetup')[0] ?? '');
  const pm = attrs(tagsOf(xml, 'pageMargins')[0] ?? '');
  const po = attrs(tagsOf(xml, 'printOptions')[0] ?? '');
  const fitToPage = /fitToPage="(1|true)"/.test(tagsOf(xml, 'pageSetUpPr')[0] ?? '');
  let [pw, ph] = PAPER[parseInt(ps.paperSize ?? '9', 10)] ?? PAPER[9];
  if (ps.orientation === 'landscape') [pw, ph] = [ph, pw];
  const inch = (v: string | undefined, d: number) => (v !== undefined ? parseFloat(v) : d) * 72;
  const page = {
    w: pw, h: ph,
    ml: inch(pm.left, 0.7), mr: inch(pm.right, 0.7), mt: inch(pm.top, 0.75), mb: inch(pm.bottom, 0.75), mh: inch(pm.header, 0.3), mf: inch(pm.footer, 0.3),
    scale: ps.scale ? parseInt(ps.scale, 10) / 100 : 1,
    fit: fitToPage ? { w: ps.fitToWidth !== undefined ? parseInt(ps.fitToWidth, 10) : 1, h: ps.fitToHeight !== undefined ? parseInt(ps.fitToHeight, 10) : 1 } : null,
    hCenter: po.horizontalCentered === '1' || po.horizontalCentered === 'true',
    vCenter: po.verticalCentered === '1' || po.verticalCentered === 'true',
    grid: po.gridLines === '1' || po.gridLines === 'true',
    downThenOver: ps.pageOrder !== 'overThenDown',
  };
  const brks = (blk: string) => new Set(tagsOf(firstBlock(xml, blk), 'brk').map(t => parseInt(attrs(t).id, 10)));
  const hf = firstBlock(xml, 'headerFooter');
  const header = decodeXml((/<oddHeader>([\s\S]*?)<\/oddHeader>/.exec(hf) ?? [])[1] ?? '');
  const footer = decodeXml((/<oddFooter>([\s\S]*?)<\/oddFooter>/.exec(hf) ?? [])[1] ?? '');

  // รูปภาพ (drawing)
  const images: SheetImage[] = [];
  const drawingTag = tagsOf(xml, 'drawing')[0];
  if (drawingTag) {
    const rid = attrs(drawingTag)['r:id'] ?? attrs(drawingTag).id;
    const rels = await readRels(zip, path);
    const drawingPath = rels.get(rid);
    if (drawingPath && zip.file(drawingPath)) {
      const dxml = await zip.file(drawingPath)!.async('text');
      const drels = await readRels(zip, drawingPath);
      const anchorOf = (blk: string, n: string): Anchor | undefined => {
        const b = firstBlock(blk, n);
        if (!b) return undefined;
        const num = (k: string) => parseInt((new RegExp(`<xdr:${k}>(-?\\d+)</xdr:${k}>`).exec(b) ?? [])[1] ?? '0', 10);
        return { c: num('col'), cOff: num('colOff') / 12700, r: num('row'), rOff: num('rowOff') / 12700 };
      };
      for (const blk of [...blocksOf(dxml, 'xdr:twoCellAnchor'), ...blocksOf(dxml, 'xdr:oneCellAnchor'), ...blocksOf(dxml, 'xdr:absoluteAnchor')]) {
        const blip = /<a:blip\b[^>]*r:embed="([^"]+)"/.exec(blk);
        if (!blip) continue;
        const media = drels.get(blip[1]);
        const f = media ? zip.file(media) : null;
        if (!f) continue;
        const bytes = new Uint8Array(await f.async('uint8array'));
        const png = bytes[0] === 0x89 && bytes[1] === 0x50;
        const jpg = bytes[0] === 0xff && bytes[1] === 0xd8;
        if (!png && !jpg) continue;
        const ext = /<xdr:ext\b[^>]*cx="(\d+)"[^>]*cy="(\d+)"/.exec(blk);
        const pos = /<xdr:pos\b[^>]*x="(-?\d+)"[^>]*y="(-?\d+)"/.exec(blk);
        images.push({
          from: anchorOf(blk, 'xdr:from') ?? { c: 0, cOff: 0, r: 0, rOff: 0 },
          to: anchorOf(blk, 'xdr:to'),
          ext: ext ? { w: parseInt(ext[1], 10) / 12700, h: parseInt(ext[2], 10) / 12700 } : undefined,
          abs: blk.startsWith('<xdr:absoluteAnchor') && pos ? { x: parseInt(pos[1], 10) / 12700, y: parseInt(pos[2], 10) / 12700 } : undefined,
          bytes, png,
        });
      }
    }
  }

  return {
    name, cells, colW, rowH: (r: number) => rowH.get(r) ?? defRowH, rowAuto: (r: number) => !customRows.has(r) && rowH.get(r) !== 0, merges, range, page,
    rowBreaks: brks('rowBreaks'), colBreaks: brks('colBreaks'), header, footer, images, styleOfEmpty,
  };
}

async function readRels(zip: JSZip, partPath: string): Promise<Map<string, string>> {
  const dir = partPath.replace(/[^/]+$/, '');
  const relPath = `${dir}_rels/${partPath.slice(dir.length)}.rels`;
  const out = new Map<string, string>();
  const f = zip.file(relPath);
  if (!f) return out;
  const xml = await f.async('text');
  for (const t of tagsOf(xml, 'Relationship')) {
    const a = attrs(t);
    let target = a.Target ?? '';
    if (target.startsWith('/')) target = target.slice(1);
    else {
      const parts = (dir + target).split('/');
      const norm: string[] = [];
      for (const p of parts) { if (p === '..') norm.pop(); else if (p !== '.' && p !== '') norm.push(p); }
      target = norm.join('/');
    }
    out.set(a.Id, target);
  }
  return out;
}

// ============================================================================
// วาด
// ============================================================================
/** supported = ตัวอักษรที่ฟอนต์มีรูป (ตัวอื่น เช่น อีโมจิ ตัดออก แทนที่จะเป็นกล่องสี่เหลี่ยม) */
interface Fonts { regular: PDFFont; supported: Set<number> }
const measure = (f: PDFFont, s: string, size: number) => { try { return f.widthOfTextAtSize(s, size); } catch { return s.length * size * 0.5; } };
const toColor = (c: RGB): Color => rgb(Math.min(1, Math.max(0, c[0])), Math.min(1, Math.max(0, c[1])), Math.min(1, Math.max(0, c[2])));

function drawStyledText(page: PDFPage, font: PDFFont, s: string, x: number, y: number, size: number, f: FontStyle, clipBox: [number, number, number, number] | null) {
  if (!s) return;
  const color = toColor(f.color);
  if (clipBox) page.pushOperators(pushGraphicsState(), rectangle(clipBox[0], clipBox[1], clipBox[2] - clipBox[0], clipBox[3] - clipBox[1]), clip(), endPath());
  if (f.bold) page.pushOperators(pushGraphicsState(), setTextRenderingMode(TextRenderingMode.FillAndOutline), setLineWidth(size * 0.035), setStrokingColor(color));
  try { page.drawText(s, { x, y, size, font, color, ySkew: f.italic ? degrees(12) : undefined }); } catch { /* ตัวที่ฟอนต์ไม่มี */ }
  if (f.bold) page.pushOperators(popGraphicsState());
  const w = measure(font, s, size);
  if (f.underline) page.drawLine({ start: { x, y: y - size * 0.12 }, end: { x: x + w, y: y - size * 0.12 }, thickness: Math.max(0.4, size * 0.05), color });
  if (f.strike) page.drawLine({ start: { x, y: y + size * 0.3 }, end: { x: x + w, y: y + size * 0.3 }, thickness: Math.max(0.4, size * 0.05), color });
  if (clipBox) page.pushOperators(popGraphicsState());
}

function wrapLines(font: PDFFont, text: string, size: number, maxW: number): string[] {
  const out: string[] = [];
  for (const para of text.split(/\r?\n/)) {
    let words: string[];
    try { words = [...new (Intl as any).Segmenter('th', { granularity: 'word' }).segment(para)].map((x: any) => x.segment); }
    catch { words = para.split(/(\s+)/); }
    let cur = '';
    for (const w of words) {
      const cand = cur + w;
      if (measure(font, cand.trimEnd(), size) <= maxW || !cur.trim()) cur = cand;
      else { out.push(cur.trimEnd()); cur = w.trimStart(); }
    }
    out.push(cur.trimEnd());
  }
  return out;
}

function borderDash(style: string): { w: number; dash?: number[]; double?: boolean } {
  switch (style) {
    case 'hair': return { w: 0.25 };
    case 'thin': return { w: 0.5 };
    case 'medium': return { w: 1.1 };
    case 'thick': return { w: 1.7 };
    case 'double': return { w: 0.45, double: true };
    case 'dotted': return { w: 0.5, dash: [0.6, 1.4] };
    case 'dashed': return { w: 0.5, dash: [2.4, 1.6] };
    case 'mediumDashed': return { w: 1.1, dash: [3.6, 2] };
    case 'dashDot': case 'slantDashDot': return { w: 0.5, dash: [2.4, 1.2, 0.6, 1.2] };
    case 'mediumDashDot': return { w: 1.1, dash: [3.6, 1.6, 1, 1.6] };
    case 'dashDotDot': return { w: 0.5, dash: [2.4, 1, 0.6, 1, 0.6, 1] };
    case 'mediumDashDotDot': return { w: 1.1, dash: [3.6, 1.2, 1, 1.2, 1, 1.2] };
    default: return { w: 0.5 };
  }
}

function headerFooterParts(src: string, vars: { page: number; pages: number; sheet: string; file: string }): { L: string; C: string; R: string; size: number } {
  const out: Record<'L' | 'C' | 'R', string> = { L: '', C: '', R: '' };
  let sec: 'L' | 'C' | 'R' = 'C';
  let size = 10;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (ch !== '&') { out[sec] += ch; continue; }
    const n = src[i + 1];
    if (n === 'L' || n === 'C' || n === 'R') { sec = n; i++; continue; }
    if (n === 'P') { out[sec] += String(vars.page); i++; continue; }
    if (n === 'N') { out[sec] += String(vars.pages); i++; continue; }
    if (n === 'A') { out[sec] += vars.sheet; i++; continue; }
    if (n === 'F') { out[sec] += vars.file; i++; continue; }
    if (n === 'D') { out[sec] += new Date().toLocaleDateString('th-TH'); i++; continue; }
    if (n === 'T') { out[sec] += new Date().toLocaleTimeString('th-TH', { hour: '2-digit', minute: '2-digit' }); i++; continue; }
    if (n === '&') { out[sec] += '&'; i++; continue; }
    if (n === '"') { const e = src.indexOf('"', i + 2); i = e < 0 ? src.length : e; continue; }
    const num = /^\d+/.exec(src.slice(i + 1));
    if (num) { size = parseInt(num[0], 10); i += num[0].length; continue; }
    i++; // รหัสรูปแบบอื่น (&B &I &U &K… ) ข้าม
    if (n === 'K') i += 6;
  }
  return { ...out, size };
}

interface PageSlice { r0: number; r1: number; c0: number; c1: number }

async function renderSheet(doc: PDFDocument, fonts: Fonts, sh: SheetModel, fileName: string, pageCounter: { n: number }, pagesOut: { page: PDFPage; sheet: SheetModel; footerDraw: (total: number) => void }[]) {
  if (!sh.range) return;
  const { c0, r0, c1, r1 } = sh.range;
  const P = sh.page;
  const printW = P.w - P.ml - P.mr, printH = P.h - P.mt - P.mb;
  // ปรับความสูงแถวอัตโนมัติ: เซลล์ที่ตัดบรรทัดในแถวที่ไม่ได้ตั้งความสูงเอง ให้สูงพอทุกบรรทัด (เหมือน Excel AutoFit)
  {
    const baseRowH = sh.rowH;
    const grown = new Map<number, number>();
    for (const cell of sh.cells.values()) {
      if (!cell.style.wrap || !cell.text || !sh.rowAuto(cell.r)) continue;
      if (sh.merges.some(m => cell.r >= m.r0 && cell.r <= m.r1 && cell.c >= m.c0 && cell.c <= m.c1)) continue;
      const f = cell.style.font;
      const size = f.size * visualScale(f.name);
      const lines = wrapLines(fonts.regular, cell.text, size, Math.max(4, sh.colW(cell.c) - 3.2));
      const lineH = f.size * (/angsana|cordia|browallia|th ?sarabun/i.test(f.name) ? 1.4 : 1.22);
      const need = lines.length * lineH + 2;
      if (need > Math.max(grown.get(cell.r) ?? 0, baseRowH(cell.r))) grown.set(cell.r, need);
    }
    if (grown.size) sh = { ...sh, rowH: (r: number) => grown.get(r) ?? baseRowH(r) };
  }
  let contentW = 0; for (let c = c0; c <= c1; c++) contentW += sh.colW(c);
  let contentH = 0; for (let r = r0; r <= r1; r++) contentH += sh.rowH(r);
  if (contentW <= 0 || contentH <= 0) return;
  let scale = P.scale;
  if (P.fit) {
    const sw = P.fit.w > 0 ? (printW * P.fit.w) / contentW : Infinity;
    const shh = P.fit.h > 0 ? (printH * P.fit.h) / contentH : Infinity;
    scale = Math.min(1, sw, shh);
    if (!Number.isFinite(scale)) scale = 1;
  } else {
    // ไม่ได้ตั้ง "พอดีหน้า": ไม่ให้แบบฟอร์มล้นเป็นหน้าเศษ — ย่อให้พอดีความกว้าง 1 หน้าเสมอ (ไม่ต่ำกว่า 45%)
    // และถ้าสูงเกินหน้าไม่มาก (ย่อแล้วยัง ≥ 70%) ย่อให้จบ 1 หน้า; ตารางยาวจริงยังขึ้นหน้าใหม่ตามปกติ
    const sw = printW / (contentW * scale);
    if (sw < 1) scale *= Math.max(0.45, sw);
    const shh = printH / (contentH * scale);
    if (shh < 1 && scale * shh >= 0.7 * P.scale) scale *= shh;
  }
  scale = Math.max(0.1, Math.min(4, scale));

  // แบ่งหน้า: คอลัมน์และแถว (ตามตัวแบ่งหน้าที่ตั้งไว้ + พื้นที่พิมพ์)
  const splitAxis = (a0: number, a1: number, size: (i: number) => number, avail: number, breaks: Set<number>) => {
    const groups: [number, number][] = [];
    let start = a0, acc = 0;
    for (let i = a0; i <= a1; i++) {
      const s = size(i) * scale;
      if (i > start && (acc + s > avail + 0.01 || breaks.has(i))) { groups.push([start, i - 1]); start = i; acc = 0; }
      acc += s;
    }
    groups.push([start, a1]);
    return groups;
  };
  const colGroups = splitAxis(c0, c1, sh.colW, printW, new Set([...sh.colBreaks].map(b => b)));
  const rowGroups = splitAxis(r0, r1, sh.rowH, printH, new Set([...sh.rowBreaks].map(b => b)));
  const slices: PageSlice[] = [];
  if (P.downThenOver) for (const [cc0, cc1] of colGroups) for (const [rr0, rr1] of rowGroups) slices.push({ r0: rr0, r1: rr1, c0: cc0, c1: cc1 });
  else for (const [rr0, rr1] of rowGroups) for (const [cc0, cc1] of colGroups) slices.push({ r0: rr0, r1: rr1, c0: cc0, c1: cc1 });

  const mergeAt = new Map<string, { c0: number; r0: number; c1: number; r1: number }>();
  const inMerge = new Map<string, { c0: number; r0: number; c1: number; r1: number }>();
  for (const m of sh.merges) {
    mergeAt.set(`${m.r0}:${m.c0}`, m);
    for (let r = m.r0; r <= m.r1; r++) for (let c = m.c0; c <= m.c1; c++) inMerge.set(`${r}:${c}`, m);
  }

  for (const sl of slices) {
    const page = doc.addPage([P.w, P.h]);
    pageCounter.n++;
    const myNo = pageCounter.n;
    // พิกัดคอลัมน์/แถวของหน้า (pt, ก่อนย่อขยาย; y ลงล่าง)
    const xs = new Map<number, number>(); let x = 0;
    for (let c = sl.c0; c <= sl.c1; c++) { xs.set(c, x); x += sh.colW(c); }
    const ys = new Map<number, number>(); let y = 0;
    for (let r = sl.r0; r <= sl.r1; r++) { ys.set(r, y); y += sh.rowH(r); }
    const sliceW = x * scale, sliceH = y * scale;
    const ox = P.ml + (P.hCenter ? Math.max(0, (printW - sliceW) / 2) : 0);
    const oyTop = P.h - P.mt - (P.vCenter ? Math.max(0, (printH - sliceH) / 2) : 0);
    // พิกัดหน้า (หน่วย pt ของ PDF, y ขึ้น)
    const X = (c: number, off = 0) => ox + ((xs.get(c) ?? (c < sl.c0 ? 0 : x)) + off) * scale;
    const Y = (r: number, off = 0) => oyTop - ((ys.get(r) ?? (r < sl.r0 ? 0 : y)) + off) * scale;
    const colEnd = (c: number) => X(c) + sh.colW(c) * scale;
    const rowEnd = (r: number) => Y(r) - sh.rowH(r) * scale;
    // กล่องของเซลล์ (รวมเซลล์ผสาน ตัดที่ขอบหน้า)
    const boxOf = (r: number, c: number) => {
      const m = mergeAt.get(`${r}:${c}`);
      const ce = m ? Math.min(m.c1, sl.c1) : c, re = m ? Math.min(m.r1, sl.r1) : r;
      return { x0: X(c), x1: colEnd(ce), yTop: Y(r), yBot: rowEnd(re) };
    };
    const styleAt = (r: number, c: number): CellStyle | null => sh.cells.get(`${r}:${c}`)?.style ?? sh.styleOfEmpty(r, c);

    // 1) สีพื้น
    for (let r = sl.r0; r <= sl.r1; r++) {
      if (!sh.rowH(r)) continue;
      for (let c = sl.c0; c <= sl.c1; c++) {
        if (!sh.colW(c)) continue;
        const m = inMerge.get(`${r}:${c}`);
        if (m && !(m.r0 === r && m.c0 === c) && !(r === sl.r0 && m.r0 < sl.r0) && !(c === sl.c0 && m.c0 < sl.c0)) continue;
        const st = m ? styleAt(m.r0, m.c0) : styleAt(r, c);
        if (!st?.fill) continue;
        const b = m ? { x0: X(Math.max(m.c0, sl.c0)), x1: colEnd(Math.min(m.c1, sl.c1)), yTop: Y(Math.max(m.r0, sl.r0)), yBot: rowEnd(Math.min(m.r1, sl.r1)) } : boxOf(r, c);
        page.drawRectangle({ x: b.x0, y: b.yBot, width: b.x1 - b.x0, height: b.yTop - b.yBot, color: toColor(st.fill) });
      }
    }
    // 2) เส้นตาราง (เมื่อตั้งให้พิมพ์)
    if (P.grid) {
      const gc = rgb(0.75, 0.75, 0.75);
      for (let c = sl.c0; c <= sl.c1 + 1; c++) { const gx = c <= sl.c1 ? X(c) : colEnd(sl.c1); page.drawLine({ start: { x: gx, y: Y(sl.r0) }, end: { x: gx, y: rowEnd(sl.r1) }, thickness: 0.3, color: gc }); }
      for (let r = sl.r0; r <= sl.r1 + 1; r++) { const gy = r <= sl.r1 ? Y(r) : rowEnd(sl.r1); page.drawLine({ start: { x: X(sl.c0), y: gy }, end: { x: colEnd(sl.c1), y: gy }, thickness: 0.3, color: gc }); }
    }
    // 3) ข้อความ
    const empty = (r: number, c: number) => { const ce = sh.cells.get(`${r}:${c}`); return (!ce || !ce.text) && !inMerge.has(`${r}:${c}`); };
    for (let r = sl.r0; r <= sl.r1; r++) {
      if (!sh.rowH(r)) continue;
      for (let c = sl.c0; c <= sl.c1; c++) {
        if (!sh.colW(c)) continue;
        const cell = sh.cells.get(`${r}:${c}`);
        if (!cell || !cell.text) continue;
        const m = inMerge.get(`${r}:${c}`);
        if (m && !(m.r0 === r && m.c0 === c)) continue;
        const st = cell.style;
        // ตัดตัวอักษรที่ฟอนต์ไม่มี (อีโมจิ ฯลฯ) — วงเล็บที่ว่างเพราะตัดออกหมดก็ตัดด้วย
        const cellText = [...cell.text].filter(ch => /\s/.test(ch) || fonts.supported.has(ch.codePointAt(0)!)).join('')
          .replace(/\(\s*\)/g, '').replace(/ {2,}/g, ' ');
        if (!cellText.trim()) continue;
        const b = boxOf(r, c);
        const f = st.font;
        let size = Math.max(3, f.size * visualScale(f.name) * scale);
        const padX = 1.6 * scale + st.indent * 9 * 0.75 * scale;
        let h = st.hAlign;
        if (h === 'general') h = cell.isNum ? 'right' : cell.isBool || cell.isErr ? 'center' : 'left';
        if (h === 'fill' || h === 'justify' || h === 'distributed') h = h === 'fill' ? 'left' : 'left';
        if (h === 'centerContinuous') h = 'center';
        const cellW = b.x1 - b.x0 - padX * 2;
        let lines: string[];
        if (st.wrap) lines = wrapLines(fonts.regular, cellText, size, Math.max(4, cellW));
        else lines = [cellText.replace(/\r?\n/g, ' ')];
        if (st.shrink && !st.wrap) {
          const w = measure(fonts.regular, lines[0], size);
          if (w > cellW && w > 0) size = Math.max(3, size * (cellW / w));
        }
        // ตัวเลข/วันที่ที่ยาวเกินเซลล์: เกินเล็กน้อย (ฟอนต์ที่ใช้แทนกว้างต่างจากต้นฉบับเล็กน้อย) ย่อให้พอดี
        // เกินมากจริง → ### แบบ Excel
        if (cell.isNum && !st.wrap && !st.shrink) {
          const w = measure(fonts.regular, lines[0], size);
          if (w > cellW + 0.5 && w <= cellW * 1.25) size = Math.max(3, size * (cellW / w));
          else if (w > cellW * 1.25) {
            const hw = measure(fonts.regular, '#', size);
            lines = ['#'.repeat(Math.max(1, Math.floor(cellW / Math.max(1, hw))))];
          }
        }
        // พื้นที่ที่ข้อความแสดงได้ (ข้อความไม่ตัดบรรทัด ล้นไปเซลล์ว่างข้างเคียงได้)
        let clipL = b.x0, clipR = b.x1;
        if (!st.wrap && !m && !cell.isNum) {
          const w = measure(fonts.regular, lines[0], size) + padX * 2;
          if (w > b.x1 - b.x0) {
            if (h === 'left') { let cc = c + 1; while (cc <= sl.c1 && clipR - clipL < w && empty(r, cc)) { clipR = colEnd(cc); cc++; } }
            else if (h === 'right') { let cc = c - 1; while (cc >= sl.c0 && clipR - clipL < w && empty(r, cc)) { clipL = X(cc); cc--; } }
            else if (h === 'center') {
              let cl = c - 1, cr = c + 1;
              while (clipR - clipL < w && ((cl >= sl.c0 && empty(r, cl)) || (cr <= sl.c1 && empty(r, cr)))) {
                if (cl >= sl.c0 && empty(r, cl)) { clipL = X(cl); cl--; }
                if (cr <= sl.c1 && empty(r, cr)) { clipR = colEnd(cr); cr++; }
              }
            }
          }
        }
        const lineH = f.size * (/angsana|cordia|browallia|th ?sarabun/i.test(f.name) ? 1.4 : 1.22) * scale;
        const blockH = lineH * lines.length;
        const desc = size * 0.32;
        let baseTop: number; // เส้นฐานบรรทัดแรก
        const cellH = b.yTop - b.yBot;
        if (st.vAlign === 'top' || st.vAlign === 'justify' || st.vAlign === 'distributed') baseTop = b.yTop - lineH + desc + (lineH - size) * 0.1;
        else if (st.vAlign === 'center') baseTop = b.yTop - (cellH - blockH) / 2 - lineH + desc;
        else baseTop = b.yBot + desc + 1 * scale + (lines.length - 1) * lineH;
        const clipBox: [number, number, number, number] = [clipL, b.yBot, clipR, b.yTop];
        lines.forEach((ln, i) => {
          const w = measure(fonts.regular, ln, size);
          const tx = h === 'right' ? (clipR === b.x1 ? b.x1 : clipR) - padX - w
            : h === 'center' ? (b.x0 + b.x1) / 2 - w / 2
              : b.x0 + padX;
          drawStyledText(page, fonts.regular, ln, tx, baseTop - i * lineH, size, f, clipBox);
        });
      }
    }
    // 4) เส้นขอบ (วาดหลังสุด ทับพื้นและข้อความ)
    const drawEdge = (x1: number, y1: number, x2: number, y2: number, side: NonNullable<BorderSide>, vertical: boolean) => {
      const d = borderDash(side.style);
      const color = toColor(side.color);
      const t = d.w * Math.max(0.6, scale);
      if (d.double) {
        const o = 0.9 * Math.max(0.6, scale);
        const dx = vertical ? o : 0, dy = vertical ? 0 : o;
        page.drawLine({ start: { x: x1 - dx, y: y1 - dy }, end: { x: x2 - dx, y: y2 - dy }, thickness: t, color });
        page.drawLine({ start: { x: x1 + dx, y: y1 + dy }, end: { x: x2 + dx, y: y2 + dy }, thickness: t, color });
        return;
      }
      page.drawLine({ start: { x: x1, y: y1 }, end: { x: x2, y: y2 }, thickness: t, color, dashArray: d.dash?.map(v => v * Math.max(0.6, scale)) });
    };
    for (let r = sl.r0; r <= sl.r1; r++) {
      if (!sh.rowH(r)) continue;
      for (let c = sl.c0; c <= sl.c1; c++) {
        if (!sh.colW(c)) continue;
        const m = inMerge.get(`${r}:${c}`);
        // เซลล์ผสาน: ขอบด้านนอกที่เซลล์ย่อยไม่ได้กำหนด ใช้ขอบของเซลล์มุมซ้ายบน (แบบ LibreOffice/ODS)
        const own = styleAt(r, c);
        const head = m ? styleAt(m.r0, m.c0) : null;
        if (!own && !head) continue;
        const ob = own?.border, hb = head?.border;
        const bd = {
          top: ob?.top ?? hb?.top ?? null, bottom: ob?.bottom ?? hb?.bottom ?? null,
          left: ob?.left ?? hb?.left ?? null, right: ob?.right ?? hb?.right ?? null,
        };
        const x0 = X(c), x1 = colEnd(c), yT = Y(r), yB = rowEnd(r);
        // เส้นภายในเซลล์ผสานไม่วาด
        if (bd.top && (!m || r === m.r0)) drawEdge(x0, yT, x1, yT, bd.top, false);
        if (bd.bottom && (!m || r === m.r1)) drawEdge(x0, yB, x1, yB, bd.bottom, false);
        if (bd.left && (!m || c === m.c0)) drawEdge(x0, yT, x0, yB, bd.left, true);
        if (bd.right && (!m || c === m.c1)) drawEdge(x1, yT, x1, yB, bd.right, true);
      }
    }
    // 5) รูปภาพที่ยึดกับเซลล์ในหน้านี้
    for (const im of sh.images) {
      const a = im.from;
      if (a.c < sl.c0 || a.c > sl.c1 || a.r < sl.r0 || a.r > sl.r1) continue;
      let img: PDFImage;
      try { img = im.png ? await doc.embedPng(im.bytes) : await doc.embedJpg(im.bytes); } catch { continue; }
      const x0 = X(a.c, a.cOff), yT = Y(a.r, a.rOff);
      let w: number, hh: number;
      if (im.to) { w = Math.max(1, X(Math.min(im.to.c, sl.c1 + 1), im.to.c <= sl.c1 ? im.to.cOff : 0) - x0); hh = Math.max(1, yT - Y(Math.min(im.to.r, sl.r1 + 1), im.to.r <= sl.r1 ? im.to.rOff : 0)); }
      else if (im.ext) { w = im.ext.w * scale; hh = im.ext.h * scale; }
      else { w = img.width * 0.75 * scale; hh = img.height * 0.75 * scale; }
      page.drawImage(img, { x: x0, y: yT - hh, width: w, height: hh });
    }
    // หัว/ท้ายกระดาษ (เลขหน้าเติมหลังรู้จำนวนหน้าทั้งหมด)
    const footerDraw = (total: number) => {
      for (const [src, yy] of [[sh.header, P.h - P.mh - 8], [sh.footer, P.mf]] as [string, number][]) {
        if (!src) continue;
        const parts = headerFooterParts(src, { page: myNo, pages: total, sheet: sh.name, file: fileName });
        const sz = parts.size * 0.92;
        const plain: FontStyle = { name: 'Sarabun', size: sz, bold: false, italic: false, underline: false, strike: false, color: [0, 0, 0] };
        if (parts.L) drawStyledText(page, fonts.regular, parts.L, P.ml, yy, sz, plain, null);
        if (parts.C) drawStyledText(page, fonts.regular, parts.C, P.w / 2 - measure(fonts.regular, parts.C, sz) / 2, yy, sz, plain, null);
        if (parts.R) drawStyledText(page, fonts.regular, parts.R, P.w - P.mr - measure(fonts.regular, parts.R, sz), yy, sz, plain, null);
      }
    };
    pagesOut.push({ page, sheet: sh, footerDraw });
  }
}

// ============================================================================
// ทางเข้า
// ============================================================================
export interface ExcelRenderOptions { fontBytes: Uint8Array; fileName?: string }

/** .xlsx → PDF ตามรูปแบบที่พิมพ์จาก Excel (ทุกชีตที่ไม่ซ่อน) */
export async function renderXlsxToPdf(data: ArrayBuffer | Uint8Array, o: ExcelRenderOptions): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  const wbXml = await zip.file('xl/workbook.xml')?.async('text');
  if (!wbXml) throw new Error('ไม่ใช่ไฟล์ Excel (.xlsx) ที่ถูกต้อง');
  const wbRels = await readRels(zip, 'xl/workbook.xml');
  // สีธีม
  const theme: string[] = [];
  const themePath = [...wbRels.values()].find(p => /theme\/theme\d*\.xml$/.test(p)) ?? 'xl/theme/theme1.xml';
  const themeXml = await zip.file(themePath)?.async('text');
  if (themeXml) {
    const scheme = firstBlock(themeXml, 'a:clrScheme');
    for (const n of ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']) {
      const blk = firstBlock(scheme, `a:${n}`);
      const srgb = /<a:srgbClr\b[^>]*val="([0-9A-Fa-f]{6})"/.exec(blk)?.[1];
      const sys = /<a:sysClr\b[^>]*lastClr="([0-9A-Fa-f]{6})"/.exec(blk)?.[1];
      theme.push(srgb ?? sys ?? (n === 'dk1' ? '000000' : 'FFFFFF'));
    }
  }
  const stylesPath = [...wbRels.values()].find(p => p.endsWith('styles.xml')) ?? 'xl/styles.xml';
  const styles = parseStyles((await zip.file(stylesPath)?.async('text')) ?? '', theme);
  const ssPath = [...wbRels.values()].find(p => p.endsWith('sharedStrings.xml')) ?? 'xl/sharedStrings.xml';
  const ssXml = await zip.file(ssPath)?.async('text');
  const shared = ssXml ? blocksOf(ssXml, 'si').map(textOf) : [];
  // Print Area ต่อชีต
  const printAreas = new Map<number, string>();
  for (const dn of blocksOf(firstBlock(wbXml, 'definedNames'), 'definedName')) {
    const a = attrs(tagsOf(dn, 'definedName')[0]);
    if (a.name === '_xlnm.Print_Area' && a.localSheetId !== undefined) printAreas.set(parseInt(a.localSheetId, 10), decodeXml(dn.replace(/<[^>]+>/g, '')));
  }

  const sheets: SheetModel[] = [];
  const sheetTags = tagsOf(firstBlock(wbXml, 'sheets'), 'sheet');
  for (let i = 0; i < sheetTags.length; i++) {
    const a = attrs(sheetTags[i]);
    if (a.state === 'hidden' || a.state === 'veryHidden') continue;
    const path = wbRels.get(a['r:id'] ?? a.id);
    if (!path || !zip.file(path)) continue;
    sheets.push(await parseSheet(zip, path, a.name ?? `Sheet${i + 1}`, i, { shared, styles, printAreas, workbookRels: wbRels }));
  }
  return renderModels(sheets, o);
}

/** วาดชีตทั้งหมดลง PDF เดียว (ใช้ร่วมกันทั้ง .xlsx และ .ods) */
async function renderModels(sheets: SheetModel[], o: ExcelRenderOptions): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  const fontkit = await import('@pdf-lib/fontkit');
  doc.registerFontkit((fontkit as any).default || fontkit);
  const regular = await doc.embedFont(o.fontBytes, { subset: true });
  const supported = new Set<number>(regular.getCharacterSet());
  const pages: { page: PDFPage; sheet: SheetModel; footerDraw: (total: number) => void }[] = [];
  const counter = { n: 0 };
  for (const sh of sheets) await renderSheet(doc, { regular, supported }, sh, o.fileName ?? '', counter, pages);
  if (!pages.length) throw new Error('ไม่พบข้อมูลในไฟล์ (ทุกชีตว่างหรือถูกซ่อน)');
  for (const p of pages) p.footerDraw(pages.length);
  doc.setTitle((o.fileName ?? 'Excel').replace(/\.[^.]+$/, ''));
  doc.setCreator('QS PDF Studio');
  return await doc.save();
}

/** CSV/TSV → ตารางที่อ่านง่าย (คอลัมน์กว้างตามเนื้อหา เส้นขอบบาง แถวแรกเป็นหัวตาราง) */
export async function renderCsvToPdf(text: string, o: ExcelRenderOptions): Promise<Uint8Array> {
  const rows = text.replace(/^﻿/, '').split(/\r?\n/).filter(r => r.trim()).map(r => (r.includes('\t') ? r.split('\t') : parseCsvLine(r)));
  const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const ncol = Math.max(1, ...rows.map(r => r.length));
  // สร้าง xlsx ขนาดเล็กในหน่วยความจำ แล้วใช้ตัววาดเดียวกัน
  const zip = new JSZip();
  const colLetter = (i: number) => { let s = ''; i++; while (i) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
  const widths = Array.from({ length: ncol }, (_, c) => Math.min(60, Math.max(8, ...rows.map(r => [...(r[c] ?? '')].length * 1.1 + 2))));
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>');
  zip.file('xl/workbook.xml', '<workbook><sheets><sheet name="CSV" sheetId="1" r:id="rId1"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Target="styles.xml"/></Relationships>');
  zip.file('xl/styles.xml', '<styleSheet><fonts><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font></fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFE8EEF7"/></patternFill></fill></fills><borders><border/><border><left style="thin"><color rgb="FFB0B7C3"/></left><right style="thin"><color rgb="FFB0B7C3"/></right><top style="thin"><color rgb="FFB0B7C3"/></top><bottom style="thin"><color rgb="FFB0B7C3"/></bottom></border></borders><cellXfs><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1"/></cellXfs></styleSheet>');
  const sheetRows = rows.map((r, ri) => `<row r="${ri + 1}">${r.map((v, ci) => {
    const num = /^-?\d+(\.\d+)?$/.test(v.trim()) && ri > 0;
    return num ? `<c r="${colLetter(ci)}${ri + 1}" s="0"><v>${v.trim()}</v></c>` : `<c r="${colLetter(ci)}${ri + 1}" s="${ri === 0 ? 1 : 0}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`;
  }).join('')}</row>`).join('');
  const landscape = widths.reduce((a, b) => a + b, 0) > 95;
  zip.file('xl/worksheets/sheet1.xml', `<worksheet><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w.toFixed(2)}" customWidth="1"/>`).join('')}</cols><sheetData>${sheetRows}</sheetData><pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="${landscape ? 'landscape' : 'portrait'}" fitToWidth="1" fitToHeight="0"/><headerFooter><oddFooter>&amp;C&amp;P / &amp;N</oddFooter></headerFooter></worksheet>`);
  const bytes = await zip.generateAsync({ type: 'uint8array' });
  return renderXlsxToPdf(bytes, o);
}

function parseCsvLine(line: string): string[] {
  const out: string[] = [];
  let cur = '', q = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (q) {
      if (ch === '"' && line[i + 1] === '"') { cur += '"'; i++; } else if (ch === '"') q = false; else cur += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',') { out.push(cur); cur = ''; } else cur += ch;
  }
  out.push(cur);
  return out;
}

// ============================================================================
// OpenDocument Spreadsheet (.ods) — แปลงเป็นแบบจำลองชีตเดียวกัน แล้วใช้ตัววาดเดียวกัน
// ODS เก็บข้อความที่แสดงผลแล้ว (<text:p>) จึงได้รูปแบบตัวเลข/วันที่ตามที่เห็นในโปรแกรมตรง ๆ
// ============================================================================
/** บล็อกที่ชื่อแท็กตรงทุกตัว (กัน table:table ไปจับ table:table-row) */
const odsBlocks = (xml: string, name: string) =>
  xml.match(new RegExp(`<${name}(?=[\\s>/])(?:[^>]*?/>|[^>]*?>[\\s\\S]*?</${name}>)`, 'g')) ?? [];
const odsTag = (xml: string, name: string) => (xml.match(new RegExp(`<${name}(?=[\\s>/])[^>]*>`)) ?? [])[0];

/** ความยาว ODS ("2.48cm", "0.97in", "26.25pt", "10mm") → pt */
function odsLen(v: string | undefined, d = 0): number {
  if (!v) return d;
  const m = /^(-?[\d.]+)\s*(cm|mm|in|pt|pc|px)?$/.exec(v.trim());
  if (!m) return d;
  const n = parseFloat(m[1]);
  switch (m[2]) {
    case 'cm': return n * 72 / 2.54;
    case 'mm': return n * 72 / 25.4;
    case 'in': return n * 72;
    case 'pc': return n * 12;
    case 'px': return n * 0.75;
    default: return n;
  }
}

const hexColor = (v: string | undefined): RGB | null => {
  if (!v || v === 'transparent') return null;
  const m = /^#([0-9a-f]{6})$/i.exec(v.trim());
  return m ? hexToRgb(m[1]) : null;
};

/** "0.06pt solid #000000" / "thin solid #000" / "none" → เส้นขอบ */
function odsBorder(v: string | undefined): BorderSide {
  if (!v || v === 'none' || v === 'hidden') return null;
  const parts = v.trim().split(/\s+/);
  let width = 0.75, kind = 'solid', color: RGB = [0, 0, 0];
  for (const p of parts) {
    if (p.startsWith('#')) color = hexColor(p) ?? color;
    else if (/^(solid|double|dashed|dotted|dash-dot|dash-dot-dot|fine-dashed|groove|ridge|inset|outset)$/.test(p)) kind = p;
    else if (p === 'thin') width = 0.5;
    else if (p === 'medium') width = 1.1;
    else if (p === 'thick') width = 1.7;
    else { const w = odsLen(p, NaN); if (Number.isFinite(w)) width = w; }
  }
  const style = kind === 'double' ? 'double' : kind === 'dotted' ? 'dotted' : /dash/.test(kind) ? (width > 0.9 ? 'mediumDashed' : 'dashed')
    : width <= 0.3 ? 'hair' : width <= 0.8 ? 'thin' : width <= 1.4 ? 'medium' : 'thick';
  return { style, color };
}

interface OdsStyleProps {
  parent?: string;
  cell: Record<string, string>; para: Record<string, string>; text: Record<string, string>;
}

function readOdsStyles(xml: string, family: string, into: Map<string, OdsStyleProps>) {
  for (const blk of odsBlocks(xml, 'style:style')) {
    const a = attrs(odsTag(blk, 'style:style'));
    if (a.family !== family) continue;
    into.set(a.name, {
      parent: a['parent-style-name'],
      cell: attrs(odsTag(blk, 'style:table-cell-properties')),
      para: attrs(odsTag(blk, 'style:paragraph-properties')),
      text: attrs(odsTag(blk, 'style:text-properties')),
    });
  }
}

/** ข้อความในเซลล์: <text:p> หลายย่อหน้า, <text:s text:c="n"/>, <text:tab/>, <text:line-break/> */
function odsCellText(cellXml: string): string {
  return odsBlocks(cellXml, 'text:p').map(p => decodeXml(
    p.replace(/^<text:p[^>]*>|<\/text:p>$/g, '')
      .replace(/<text:s(?:\s+text:c="(\d+)")?\s*\/>/g, (_m, n) => ' '.repeat(n ? parseInt(n, 10) : 1))
      .replace(/<text:tab\s*\/>/g, '\t').replace(/<text:line-break\s*\/>/g, '\n')
      .replace(/<[^>]+>/g, ''),
  )).join('\n');
}

export async function parseOdsWorkbook(zip: JSZip): Promise<SheetModel[]> {
  const content = await zip.file('content.xml')?.async('text');
  if (!content) throw new Error('ไม่ใช่ไฟล์ OpenDocument Spreadsheet (.ods) ที่ถูกต้อง');
  const stylesXml = (await zip.file('styles.xml')?.async('text')) ?? '';

  // สไตล์เซลล์: ค่าเริ่มต้น (default-style) → สไตล์ที่ตั้งชื่อ (styles.xml) → สไตล์อัตโนมัติ (content.xml)
  const cellStyles = new Map<string, OdsStyleProps>();
  const defBlk = odsBlocks(stylesXml, 'style:default-style').find(b => /style:family="table-cell"/.test(b)) ?? '';
  const defaultProps: OdsStyleProps = {
    cell: attrs(odsTag(defBlk, 'style:table-cell-properties')), para: attrs(odsTag(defBlk, 'style:paragraph-properties')), text: attrs(odsTag(defBlk, 'style:text-properties')),
  };
  readOdsStyles(stylesXml, 'table-cell', cellStyles);
  readOdsStyles(content, 'table-cell', cellStyles);
  const resolved = new Map<string, CellStyle & { fontTh: FontStyle }>();
  const resolve = (name: string | undefined): CellStyle & { fontTh: FontStyle } => {
    const key = name ?? '';
    const hit = resolved.get(key);
    if (hit) return hit;
    // รวมคุณสมบัติตามสายแม่ → ลูก
    const chain: OdsStyleProps[] = [];
    let cur = name ? cellStyles.get(name) : cellStyles.get('Default');
    const seen = new Set<string>();
    while (cur) { chain.unshift(cur); const p = cur.parent; if (!p || seen.has(p)) break; seen.add(p); cur = cellStyles.get(p); }
    if (name && !chain.some(c => c === cellStyles.get('Default')) && cellStyles.get('Default')) chain.unshift(cellStyles.get('Default')!);
    chain.unshift(defaultProps);
    const cell: Record<string, string> = {}, para: Record<string, string> = {}, text: Record<string, string> = {};
    for (const c of chain) { Object.assign(cell, c.cell); Object.assign(para, c.para); Object.assign(text, c.text); }
    const mkFont = (complex: boolean): FontStyle => ({
      name: (complex ? text['font-name-complex'] : undefined) ?? text['font-name'] ?? 'Calibri',
      size: odsLen((complex ? text['font-size-complex'] : undefined) ?? text['font-size'], 11) || 11,
      bold: ((complex ? text['font-weight-complex'] : undefined) ?? text['font-weight']) === 'bold' || /^[6-9]00$/.test(text['font-weight'] ?? ''),
      italic: ((complex ? text['font-style-complex'] : undefined) ?? text['font-style']) === 'italic',
      underline: !!text['text-underline-style'] && text['text-underline-style'] !== 'none',
      strike: !!text['text-line-through-style'] && text['text-line-through-style'] !== 'none',
      color: hexColor(text.color) ?? [0, 0, 0],
    });
    const align = para['text-align'];
    const st: CellStyle & { fontTh: FontStyle } = {
      font: mkFont(false), fontTh: mkFont(true),
      fill: hexColor(cell['background-color']),
      border: {
        left: odsBorder(cell['border-left'] ?? cell.border), right: odsBorder(cell['border-right'] ?? cell.border),
        top: odsBorder(cell['border-top'] ?? cell.border), bottom: odsBorder(cell['border-bottom'] ?? cell.border),
      },
      numFmt: 'General',
      hAlign: align === 'center' ? 'center' : align === 'end' || align === 'right' ? 'right' : align === 'start' || align === 'left' ? 'left' : align === 'justify' ? 'justify' : 'general',
      vAlign: cell['vertical-align'] === 'middle' ? 'center' : cell['vertical-align'] === 'top' ? 'top' : 'bottom',
      wrap: cell['wrap-option'] === 'wrap', shrink: cell['shrink-to-fit'] === 'true',
      indent: Math.round(odsLen(para['margin-left'], 0) / 7), rotation: parseInt(cell['rotation-angle'] ?? '0', 10) || 0,
    };
    resolved.set(key, st);
    return st;
  };
  const visibleStyle = (s: CellStyle) => !!s.fill || !!(s.border.left || s.border.right || s.border.top || s.border.bottom);

  // คอลัมน์/แถว
  const colStyles = new Map<string, Record<string, string>>();
  const rowStyles = new Map<string, Record<string, string>>();
  const tableStyles = new Map<string, Record<string, string>>();
  for (const blk of odsBlocks(content, 'style:style')) {
    const a = attrs(odsTag(blk, 'style:style'));
    if (a.family === 'table-column') colStyles.set(a.name, attrs(odsTag(blk, 'style:table-column-properties')));
    else if (a.family === 'table-row') rowStyles.set(a.name, attrs(odsTag(blk, 'style:table-row-properties')));
    else if (a.family === 'table') tableStyles.set(a.name, a);
  }
  // ตั้งค่าหน้า: master-page → page-layout
  const layouts = new Map<string, Record<string, string>>();
  for (const blk of odsBlocks(stylesXml, 'style:page-layout')) layouts.set(attrs(odsTag(blk, 'style:page-layout')).name, attrs(odsTag(blk, 'style:page-layout-properties')));
  const masters = new Map<string, { layout: string; header: string; footer: string }>();
  for (const blk of odsBlocks(stylesXml, 'style:master-page')) {
    const a = attrs(odsTag(blk, 'style:master-page'));
    const hf = (n: string) => {
      const b = odsBlocks(blk, n)[0];
      if (!b || /style:display="false"/.test(b)) return '';
      const region = (r: string) => {
        const rb = odsBlocks(b, r)[0];
        return rb ? rb.replace(/<text:page-number[^>]*>[\s\S]*?<\/text:page-number>|<text:page-number[^>]*\/>/g, '&P')
          .replace(/<text:page-count[^>]*>[\s\S]*?<\/text:page-count>|<text:page-count[^>]*\/>/g, '&N')
          .replace(/<text:sheet-name[^>]*>[\s\S]*?<\/text:sheet-name>|<text:sheet-name[^>]*\/>/g, '&A')
          .replace(/<[^>]+>/g, '') : '';
      };
      const L = region('style:region-left'), C = region('style:region-center'), R = region('style:region-right');
      const whole = L || C || R ? '' : decodeXml(b.replace(/<text:page-number[^>]*>[\s\S]*?<\/text:page-number>/g, '&P').replace(/<text:page-count[^>]*>[\s\S]*?<\/text:page-count>/g, '&N').replace(/<[^>]+>/g, ''));
      return whole ? `&C${whole}` : `${L ? `&L${decodeXml(L)}` : ''}${C ? `&C${decodeXml(C)}` : ''}${R ? `&R${decodeXml(R)}` : ''}`;
    };
    masters.set(a.name, { layout: a['page-layout-name'], header: hf('style:header'), footer: hf('style:footer') });
  }

  const sheets: SheetModel[] = [];
  const MAX_COL = 1024, MAX_ROW = 20000;
  for (const tbl of odsBlocks(content, 'table:table')) {
    const ta = attrs(odsTag(tbl, 'table:table'));
    if (ta.display === 'false') continue;
    const tStyle = tableStyles.get(ta['style-name'] ?? '');
    if (tStyle && odsBlocks(content, 'style:style').some(b => b.includes(`style:name="${tStyle.name}"`) && /table:display="false"/.test(b))) continue;
    // คอลัมน์
    const colW: number[] = [];
    const colHidden: boolean[] = [];
    const colDefaultStyle: (string | undefined)[] = [];
    for (const t of tbl.match(/<table:table-column(?=[\s>/])[^>]*>/g) ?? []) {
      const a = attrs(t);
      const rep = Math.min(parseInt(a['number-columns-repeated'] ?? '1', 10), MAX_COL - colW.length);
      const w = odsLen(colStyles.get(a['style-name'] ?? '')?.['column-width'], 64);
      for (let i = 0; i < rep && colW.length < MAX_COL; i++) { colW.push(w); colHidden.push(a.visibility === 'collapse' || a.visibility === 'filter'); colDefaultStyle.push(a['default-cell-style-name']); }
    }
    // แถว/เซลล์
    const cells = new Map<string, Cell>();
    const rowH: number[] = [];
    const rowAutoArr: boolean[] = [];
    const merges: SheetModel['merges'] = [];
    const images: SheetImage[] = [];
    let r = 0;
    const body = tbl.replace(/<table:table-column(?=[\s>/])[^>]*>/g, '');
    for (const row of body.match(/<table:table-row(?=[\s>/])(?:[^>]*?\/>|[^>]*?>[\s\S]*?<\/table:table-row>)/g) ?? []) {
      if (r >= MAX_ROW) break;
      const ra = attrs(odsTag(row, 'table:table-row'));
      const rp = rowStyles.get(ra['style-name'] ?? '') ?? {};
      const rep = Math.max(1, parseInt(ra['number-rows-repeated'] ?? '1', 10));
      const hidden = ra.visibility === 'collapse' || ra.visibility === 'filter';
      const h = hidden ? 0 : odsLen(rp['row-height'], 15);
      const auto = rp['use-optimal-row-height'] === 'true';
      // แถวเปล่าซ้ำจำนวนมาก (ท้ายชีต) — นับไว้แต่ไม่สร้างเซลล์
      const cellMatches = row.match(/<table:(table-cell|covered-table-cell)(?=[\s>/])(?:[^>]*?\/>|[^>]*?>[\s\S]*?<\/table:\1>)/g) ?? [];
      const hasContent = cellMatches.some(cx => /<text:p|<draw:frame/.test(cx));
      const reps = hasContent ? Math.min(rep, 50) : Math.min(rep, MAX_ROW - r);
      for (let k = 0; k < reps; k++) {
        rowH[r] = h; rowAutoArr[r] = auto && !hidden;
        let c = 0;
        for (const cx of cellMatches) {
          if (c >= MAX_COL) break;
          const covered = cx.startsWith('<table:covered-table-cell');
          const ca = attrs((cx.match(/^<[^>]*>/) ?? [''])[0]);
          const crep = Math.max(1, parseInt(ca['number-columns-repeated'] ?? '1', 10));
          const styleName = ca['style-name'] ?? colDefaultStyle[c];
          const st = resolve(styleName);
          const text = covered ? '' : odsCellText(cx);
          const vt = ca['value-type'];
          const isNum = vt === 'float' || vt === 'currency' || vt === 'percentage' || vt === 'date' || vt === 'time';
          const display = text || (isNum && ca.value ? formatCellNumber(parseFloat(ca.value), 'General') : '');
          const thai = /[฀-๿]/.test(display);
          const style: CellStyle = { ...st, font: thai ? st.fontTh : st.font };
          const store = display || visibleStyle(style);
          const span = Math.min(crep, MAX_COL - c);
          if (store && (display || span <= 64)) {
            for (let i = 0; i < (display ? Math.min(span, 64) : span); i++) {
              cells.set(`${r}:${c + i}`, { r, c: c + i, text: display, isNum, isBool: vt === 'boolean', isErr: false, style });
            }
          }
          const cs = parseInt(ca['number-columns-spanned'] ?? '1', 10), rs = parseInt(ca['number-rows-spanned'] ?? '1', 10);
          if (!covered && (cs > 1 || rs > 1)) merges.push({ c0: c, r0: r, c1: c + cs - 1, r1: r + rs - 1 });
          // รูปภาพที่ยึดกับเซลล์
          for (const fr of odsBlocks(cx, 'draw:frame')) {
            const fa = attrs(odsTag(fr, 'draw:frame'));
            const href = attrs(odsTag(fr, 'draw:image')).href;
            const f = href ? zip.file(href.replace(/^\.\//, '')) : null;
            if (!f) continue;
            const bytes = new Uint8Array(await f.async('uint8array'));
            const png = bytes[0] === 0x89 && bytes[1] === 0x50, jpg = bytes[0] === 0xff && bytes[1] === 0xd8;
            if (!png && !jpg) continue;
            images.push({ from: { c, cOff: odsLen(fa.x), r, rOff: odsLen(fa.y) }, ext: { w: odsLen(fa.width), h: odsLen(fa.height) }, bytes, png });
          }
          c += crep;
        }
        r++;
      }
      if (!hasContent && rep > reps) r += rep - reps;
    }
    // รูปภาพลอย (table:shapes) — พิกัดจากมุมซ้ายบนของชีต
    const shapes = odsBlocks(tbl, 'table:shapes')[0];
    if (shapes) {
      for (const fr of odsBlocks(shapes, 'draw:frame')) {
        const fa = attrs(odsTag(fr, 'draw:frame'));
        const href = attrs(odsTag(fr, 'draw:image')).href;
        const f = href ? zip.file(href.replace(/^\.\//, '')) : null;
        if (!f) continue;
        const bytes = new Uint8Array(await f.async('uint8array'));
        const png = bytes[0] === 0x89 && bytes[1] === 0x50, jpg = bytes[0] === 0xff && bytes[1] === 0xd8;
        if (!png && !jpg) continue;
        let x = odsLen(fa.x), y = odsLen(fa.y), ci = 0, ri = 0;
        while (ci < colW.length - 1 && x >= (colHidden[ci] ? 0 : colW[ci])) { x -= colHidden[ci] ? 0 : colW[ci]; ci++; }
        while (ri < rowH.length - 1 && y >= (rowH[ri] ?? 15)) { y -= rowH[ri] ?? 15; ri++; }
        images.push({ from: { c: ci, cOff: x, r: ri, rOff: y }, ext: { w: odsLen(fa.width), h: odsLen(fa.height) }, bytes, png });
      }
    }
    // ขอบเขตการพิมพ์
    let range: SheetModel['range'] = null;
    const pr = ta['print-ranges'];
    if (pr) {
      const first = pr.split(/\s+/)[0];
      const [a, b] = first.split(':').map(s => s.replace(/^.*\./, '').replace(/\$/g, ''));
      range = parseRange(`${a}:${b ?? a}`);
    }
    if (!range) {
      let c1 = -1, r1 = -1;
      for (const cell of cells.values()) { if (!cell.text && !visibleStyle(cell.style)) continue; c1 = Math.max(c1, cell.c); r1 = Math.max(r1, cell.r); }
      for (const m of merges) { c1 = Math.max(c1, m.c1); r1 = Math.max(r1, m.r1); }
      for (const im of images) { c1 = Math.max(c1, im.from.c); r1 = Math.max(r1, im.from.r); }
      range = c1 >= 0 ? { c0: 0, r0: 0, c1, r1 } : null;
    }
    // ตั้งค่าหน้า
    const master = masters.get(tStyle?.['master-page-name'] ?? 'Default') ?? [...masters.values()][0];
    const lp = layouts.get(master?.layout ?? '') ?? {};
    let pw = odsLen(lp['page-width'], 595.28), ph = odsLen(lp['page-height'], 841.89);
    const landscape = lp['print-orientation'] === 'landscape';
    if (landscape && pw < ph) [pw, ph] = [ph, pw];
    if (!landscape && pw > ph) [pw, ph] = [ph, pw];
    const sx = lp['scale-to-X'] ? parseInt(lp['scale-to-X'], 10) : 0, sy = lp['scale-to-Y'] ? parseInt(lp['scale-to-Y'], 10) : 0;
    const sPages = lp['scale-to-pages'] ? parseInt(lp['scale-to-pages'], 10) : 0;
    const centering = lp['table-centering'] ?? 'none';
    const page: SheetModel['page'] = {
      w: pw, h: ph,
      ml: odsLen(lp['margin-left'], 56.7), mr: odsLen(lp['margin-right'], 56.7), mt: odsLen(lp['margin-top'], 56.7), mb: odsLen(lp['margin-bottom'], 56.7),
      mh: 20, mf: 20,
      scale: lp['scale-to'] ? parseFloat(lp['scale-to']) / 100 : 1,
      fit: sx || sy ? { w: sx, h: sy } : sPages ? { w: 1, h: sPages } : null,
      hCenter: centering === 'horizontal' || centering === 'both', vCenter: centering === 'vertical' || centering === 'both',
      grid: /grid/.test(lp.print ?? ''), downThenOver: lp['print-page-order'] !== 'ltr',
    };
    const defStyle = (rr: number, cc: number) => { void rr; const n = colDefaultStyle[cc]; if (!n) return null; const s = resolve(n); return visibleStyle(s) ? s : null; };
    sheets.push({
      name: ta.name ?? `Sheet${sheets.length + 1}`, cells,
      colW: (c: number) => (colHidden[c] ? 0 : colW[c] ?? 64),
      rowH: (rr: number) => rowH[rr] ?? 15,
      rowAuto: (rr: number) => rowAutoArr[rr] ?? true,
      merges, range, page, rowBreaks: new Set(), colBreaks: new Set(),
      header: master?.header ?? '', footer: master?.footer ?? '', images, styleOfEmpty: defStyle,
    });
  }
  return sheets;
}

/** .ods → PDF ตามรูปแบบที่พิมพ์จากโปรแกรมตารางคำนวณ (ทุกชีตที่แสดง) */
export async function renderOdsToPdf(data: ArrayBuffer | Uint8Array, o: ExcelRenderOptions): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(data);
  const sheets = await parseOdsWorkbook(zip);
  return renderModels(sheets, o);
}
