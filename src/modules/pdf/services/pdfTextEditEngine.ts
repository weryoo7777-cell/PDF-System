/**
 * PDF Text Edit Engine — แก้ไขข้อความใน PDF แบบแก้ที่ "ต้นทาง" (source-run editing)
 *
 * แนวคิดตาม ISO 32000-1 (สรุปใน ISO-32000-TH.pdf บท 8–11, 23–25):
 * - ข้อความอยู่ใน content stream เป็นคำสั่ง Tj / TJ / ' / " ที่เก็บ "รหัสตัวอักษรของฟอนต์" ไม่ใช่ Unicode
 * - การแก้จริงต้องเปลี่ยนรหัสในคำสั่งเดิม ไม่ใช่วาดกล่องทับ (บท 23)
 * - ใช้ฟอนต์ตัวเดิมที่ฝังในไฟล์ (Tf เดิม ตำแหน่งเดิม สีเดิม ลำดับการวาดเดิม) เปลี่ยนเฉพาะรหัสที่ต่างกัน
 * - ถ้าตัวอักษรใหม่ไม่มีใน subset ของฟอนต์ที่ฝัง ห้าม fallback เงียบ (บท 10) — ต้องให้ผู้ใช้เลือกฟอนต์ฉบับเต็ม
 *   ที่ตรวจแล้วว่าเป็นฟอนต์เดียวกัน (เทียบรูปและความกว้างของทุก glyph ที่ใช้อยู่)
 * - ภาษาไทยต้องเลือกรูป glyph ตามบริบท (วรรณยุกต์ตัวต่ำ/ตัวเยื้อง) โดยเรียนรู้จากที่เอกสารใช้อยู่จริง (บท 11)
 * - ตรวจผลหลายชั้นหลังแก้: ถอดข้อความกลับ และเทียบภาพว่าส่วนอื่นของหน้าไม่เปลี่ยน (บท 25)
 */
import {
  PDFDocument, PDFName, PDFDict, PDFArray, PDFRawStream, PDFRef, PDFNumber,
  PDFHexString, PDFString, PDFOperator, decodePDFRawStream, StandardFontEmbedder, StandardFonts,
} from 'pdf-lib';

/** แปลง byte ดิบเป็น binary string แบบ 1:1 (0x00–0xFF ตรงทุกค่า ห้ามใช้ TextDecoder('latin1') เพราะเบราว์เซอร์แปลงเป็น windows-1252 ทำให้ byte 0x80–0x9F เพี้ยน) */
function bytesToBinaryString(bytes: Uint8Array): string {
  const CHUNK = 0x8000;
  let out = '';
  for (let i = 0; i < bytes.length; i += CHUNK) {
    out += String.fromCharCode(...bytes.subarray(i, i + CHUNK));
  }
  return out;
}

// ============================================================================
// 1) Content stream tokenizer / parser
// ============================================================================

export type CsToken =
  | { t: 'num'; v: number; raw: string }
  | { t: 'str'; bytes: number[]; hex: boolean }
  | { t: 'name'; v: string }
  | { t: 'arr'; items: CsToken[] }
  | { t: 'dict'; entries: [string, CsToken][] }
  | { t: 'kw'; v: string };

export interface CsOp {
  op: string;
  operands: CsToken[];
  /** ตำแหน่งเริ่ม/จบใน content (latin1 string) รวม operands */
  start: number;
  end: number;
}

const WS = new Set([0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]);
const DELIM = new Set('()<>[]{}/%'.split('').map(c => c.charCodeAt(0)));

class CsParser {
  private s: string;
  private i = 0;
  constructor(s: string) { this.s = s; }

  private skipWs() {
    const s = this.s;
    while (this.i < s.length) {
      const c = s.charCodeAt(this.i);
      if (WS.has(c)) { this.i++; continue; }
      if (c === 0x25) { // % comment
        while (this.i < s.length && s[this.i] !== '\n' && s[this.i] !== '\r') this.i++;
        continue;
      }
      break;
    }
  }

  private readLiteral(): CsToken {
    const s = this.s;
    this.i++; // (
    const bytes: number[] = [];
    let depth = 1;
    while (this.i < s.length) {
      const ch = s[this.i];
      if (ch === '\\') {
        const n = s[this.i + 1];
        this.i += 2;
        if (n === 'n') bytes.push(10);
        else if (n === 'r') bytes.push(13);
        else if (n === 't') bytes.push(9);
        else if (n === 'b') bytes.push(8);
        else if (n === 'f') bytes.push(12);
        else if (n === '(' || n === ')' || n === '\\') bytes.push(n.charCodeAt(0));
        else if (n === '\r') { if (s[this.i] === '\n') this.i++; }
        else if (n === '\n') { /* line continuation */ }
        else if (n >= '0' && n <= '7') {
          let oct = n;
          while (oct.length < 3 && s[this.i] >= '0' && s[this.i] <= '7') oct += s[this.i++];
          bytes.push(parseInt(oct, 8) & 0xff);
        } else if (n !== undefined) bytes.push(n.charCodeAt(0));
        continue;
      }
      if (ch === '(') depth++;
      if (ch === ')') { depth--; if (depth === 0) { this.i++; break; } }
      bytes.push(s.charCodeAt(this.i) & 0xff);
      this.i++;
    }
    return { t: 'str', bytes, hex: false };
  }

  private readHex(): CsToken {
    const s = this.s;
    this.i++; // <
    let hex = '';
    while (this.i < s.length && s[this.i] !== '>') {
      const ch = s[this.i++];
      if (/[0-9a-fA-F]/.test(ch)) hex += ch;
    }
    this.i++; // >
    if (hex.length % 2) hex += '0';
    const bytes: number[] = [];
    for (let k = 0; k < hex.length; k += 2) bytes.push(parseInt(hex.slice(k, k + 2), 16));
    return { t: 'str', bytes, hex: true };
  }

  private readName(): CsToken {
    const s = this.s;
    this.i++; // /
    let name = '';
    while (this.i < s.length) {
      const c = s.charCodeAt(this.i);
      if (WS.has(c) || DELIM.has(c)) break;
      name += s[this.i++];
    }
    return { t: 'name', v: name.replace(/#([0-9a-fA-F]{2})/g, (_, h) => String.fromCharCode(parseInt(h, 16))) };
  }

  /** อ่าน 1 token (ไม่รวม operator ที่เป็น keyword เมื่อ allowKw=false) */
  readToken(): CsToken | null {
    this.skipWs();
    const s = this.s;
    if (this.i >= s.length) return null;
    const ch = s[this.i];
    if (ch === '(') return this.readLiteral();
    if (ch === '<' && s[this.i + 1] === '<') {
      this.i += 2;
      const entries: [string, CsToken][] = [];
      for (;;) {
        this.skipWs();
        if (s[this.i] === '>' && s[this.i + 1] === '>') { this.i += 2; break; }
        if (this.i >= s.length) break;
        const k = this.readToken();
        const v = this.readToken();
        if (!k || !v) break;
        if (k.t === 'name') entries.push([k.v, v]);
      }
      return { t: 'dict', entries };
    }
    if (ch === '<') return this.readHex();
    if (ch === '/') return this.readName();
    if (ch === '[') {
      this.i++;
      const items: CsToken[] = [];
      for (;;) {
        this.skipWs();
        if (s[this.i] === ']') { this.i++; break; }
        if (this.i >= s.length) break;
        const tok = this.readToken();
        if (!tok) break;
        items.push(tok);
      }
      return { t: 'arr', items };
    }
    if (ch === ']' || ch === '>' || ch === ')' || ch === '{' || ch === '}') { this.i++; return this.readToken(); }
    // number or keyword
    let word = '';
    while (this.i < s.length) {
      const c = s.charCodeAt(this.i);
      if (WS.has(c) || DELIM.has(c)) break;
      word += s[this.i++];
    }
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(word)) return { t: 'num', v: parseFloat(word), raw: word };
    return { t: 'kw', v: word };
  }

  parseOps(): CsOp[] {
    const ops: CsOp[] = [];
    let operands: CsToken[] = [];
    let opStart = -1;
    const s = this.s;
    for (;;) {
      this.skipWs();
      if (this.i >= s.length) break;
      const tokStart = this.i;
      const tok = this.readToken();
      if (!tok) break;
      if (opStart < 0) opStart = tokStart;
      if (tok.t === 'kw') {
        if (tok.v === 'true' || tok.v === 'false' || tok.v === 'null') { operands.push(tok); continue; }
        if (tok.v === 'BI') {
          // inline image: ข้ามข้อมูล binary ระหว่าง ID ... EI
          const idPos = s.indexOf('ID', this.i);
          let eiPos = idPos >= 0 ? idPos + 2 : this.i;
          const re = /[\s]EI(?=[\s]|$)/g;
          re.lastIndex = eiPos;
          const m = re.exec(s);
          eiPos = m ? m.index + m[0].length : s.length;
          this.i = eiPos;
          ops.push({ op: 'BI', operands: [], start: opStart, end: this.i });
          operands = []; opStart = -1;
          continue;
        }
        ops.push({ op: tok.v, operands, start: opStart, end: this.i });
        operands = []; opStart = -1;
      } else {
        operands.push(tok);
      }
    }
    return ops;
  }
}

export function parseContentStream(content: string): CsOp[] {
  return new CsParser(content).parseOps();
}

// ---- serialization helpers ----
function fmtNum(n: number): string {
  if (Number.isInteger(n)) return String(n);
  return String(Math.round(n * 10000) / 10000);
}
function bytesToHex(bytes: number[]): string {
  return '<' + bytes.map(b => b.toString(16).padStart(2, '0')).join('') + '>';
}
function serializeToken(t: CsToken): string {
  switch (t.t) {
    case 'num': return t.raw;
    case 'name': return '/' + t.v.replace(/[^!-~]|[()<>[\]{}/%#]/g, c => '#' + c.charCodeAt(0).toString(16).padStart(2, '0'));
    case 'str': return bytesToHex(t.bytes);
    case 'arr': return '[' + t.items.map(serializeToken).join(' ') + ']';
    case 'dict': return '<<' + t.entries.map(([k, v]) => '/' + k + ' ' + serializeToken(v)).join(' ') + '>>';
    case 'kw': return t.v;
  }
}

// ============================================================================
// 2) Font information (code ↔ Unicode ↔ glyph)
// ============================================================================

export interface PdfFontInfo {
  /** key ภายในเอกสาร (ref ของ font dict) */
  id: string;
  ref: PDFRef | null;
  dict: PDFDict;
  baseFont: string;
  /** ชื่อฟอนต์ที่อ่านง่าย (ตัด prefix subset ABCDEF+ ออก) */
  displayName: string;
  subtype: string;
  isCID: boolean;
  bytesPerCode: 1 | 2;
  isSubset: boolean;
  embedded: boolean;
  /** code → Unicode */
  toUni: Map<number, string>;
  /** code → width (หน่วย 1/1000 ของขนาดฟอนต์) */
  widthOf: (code: number) => number;
  /** code → GID (null = ไม่รู้) */
  codeToGid: (code: number) => number | null;
  gidToCode: (gid: number) => number | null;
  program: any | null;
  programBytes: Uint8Array | null;
  editable: boolean;
  reason?: string;
  /** รหัสที่เอกสารใช้อยู่จริง (พิสูจน์แล้วว่าวาดได้) */
  usedCodes: Set<number>;
  /** ฟอนต์ตัวหนา */
  bold: boolean;
  /** มีการซ่อมตาราง ToUnicode เพิ่มเติมหลังโหลด (บันทึกกลับลงไฟล์ตอนเซฟด้วย) */
  toUniRepaired?: boolean;
}

/** ชื่อฟอนต์ → ฟอนต์มาตรฐาน 14 ตัวของ PDF (รวมชื่อแทนที่พบบ่อย เช่น Arial = Helvetica) — null ถ้าไม่ใช่ */
function standardFontFor(name: string): StandardFonts | null {
  const n = name.replace(/[\s_]/g, '').toLowerCase();
  const bold = /bold|,bd/.test(n), italic = /italic|oblique|,it/.test(n);
  if (/^(helvetica|arial)/.test(n)) return bold && italic ? StandardFonts.HelveticaBoldOblique : bold ? StandardFonts.HelveticaBold : italic ? StandardFonts.HelveticaOblique : StandardFonts.Helvetica;
  if (/^times/.test(n)) return bold && italic ? StandardFonts.TimesRomanBoldItalic : bold ? StandardFonts.TimesRomanBold : italic ? StandardFonts.TimesRomanItalic : StandardFonts.TimesRoman;
  if (/^courier/.test(n)) return bold && italic ? StandardFonts.CourierBoldOblique : bold ? StandardFonts.CourierBold : italic ? StandardFonts.CourierOblique : StandardFonts.Courier;
  return null;
}

function stripSubsetPrefix(name: string): string {
  return name.replace(/^\/?/, '').replace(/^[A-Z]{6}\+/, '').replace(/#20/g, ' ');
}

function parseToUnicodeCMap(text: string): Map<number, string> {
  const map = new Map<number, string>();
  const clean = text.replace(/%[^\r\n]*/g, '');
  const hexToStr = (rawHex: string) => {
    const hex = rawHex.replace(/\s+/g, '');
    if (!hex) return '';
    if (hex.length <= 2) return String.fromCharCode(parseInt(hex, 16));
    const padded = hex.length % 4 === 0 ? hex : hex.padStart(Math.ceil(hex.length / 4) * 4, '0');
    let out = '';
    for (let i = 0; i + 4 <= padded.length; i += 4) out += String.fromCharCode(parseInt(padded.slice(i, i + 4), 16));
    return out;
  };
  for (const block of clean.match(/beginbfchar([\s\S]*?)endbfchar/g) || []) {
    for (const m of block.matchAll(/<([0-9a-fA-F\s]+)>\s*<([0-9a-fA-F\s]*)>/g)) {
      const codeHex = m[1].replace(/\s+/g, '');
      if (!codeHex) continue;
      map.set(parseInt(codeHex, 16), hexToStr(m[2]));
    }
  }
  for (const block of clean.match(/beginbfrange([\s\S]*?)endbfrange/g) || []) {
    for (const m of block.matchAll(/<([0-9a-fA-F\s]+)>\s*<([0-9a-fA-F\s]+)>\s*(<[0-9a-fA-F\s]*>|\[[^\]]*\])/g)) {
      const loHex = m[1].replace(/\s+/g, '');
      const hiHex = m[2].replace(/\s+/g, '');
      if (!loHex || !hiHex) continue;
      const lo = parseInt(loHex, 16);
      const hi = parseInt(hiHex, 16);
      if (hi < lo || hi - lo > 65535) continue;
      if (m[3].startsWith('[')) {
        const items = [...m[3].matchAll(/<([0-9a-fA-F\s]*)>/g)].map(x => hexToStr(x[1]));
        for (let c = lo; c <= hi; c++) if (items[c - lo] !== undefined) map.set(c, items[c - lo]);
      } else {
        const baseHex = m[3].slice(1, -1);
        const base = hexToStr(baseHex);
        if (!base.length) continue;
        const last = base.charCodeAt(base.length - 1);
        for (let c = lo; c <= hi; c++) map.set(c, base.slice(0, -1) + String.fromCharCode(last + (c - lo)));
      }
    }
  }
  return map;
}

/** ชื่อ glyph มาตรฐาน Adobe Glyph List (AGL) สำหรับภาษาไทยครบทุกตัว (U+0E01–U+0E5B) */
const THAI_AGL_NAMES: Record<string, string> = {
  kokaithai: 'ก', khokhaithai: 'ข', khokhuatthai: 'ฃ', khokhwaithai: 'ค', khokhonthai: 'ฅ',
  khorakhangthai: 'ฆ', ngonguthai: 'ง', chochanthai: 'จ', chochingthai: 'ฉ', chochangthai: 'ช',
  sosothai: 'ซ', chochoethai: 'ฌ', yoyingthai: 'ญ', dochadathai: 'ฎ', topatakthai: 'ฏ',
  thothanthai: 'ฐ', thonangmonthothai: 'ฑ', thophuthaothai: 'ฒ', nonenthai: 'ณ', dodekthai: 'ด',
  totaothai: 'ต', thothungthai: 'ถ', thothahanthai: 'ท', thothongthai: 'ธ', nonuthai: 'น',
  bobaimaithai: 'บ', poplathai: 'ป', phophungthai: 'ผ', fofathai: 'ฝ', phophanthai: 'พ',
  fofanthai: 'ฟ', phosamphaothai: 'ภ', momathai: 'ม', yoyakthai: 'ย', roruathai: 'ร',
  ruthai: 'ฤ', lolingthai: 'ล', luthai: 'ฦ', wowaenthai: 'ว', sosalathai: 'ศ',
  sorusithai: 'ษ', sosuathai: 'ส', hohipthai: 'ห', lochulathai: 'ฬ', oangthai: 'อ',
  honokhukthai: 'ฮ', paiyannoithai: 'ฯ', saraathai: 'ะ', maihanakatthai: 'ั', saraaathai: 'า',
  saraamthai: 'ำ', saraithai: 'ิ', saraiithai: 'ี', sarauethai: 'ึ', saraueethai: 'ื',
  sarauthai: 'ุ', sarauuthai: 'ู', phinthuthai: 'ฺ', bahtthai: '฿', saraethai: 'เ',
  saraaethai: 'แ', saraothai: 'โ', saraaimaimuanthai: 'ใ', saraaimaimalaithai: 'ไ',
  lakkhangyaothai: 'ๅ', maiyamokthai: 'ๆ', maitaikhuthai: '็', maiekthai: '่',
  maithothai: '้', maitrithai: '๊', maichattawathai: '๋', thanthakhatthai: '์',
  nikhahitthai: 'ํ', yamakkanthai: '๎', fongmanthai: '๏', zerothai: '๐',
  onethai: '๑', twothai: '๒', threethai: '๓', fourthai: '๔', fivethai: '๕',
  sixthai: '๖', seventhai: '๗', eightthai: '๘', ninethai: '๙',
  angkhankhuthai: '๚', khomutthai: '๛',
};

function normalizeThaiPua(s: string): string {
  if (![...s].some(c => THAI_PUA_MAP[c.codePointAt(0)!])) return s;
  return [...s].map(c => THAI_PUA_MAP[c.codePointAt(0)!] ?? c).join('');
}

/** post v1 (ตาราง Mac 258 ตัวตามลำดับ GID) และ v3 (ไม่มีชื่อ) ห้ามใช้เดาชื่อ glyph ของฟอนต์ subset */
function hasReliableGlyphNames(program: any): boolean {
  const v = program?.post?.version;
  if (v === 1 || v === 0x00010000 || v === 3 || v === 0x00030000) return false;
  return true;
}

/** ชื่อ glyph → Unicode (เช่น uni0E48.small → ่, phophungthai → ผ) ใช้เมื่อไม่มี ToUnicode ของ glyph นั้น */
function unicodeFromGlyphName(name: string | undefined | null): string | null {
  if (!name) return null;
  const base = name.split(/[._]/)[0];
  if (!base) return null;
  const uni = /^uni((?:[0-9A-Fa-f]{4})+)$/.exec(base);
  if (uni) {
    let out = '';
    for (let i = 0; i < uni[1].length; i += 4) out += String.fromCharCode(parseInt(uni[1].slice(i, i + 4), 16));
    return normalizeThaiPua(out);
  }
  const u = /^u([0-9A-Fa-f]{4,6})$/.exec(base);
  if (u) return normalizeThaiPua(String.fromCodePoint(parseInt(u[1], 16)));
  if (/^[A-Za-z]$/.test(base)) return base;
  const agl: Record<string, string> = {
    space: ' ', nbspace: ' ', period: '.', comma: ',', hyphen: '-', minus: '-', endash: '–', emdash: '—',
    slash: '/', backslash: '\\', colon: ':', semicolon: ';', exclam: '!', question: '?',
    percent: '%', ampersand: '&', plus: '+', equal: '=', at: '@', asterisk: '*', numbersign: '#',
    dollar: '$', underscore: '_', quotedbl: '"', quotesingle: "'", quoteleft: '‘', quoteright: '’',
    quotedblleft: '“', quotedblright: '”', bullet: '•',
    zero: '0', one: '1', two: '2', three: '3', four: '4', five: '5', six: '6', seven: '7', eight: '8', nine: '9',
    parenleft: '(', parenright: ')', bracketleft: '[', bracketright: ']', braceleft: '{', braceright: '}',
    less: '<', greater: '>', bar: '|',
  };
  return agl[base] ?? THAI_AGL_NAMES[base.toLowerCase()] ?? null;
}

const WIN_ANSI_EXTRA: Record<number, string> = { 0x80: '€', 0x91: '‘', 0x92: '’', 0x93: '“', 0x94: '”', 0x95: '•', 0x96: '–', 0x97: '—' };

let fontkitCache: any = null;
async function getFontkit() {
  if (!fontkitCache) {
    const mod: any = await import('@pdf-lib/fontkit');
    fontkitCache = mod.default || mod;
  }
  return fontkitCache;
}

async function loadFontInfo(doc: PDFDocument, ref: PDFRef | null, dict: PDFDict): Promise<PdfFontInfo> {
  const ctx = doc.context;
  const subtype = dict.get(PDFName.of('Subtype'))?.toString() || '';
  const baseFont = dict.get(PDFName.of('BaseFont'))?.toString().replace(/^\//, '') || '(ไม่ทราบชื่อ)';
  const displayName = stripSubsetPrefix(baseFont);
  const isSubset = /^[A-Z]{6}\+/.test(baseFont);
  const isCID = subtype === '/Type0';
  const info: PdfFontInfo = {
    id: ref ? `${ref.objectNumber}_${ref.generationNumber}` : `inline_${Math.random().toString(36).slice(2)}`,
    ref, dict, baseFont, displayName, subtype, isCID,
    bytesPerCode: isCID ? 2 : 1,
    isSubset, embedded: false,
    toUni: new Map(), widthOf: () => 500,
    codeToGid: () => null, gidToCode: () => null,
    program: null, programBytes: null,
    editable: true, usedCodes: new Set(), bold: false,
  };

  // ToUnicode
  const tu = dict.lookup(PDFName.of('ToUnicode'));
  if (tu instanceof PDFRawStream) {
    try { info.toUni = parseToUnicodeCMap(bytesToBinaryString(decodePDFRawStream(tu).decode())); } catch { /* ignore */ }
  }

  let descriptor: PDFDict | undefined;
  if (isCID) {
    const enc = dict.get(PDFName.of('Encoding'))?.toString();
    if (enc !== '/Identity-H' && enc !== '/Identity-V') {
      info.editable = false;
      info.reason = `ฟอนต์ใช้การเข้ารหัส ${enc || 'แบบกำหนดเอง'} ซึ่งยังไม่รองรับการแก้ไข`;
    }
    const desc = ctx.lookup(dict.get(PDFName.of('DescendantFonts')));
    const cidFont = desc instanceof PDFArray ? desc.lookup(0) : null;
    if (cidFont instanceof PDFDict) {
      descriptor = cidFont.lookup(PDFName.of('FontDescriptor')) as PDFDict | undefined;
      // ความกว้าง /W และ /DW
      const dw = cidFont.lookup(PDFName.of('DW'));
      const defaultW = dw instanceof PDFNumber ? dw.asNumber() : 1000;
      const wMap = new Map<number, number>();
      const w = cidFont.lookup(PDFName.of('W'));
      if (w instanceof PDFArray) {
        const arr = w.asArray().map(x => ctx.lookup(x));
        for (let k = 0; k < arr.length;) {
          const first = arr[k];
          const second = arr[k + 1];
          if (first instanceof PDFNumber && second instanceof PDFArray) {
            const start = first.asNumber();
            second.asArray().forEach((v, idx) => { const n = ctx.lookup(v); if (n instanceof PDFNumber) wMap.set(start + idx, n.asNumber()); });
            k += 2;
          } else if (first instanceof PDFNumber && second instanceof PDFNumber && arr[k + 2] instanceof PDFNumber) {
            const lo = first.asNumber(); const hi = second.asNumber(); const val = (arr[k + 2] as PDFNumber).asNumber();
            for (let c = lo; c <= hi && c - lo < 65536; c++) wMap.set(c, val);
            k += 3;
          } else k++;
        }
      }
      info.widthOf = (code: number) => wMap.get(code) ?? defaultW;
      // CIDToGIDMap
      const c2g = cidFont.lookup(PDFName.of('CIDToGIDMap'));
      if (c2g instanceof PDFRawStream) {
        const bytes = decodePDFRawStream(c2g).decode();
        const forward = new Map<number, number>();
        const backward = new Map<number, number>();
        for (let cid = 0; cid * 2 + 1 < bytes.length; cid++) {
          const gid = (bytes[cid * 2] << 8) | bytes[cid * 2 + 1];
          if (gid) { forward.set(cid, gid); if (!backward.has(gid)) backward.set(gid, cid); }
        }
        info.codeToGid = code => forward.get(code) ?? null;
        info.gidToCode = gid => backward.get(gid) ?? null;
      } else {
        info.codeToGid = code => code;
        info.gidToCode = gid => gid;
      }
    }
  } else {
    // simple font
    descriptor = dict.lookup(PDFName.of('FontDescriptor')) as PDFDict | undefined;
    const firstChar = (dict.lookup(PDFName.of('FirstChar')) as PDFNumber | undefined)?.asNumber?.() ?? 0;
    const widths = dict.lookup(PDFName.of('Widths'));
    const wArr = widths instanceof PDFArray ? widths.asArray().map(x => { const n = ctx.lookup(x); return n instanceof PDFNumber ? n.asNumber() : 0; }) : [];
    info.widthOf = (code: number) => wArr[code - firstChar] ?? 500;
    if (subtype === '/Type3') { info.editable = false; info.reason = 'ฟอนต์ Type3 (วาด glyph ด้วยคำสั่งกราฟิก) แก้ไขข้อความไม่ได้'; }
    // ถ้าไม่มี ToUnicode ใช้ WinAnsi พื้นฐาน + ถอดตาราง /Differences ด้วยชื่อ glyph (รวม AGL ภาษาไทย)
    if (info.toUni.size === 0) {
      for (let c = 32; c < 256; c++) info.toUni.set(c, WIN_ANSI_EXTRA[c] ?? String.fromCharCode(c));
      const enc = dict.lookup(PDFName.of('Encoding'));
      const diffs = enc instanceof PDFDict ? enc.lookup(PDFName.of('Differences')) : undefined;
      if (diffs instanceof PDFArray) {
        let code = 0;
        let unresolved = 0;
        for (const item of diffs.asArray()) {
          const val = ctx.lookup(item);
          if (val instanceof PDFNumber) {
            code = val.asNumber();
          } else if (val instanceof PDFName) {
            const gName = val.toString().replace(/^\//, '');
            const u = unicodeFromGlyphName(gName);
            if (u) info.toUni.set(code, u);
            else { info.toUni.delete(code); unresolved++; }
            code++;
          }
        }
        if (unresolved > 0) {
          info.editable = false;
          info.reason = 'ฟอนต์ใช้ Encoding แบบกำหนดเอง (Differences) ที่มีชื่อ glyph ไม่รู้จัก และไม่มี ToUnicode';
        }
      }
    }
    // ฟอนต์มาตรฐาน 14 ตัวที่ไม่มี /Widths (เช่น Helvetica ที่ไม่ฝัง): ใช้ความกว้างจริงตามมาตรฐาน แทนค่าเดา 500
    // (ตำแหน่ง/กรอบของตัวอักษรตรงกับที่โปรแกรมอ่านแสดง)
    if (!wArr.length) {
      const std = standardFontFor(displayName);
      if (std) {
        const emb = StandardFontEmbedder.for(std as unknown as Parameters<typeof StandardFontEmbedder.for>[0]);
        info.widthOf = (code: number) => {
          const ch = info.toUni.get(code);
          if (!ch) return 500;
          try { return emb.widthOfTextAtSize(ch, 1000); } catch { return 500; }
        };
      }
    }
  }

  // font program ที่ฝังอยู่
  // น้ำหนักฟอนต์ (ตัวหนา): จากชื่อฟอนต์ หรือ FontWeight / ForceBold ใน FontDescriptor
  info.bold = /bold|black|heavy|semibold|demibold|,bd\b/i.test(displayName);
  if (descriptor instanceof PDFDict) {
    const fw = descriptor.lookup(PDFName.of('FontWeight'));
    if (fw instanceof PDFNumber && fw.asNumber() >= 600) info.bold = true;
    const flags = descriptor.lookup(PDFName.of('Flags'));
    if (flags instanceof PDFNumber && (flags.asNumber() & (1 << 18))) info.bold = true;
  }
  if (descriptor instanceof PDFDict) {
    const ff = descriptor.lookup(PDFName.of('FontFile2')) || descriptor.lookup(PDFName.of('FontFile3')) || descriptor.lookup(PDFName.of('FontFile'));
    if (ff instanceof PDFRawStream) {
      info.embedded = true;
      try {
        const bytes = decodePDFRawStream(ff).decode();
        info.programBytes = bytes;
        const fontkit = await getFontkit();
        info.program = fontkit.create(bytes);
      } catch { info.program = null; }
    }
  }
  if (!info.embedded && info.editable) {
    info.editable = false;
    info.reason = 'ฟอนต์ไม่ได้ฝังอยู่ในไฟล์ — ถ้าแก้ไข โปรแกรมอ่านแต่ละตัวจะใช้ฟอนต์ทดแทนต่างกัน';
  }
  // ค่า ToUnicode ที่ไม่มีความหมาย (Chrome/Skia เขียน U+0000 ให้ glyph รูปสำรอง) ถือว่า "ไม่ทราบ"
  for (const [code, u] of info.toUni) if (!u || u === '\u0000' || u === '�') info.toUni.delete(code);
  // เติม Unicode จากชื่อ glyph สำหรับรหัสที่ ToUnicode ไม่มี (เฉพาะฟอนต์ที่มีชื่อ glyph จริง ไม่ใช่ post v1 ของ Mac)
  if (info.program && isCID && hasReliableGlyphNames(info.program)) {
    const n = info.program.numGlyphs || 0;
    for (let gid = 1; gid < n; gid++) {
      const code = info.gidToCode(gid);
      if (code === null || info.toUni.has(code)) continue;
      try {
        const u = unicodeFromGlyphName(info.program.getGlyph(gid)?.name);
        if (u) info.toUni.set(code, u);
      } catch { /* ignore */ }
    }
  }
  // ฟอนต์ไทยของ Windows (Tahoma, Angsana, Browallia, Cordia...) เก็บวรรณยุกต์/สระรูปเยื้อง-ตัวต่ำไว้ที่
  // Private Use Area (U+F700–U+F71A) — แปลงเป็นอักษรไทยมาตรฐาน มิฉะนั้นช่องพิมพ์แสดงเป็น □
  // รหัส glyph เดิมยังอยู่ จึงยังใช้เป็น "รูปสำรอง" ตามบริบทได้เหมือนวรรณยุกต์ตัวเล็กของ GSUB
  for (const [code, u] of info.toUni) {
    if (![...u].some(c => THAI_PUA_MAP[c.codePointAt(0)!])) continue;
    info.toUni.set(code, [...u].map(c => THAI_PUA_MAP[c.codePointAt(0)!] ?? c).join(''));
  }
  // น้ำหนักฟอนต์จากตัวฟอนต์ที่ฝัง (ชื่อใน PDF อาจเป็นชื่อกลาง ๆ เช่น "CIDFont+F2" จาก Microsoft Print to PDF)
  if (info.program) {
    try {
      const wt = info.program['OS/2']?.usWeightClass;
      const sub = `${info.program.subfamilyName || ''} ${info.program.postscriptName || ''}`;
      if ((typeof wt === 'number' && wt >= 600) || /bold|black|heavy/i.test(sub)) info.bold = true;
      else if (typeof wt === 'number' && wt > 0) info.bold = false;
    } catch { /* ignore */ }
  }
  return info;
}

/** Microsoft/Apple Thai Private Use Area (U+F700–U+F71A) → อักษรไทยมาตรฐาน (เหมือนใน pdfToolsCore) */
const THAI_PUA_MAP: Record<number, string> = {
  0xF700: 'ฐ', 0xF701: 'ิ', 0xF702: 'ี', 0xF703: 'ึ', 0xF704: 'ื',
  0xF705: '่', 0xF706: '้', 0xF707: '๊', 0xF708: '๋', 0xF709: '์',
  0xF70A: '่', 0xF70B: '้', 0xF70C: '๊', 0xF70D: '๋', 0xF70E: '์',
  0xF70F: 'ญ', 0xF710: 'ั', 0xF711: 'ํ', 0xF712: '็', 0xF713: '่',
  0xF714: '้', 0xF715: '๊', 0xF716: '๋', 0xF717: '์', 0xF718: 'ุ',
  0xF719: 'ู', 0xF71A: 'ฺ',
};

/** ลายเซ็นของเส้นขอบ glyph (คำสั่ง + พิกัดเทียบจุดแรก แบบปรับสเกลเป็น 1000 em) — glyph ที่ต่างกันแค่ตำแหน่งหรือ unitsPerEm จะได้ลายเซ็นเดียวกัน */
function relOutlineSig(glyph: any, scale = 1): string {
  const cmds = glyph?.path?.commands || [];
  if (!cmds.length) return '';
  const [x0, y0] = cmds[0].args;
  return cmds.map((c: any) => c.command + c.args.map((v: number, i: number) => Math.round((v - (i % 2 ? y0 : x0)) * scale)).join(',')).join(';');
}

function outlineSignature(glyph: any): string {
  return relOutlineSig(glyph, 1);
}

/**
 * กู้ Unicode ของ glyph ที่เอกสารใช้แต่ไม่มี ToUnicode โดยต้อง "พิสูจน์ได้" เท่านั้น:
 * เส้นขอบเหมือน glyph ที่รู้ Unicode แล้วทุกจุด (ต่างกันแค่ตำแหน่ง เช่น วรรณยุกต์ยกสูงบนสระ)
 * ตัวที่พิสูจน์ไม่ได้จะแสดงเป็น � และจะไม่ถูกแตะถ้าผู้ใช้ไม่แก้ส่วนนั้น
 */
function recoverUnknownGlyphs(font: PdfFontInfo) {
  if (!font.program) return;
  const unknown = [...font.usedCodes].filter(c => !font.toUni.has(c) || font.toUni.get(c) === '�');
  if (!unknown.length) return;
  // cmap ของตัวฟอนต์เอง (gid → Unicode) — ใช้กับ glyph ที่ไฟล์ไม่ได้ระบุใน ToUnicode
  // รองรับทั้ง Unicode ปกติ, Thai PUA (U+F700–U+F71A ของฟอนต์ Windows) และ Symbol-TIS620 (U+F0A1–U+F0FB)
  const cmapRev = new Map<number, string>();
  const isThaiNamed = /angsana|cordia|browallia|dillenia|freesia|iris|jasmine|kodchiang|lily|sarabun|tahoma|leelawadee|thai|kanit|prompt|noto.*thai/i.test(font.displayName);
  try {
    for (const cp of font.program.characterSet || []) {
      const gid = font.program.glyphForCodePoint(cp)?.id;
      if (!gid || cmapRev.has(gid) || cp < 0x20 || cp === 0xFFFF) continue;
      if (THAI_PUA_MAP[cp]) {
        cmapRev.set(gid, THAI_PUA_MAP[cp]);
      } else if (isThaiNamed && cp >= 0xF0A1 && cp <= 0xF0FB && cp !== 0xF0DB && cp !== 0xF0DC && cp !== 0xF0DD && cp !== 0xF0DE) {
        cmapRev.set(gid, String.fromCharCode(0x0E00 + (cp - 0xF0A0)));
      } else if (!(cp >= 0xE000 && cp <= 0xF8FF)) {
        cmapRev.set(gid, String.fromCodePoint(cp));
      }
    }
  } catch { /* ignore */ }
  const knownMarks = new Map<string, string>();
  const knownExact = new Map<string, string>();
  for (const [code, u] of font.toUni) {
    if (!u || u === '\uFFFD') continue;
    const gid = font.codeToGid(code);
    if (gid === null) continue;
    try {
      const g = font.program.getGlyph(gid);
      const s = outlineSignature(g);
      if (!s) continue;
      if (/^[ัิ-ฺ็-๎]$/.test(u)) knownMarks.set(s, u);
      const key = `${s}|${Math.round(g.advanceWidth || 0)}`;
      if (!knownExact.has(key)) knownExact.set(key, u);
    } catch { /* ignore */ }
  }
  for (const code of unknown) {
    const gid = font.codeToGid(code);
    let u: string | undefined;
    if (gid !== null) {
      try {
        const g = font.program.getGlyph(gid);
        const s = outlineSignature(g);
        if (s) {
          u = knownMarks.get(s) ?? knownExact.get(`${s}|${Math.round(g.advanceWidth || 0)}`);
        }
        if (!u && hasReliableGlyphNames(font.program)) u = unicodeFromGlyphName(g?.name) ?? undefined;
      } catch { /* ignore */ }
    }
    if (!u && gid !== null) u = cmapRev.get(gid);
    if (!u && gid !== null) u = classifyMaiEk(font.program, gid);
    font.toUni.set(code, u ?? '�');
  }
}

/**
 * ไม้เอกรูปสำรอง (ยกสูง/เยื้องซ้าย) ที่ subset ไม่มีไม้เอกปกติให้เทียบ: ไม้เอกเป็นเครื่องหมายเดียวของไทย
 * ที่เป็นเส้นตั้งสั้นเส้นเดียว (ไม้โทเป็นเส้นโค้ง, การันต์/นิคหิตเป็นวง) — ตรวจ: ไม่มีความกว้าง (วางทับตัวก่อนหน้า),
 * อยู่สูงเหนือตัวอักษร, เส้นขอบวงเดียว, แคบกว่าสูงชัดเจน
 */
function classifyMaiEk(program: any, gid: number): string | undefined {
  try {
    const g = program.getGlyph(gid);
    const upm = program.unitsPerEm || 1000;
    const b = g?.bbox;
    const cmds = g?.path?.commands || [];
    if (!b || !cmds.length || g.advanceWidth !== 0) return undefined;
    const contours = cmds.filter((c: any) => c.command === 'moveTo').length;
    const w = b.maxX - b.minX, h = b.maxY - b.minY;
    if (contours === 1 && b.minY > upm * 0.4 && h > upm * 0.05 && w < h * 0.7) return '่';
  } catch { /* ignore */ }
  return undefined;
}

/**
 * ใช้ GSUB ของฟอนต์ฉบับเต็มหาว่า glyph รูปสำรองแต่ละตัว (ไม่มีใน cmap) แทนตัวอักษรไทยตัวไหน
 * โดยจัดรูปพยัญชนะ + สระบน/ล่าง + วรรณยุกต์ ทุกแบบแล้วดูว่า shaping engine เลือก glyph ใด
 */
function alternatesFromLayout(full: any): Map<number, string> {
  const out = new Map<number, string>();
  const cons = Array.from({ length: 0x0E2E - 0x0E01 + 1 }, (_, i) => String.fromCharCode(0x0E01 + i));
  const uppers = ['', 'ั', 'ิ', 'ี', 'ึ', 'ื', '็'];
  const lowers = ['', 'ุ', 'ู', 'ฺ'];
  const tones = ['', '่', '้', '๊', '๋', '์', 'ํ'];
  for (const c of cons) for (const lo of lowers) for (const up of uppers) for (const t of tones) {
    if (!lo && !up && !t) continue;
    try {
      const run = full.layout(c + lo + up + t);
      for (const g of run.glyphs) {
        // รูปสำรองหรือ ligature (เช่น สระอี+ไม้โท เป็น glyph เดียว) — เก็บตามลำดับ code point ที่ glyph นั้นแทน
        if (g.codePoints?.length && !out.has(g.id)) out.set(g.id, String.fromCodePoint(...g.codePoints));
      }
    } catch { /* ignore */ }
  }
  return out;
}

// ============================================================================
// 2.5) กู้ตัวอักษรไทยจากภาพเส้นขอบ glyph จริงเทียบกับฟอนต์ในเบราว์เซอร์ (Canvas)
//      แก้ปัญหาฟอนต์ AngsanaNew / AngsanaNew-Bold ฯลฯ ที่ PDF ตัด ToUnicode และ cmap ทิ้ง
//      หรือเขียน ToUnicode ผิด (เช่น "จ" → "V", "ก/ง/น/ผ" → U+FFFD) โดยทำงานอัตโนมัติทันทีที่เปิดไฟล์
// ============================================================================

interface GlyphBitmap {
  w: number;
  h: number;
  alpha: Uint8Array;
  norm: number;
  inkW: number;
  inkH: number;
  inkMinY: number;
  inkMaxY: number;
}

interface CanvasFontRefSet {
  baseRefs: { ch: string; bmp: GlyphBitmap; isThai: boolean }[];
  upperMarkRefs: { ch: string; bmp: GlyphBitmap }[];
  lowerMarkRefs: { ch: string; bmp: GlyphBitmap }[];
  refByChar: Map<string, GlyphBitmap>;
  canvasFontSize: number;
  baseY: number;
  size: number;
  /** ความสูง ink (px) ของตัวอ้างอิงแต่ละตัวบน canvas ใช้เทียบสเกลกับ PDF font */
  measureCharHeight: (ch: string) => number | null;
}

const canvasRefCache = new Map<string, CanvasFontRefSet>();

const THAI_BASE_CHARS = [
  ...'กขฃคฅฆงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรฤลฦวศษสหฬอฮ',
  ...'ฯะาำ฿เแโใไๅๆ๐๑๒๓๔๕๖๗๘๙',
];
const THAI_UPPER_MARKS = [...'ัิีึื็่้๊๋์ํ'];
const THAI_LOWER_MARKS = [...'ฺุู'];
const ASCII_BASE_CHARS = [
  ...'0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz',
  ...'.,-/:()[]%+&@#*=?!\'\"',
];

function extractBitmap(
  ctx: CanvasRenderingContext2D,
  size: number,
  centerHoriz: boolean,
  centerVert: boolean
): GlyphBitmap | null {
  const img = ctx.getImageData(0, 0, size, size).data;
  let minX = size, minY = size, maxX = -1, maxY = -1;
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      const a = img[(y * size + x) * 4 + 3];
      if (a > 24) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }
  if (maxX < minX || maxY < minY) return null;
  const inkW = maxX - minX + 1;
  const inkH = maxY - minY + 1;
  const shiftX = centerHoriz ? Math.round(size / 2 - (minX + maxX) / 2) : 0;
  const shiftY = centerVert ? Math.round(size / 2 - (minY + maxY) / 2) : 0;
  const alpha = new Uint8Array(size * size);
  let sumSq = 0;
  for (let y = minY; y <= maxY; y++) {
    const ny = y + shiftY;
    if (ny < 0 || ny >= size) continue;
    for (let x = minX; x <= maxX; x++) {
      const nx = x + shiftX;
      if (nx < 0 || nx >= size) continue;
      const a = img[(y * size + x) * 4 + 3];
      alpha[ny * size + nx] = a;
      sumSq += a * a;
    }
  }
  const norm = Math.sqrt(sumSq);
  if (norm < 1e-3) return null;
  return { w: size, h: size, alpha, norm, inkW, inkH, inkMinY: minY, inkMaxY: maxY };
}

function buildCanvasFontStack(font: PdfFontInfo): { fontStr: string; cacheKey: string } {
  let rawFam = '';
  try { const v = font.program?.familyName; if (typeof v === 'string') rawFam = v; } catch { /* ignore */ }
  const cleanDisp = font.displayName
    .replace(/[-,]?(BoldItalic|BoldOblique|Bold|Italic|Oblique|Regular|Medium|SemiBold|Light|MT|PSMT|BD|IT)+$/gi, '')
    .trim();
  const spacedDisp = cleanDisp.replace(/([a-z])([A-Z])/g, '$1 $2');
  const names: string[] = [];
  const add = (n: string) => { const t = n.trim(); if (t && !names.includes(t)) names.push(t); };
  if (rawFam) add(rawFam);
  if (spacedDisp) add(spacedDisp);
  if (cleanDisp) add(cleanDisp);
  // ชื่อตระกูลทดแทนของฟอนต์ไทยยอดนิยมบน Windows (AngsanaNew ↔ Angsana New ↔ AngsanaUPC)
  const low = `${rawFam} ${cleanDisp}`.toLowerCase();
  if (/angsana/.test(low)) { add('Angsana New'); add('AngsanaUPC'); }
  if (/cordia/.test(low)) { add('Cordia New'); add('CordiaUPC'); }
  if (/browallia/.test(low)) { add('Browallia New'); add('BrowalliaUPC'); }
  if (/sarabun/.test(low)) { add('TH SarabunPSK'); add('TH Sarabun New'); add('Sarabun'); }
  if (/tahoma/.test(low)) add('Tahoma');
  if (/leelawadee/.test(low)) { add('Leelawadee UI'); add('Leelawadee'); }
  add('Sarabun');
  add('Tahoma');
  const italic = /italic|oblique|,it\b/i.test(font.displayName);
  const weight = font.bold ? '700' : '400';
  const style = italic ? 'italic' : 'normal';
  const families = names.map(n => `"${n.replace(/"/g, '')}"`).join(', ') + ', sans-serif';
  return { fontStr: `${style} ${weight} {SIZE}px ${families}`, cacheKey: `${style}|${weight}|${families}` };
}

function getCanvasFontRefSet(font: PdfFontInfo): CanvasFontRefSet | null {
  if (typeof document === 'undefined') return null;
  const { fontStr, cacheKey } = buildCanvasFontStack(font);
  const cached = canvasRefCache.get(cacheKey);
  if (cached) return cached;

  const size = 56;
  const baseY = 39;
  const canvas = document.createElement('canvas');
  canvas.width = size;
  canvas.height = size;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return null;

  const drawChar = (ch: string, px: number, centerVert: boolean): GlyphBitmap | null => {
    ctx.clearRect(0, 0, size, size);
    ctx.fillStyle = '#000';
    ctx.font = fontStr.replace('{SIZE}', String(px));
    ctx.textAlign = 'center';
    ctx.textBaseline = 'alphabetic';
    ctx.fillText(ch, size / 2, baseY);
    return extractBitmap(ctx, size, true, centerVert);
  };

  // ปรับขนาด font บน canvas ให้พยัญชนะไทย ("บ") สูง ~24px เสมอ (แก้ปัญหา AngsanaNew ตัวเล็กกว่า Sarabun มาก)
  const probe = drawChar('บ', 64, false) || drawChar('ก', 64, false);
  const targetH = 24;
  const canvasFontSize = probe && probe.inkH > 4
    ? Math.max(20, Math.min(120, Math.round(64 * (targetH / probe.inkH))))
    : 48;

  const refByChar = new Map<string, GlyphBitmap>();
  const baseRefs: { ch: string; bmp: GlyphBitmap; isThai: boolean }[] = [];
  for (const ch of THAI_BASE_CHARS) {
    const bmp = drawChar(ch, canvasFontSize, false);
    if (bmp) { baseRefs.push({ ch, bmp, isThai: true }); refByChar.set(ch, bmp); }
  }
  for (const ch of ASCII_BASE_CHARS) {
    const bmp = drawChar(ch, canvasFontSize, false);
    if (bmp) { baseRefs.push({ ch, bmp, isThai: false }); refByChar.set(ch, bmp); }
  }

  // วาดสระบน/ล่างและวรรณยุกต์โดยวาดบน "อ" แล้วลบพิกเซลของ "อ" ออก เพื่อไม่ให้ DirectWrite/HarfBuzz วาดวงกลมประ (◌)
  const drawMarkClean = (mark: string): GlyphBitmap | null => {
    ctx.clearRect(0, 0, size, size);
    ctx.fillStyle = '#000';
    ctx.font = fontStr.replace('{SIZE}', String(canvasFontSize));
    ctx.textAlign = 'center';
    ctx.textBaseline = 'alphabetic';
    ctx.fillText('อ', size / 2, baseY);
    const baseData = new Uint8Array(ctx.getImageData(0, 0, size, size).data);

    ctx.clearRect(0, 0, size, size);
    ctx.fillText('อ' + mark, size / 2, baseY);
    const combImg = ctx.getImageData(0, 0, size, size);
    const d = combImg.data;
    for (let i = 0; i < d.length; i += 4) {
      const diff = d[i + 3] - baseData[i + 3];
      d[i + 3] = diff > 24 ? diff : 0;
    }
    ctx.putImageData(combImg, 0, 0);
    return extractBitmap(ctx, size, true, true);
  };

  const upperMarkRefs: { ch: string; bmp: GlyphBitmap }[] = [];
  for (const ch of THAI_UPPER_MARKS) {
    const bmp = drawMarkClean(ch);
    if (bmp) { upperMarkRefs.push({ ch, bmp }); refByChar.set(ch, bmp); }
  }
  const lowerMarkRefs: { ch: string; bmp: GlyphBitmap }[] = [];
  for (const ch of THAI_LOWER_MARKS) {
    const bmp = drawMarkClean(ch);
    if (bmp) { lowerMarkRefs.push({ ch, bmp }); refByChar.set(ch, bmp); }
  }

  const refSet: CanvasFontRefSet = {
    baseRefs,
    upperMarkRefs,
    lowerMarkRefs,
    refByChar,
    canvasFontSize,
    baseY,
    size,
    measureCharHeight: (ch: string) => refByChar.get(ch)?.inkH ?? null,
  };
  canvasRefCache.set(cacheKey, refSet);
  return refSet;
}

function glyphPathBounds(g: any): { minX: number; minY: number; maxX: number; maxY: number } | null {
  const cmds = g?.path?.commands || [];
  if (!cmds.length) return null;
  let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
  for (const c of cmds) {
    const a: number[] = c.args || [];
    for (let i = 0; i + 1 < a.length; i += 2) {
      if (a[i] < minX) minX = a[i];
      if (a[i] > maxX) maxX = a[i];
      if (a[i + 1] < minY) minY = a[i + 1];
      if (a[i + 1] > maxY) maxY = a[i + 1];
    }
  }
  if (!Number.isFinite(minX)) return null;
  return { minX, minY, maxX, maxY };
}

function renderPdfGlyphBitmap(
  ctx: CanvasRenderingContext2D,
  g: any,
  pdfScale: number,
  size: number,
  baseY: number,
  centerVert: boolean
): GlyphBitmap | null {
  const cmds = g?.path?.commands || [];
  const bounds = glyphPathBounds(g);
  if (!cmds.length || !bounds) return null;
  const cx = size / 2 - ((bounds.minX + bounds.maxX) / 2) * pdfScale;
  ctx.clearRect(0, 0, size, size);
  ctx.fillStyle = '#000';
  ctx.beginPath();
  for (const c of cmds) {
    const a: number[] = c.args || [];
    if (c.command === 'moveTo') ctx.moveTo(cx + a[0] * pdfScale, baseY - a[1] * pdfScale);
    else if (c.command === 'lineTo') ctx.lineTo(cx + a[0] * pdfScale, baseY - a[1] * pdfScale);
    else if (c.command === 'quadraticCurveTo') {
      ctx.quadraticCurveTo(cx + a[0] * pdfScale, baseY - a[1] * pdfScale, cx + a[2] * pdfScale, baseY - a[3] * pdfScale);
    } else if (c.command === 'bezierCurveTo') {
      ctx.bezierCurveTo(
        cx + a[0] * pdfScale, baseY - a[1] * pdfScale,
        cx + a[2] * pdfScale, baseY - a[3] * pdfScale,
        cx + a[4] * pdfScale, baseY - a[5] * pdfScale
      );
    } else if (c.command === 'closePath') ctx.closePath();
  }
  ctx.fill('nonzero');
  return extractBitmap(ctx, size, true, centerVert);
}

/** เทียบความเหมือนของภาพ glyph 2 ภาพด้วย Cosine Similarity + หาจุดเลื่อนย่อย (±2px, ±1px) */
function compareGlyphBitmaps(a: GlyphBitmap, b: GlyphBitmap): number {
  const wRatio = Math.min(a.inkW, b.inkW) / Math.max(a.inkW, b.inkW, 1);
  const hRatio = Math.min(a.inkH, b.inkH) / Math.max(a.inkH, b.inkH, 1);
  if (wRatio < 0.55 || hRatio < 0.55) return 0;
  const size = a.w;
  const aa = a.alpha;
  const ba = b.alpha;
  const denom = a.norm * b.norm;
  if (denom < 1e-3) return 0;
  let best = 0;
  for (let dy = -1; dy <= 1; dy++) {
    for (let dx = -2; dx <= 2; dx++) {
      let dot = 0;
      const yStart = Math.max(0, -dy);
      const yEnd = Math.min(size, size - dy);
      const xStart = Math.max(0, -dx);
      const xEnd = Math.min(size, size - dx);
      for (let y = yStart; y < yEnd; y++) {
        const rowA = y * size;
        const rowB = (y + dy) * size + dx;
        for (let x = xStart; x < xEnd; x++) {
          const va = aa[rowA + x];
          if (va) dot += va * ba[rowB + x];
        }
      }
      const score = dot / denom;
      if (score > best) best = score;
    }
  }
  return best;
}

/**
 * กู้ตัวอักษรที่ขาด ToUnicode (U+FFFD) และตรวจแก้ตัวอักษรที่ ToUnicode ชี้ไปที่ ASCII ผิด (เช่น "จ" → "V")
 * โดยเทียบเส้นขอบ glyph จริงใน PDF กับฟอนต์ชื่อเดียวกันบนเบราว์เซอร์ (ทำงานอัตโนมัติใน <30ms ไม่ต้องขอสิทธิ์เพิ่ม)
 */
function recoverGlyphsByCanvas(font: PdfFontInfo) {
  if (typeof document === 'undefined' || !font.program || !font.usedCodes.size) return;
  const unknownCodes = [...font.usedCodes].filter(c => !font.toUni.has(c) || font.toUni.get(c) === '\uFFFD');
  // ทำงานเฉพาะฟอนต์ที่ยังมีรหัสไม่ทราบความหมายจริง ๆ (ฟอนต์ที่ ToUnicode ครบแล้วไม่ต้องเสียเวลาและไม่เสี่ยงแก้ผิด)
  if (!unknownCodes.length) return;
  const hasThai = [...font.toUni.values()].some(u => /[ก-๛]/.test(u));
  const isThaiFont = hasThai || /angsana|cordia|browallia|dillenia|freesia|iris|jasmine|kodchiang|lily|sarabun|tahoma|leelawadee|thai|kanit|prompt/i.test(font.displayName);
  const suspiciousAscii = isThaiFont
    ? [...font.usedCodes].filter(c => {
        const u = font.toUni.get(c);
        return !!u && /^[\x21-\x7E]$/.test(u);
      })
    : [];

  const refs = getCanvasFontRefSet(font);
  if (!refs) return;

  const upm = font.program.unitsPerEm || 1000;
  // คาลิเบรตสเกลจริงจากตัวอักษรที่รู้ความหมายแล้วในฟอนต์นี้ (ทำให้ขนาดตรงเป๊ะทั้ง AngsanaNew, Sarabun, Tahoma)
  const ratios: number[] = [];
  for (const [code, u] of font.toUni) {
    if (!font.usedCodes.has(code) || u.length !== 1 || !/[บรดสมวอตพนกA-Z0-9]/.test(u)) continue;
    const chH = refs.measureCharHeight(u);
    if (!chH || chH < 8) continue;
    const gid = font.isCID ? font.codeToGid(code) : code;
    if (gid === null) continue;
    try {
      const b = glyphPathBounds(font.program.getGlyph(gid));
      if (b && b.maxY - b.minY > upm * 0.1) {
        ratios.push(chH / (b.maxY - b.minY));
        if (ratios.length >= 9) break;
      }
    } catch { /* ignore */ }
  }
  ratios.sort((a, b) => a - b);
  const pdfScale = ratios.length ? ratios[Math.floor(ratios.length / 2)] : refs.canvasFontSize / upm;

  const canvas = document.createElement('canvas');
  canvas.width = refs.size;
  canvas.height = refs.size;
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return;

  const classifyGlyph = (g: any, preferThaiOnly: boolean): { ch: string; score: number } | null => {
    const b = glyphPathBounds(g);
    if (!b) return null;
    const aw = g.advanceWidth || 0;
    const isZeroWidth = aw <= upm * 0.06;
    const isUpperPos = b.minY > upm * 0.22;
    const isLowerPos = b.maxY < upm * 0.12 && b.minY < -upm * 0.04;

    if (isZeroWidth && (isUpperPos || isLowerPos)) {
      const bmp = renderPdfGlyphBitmap(ctx, g, pdfScale, refs.size, refs.baseY, true);
      if (!bmp) return null;
      const pool = isLowerPos ? refs.lowerMarkRefs : refs.upperMarkRefs;
      let bestCh = '';
      let bestScore = 0;
      for (const r of pool) {
        const sc = compareGlyphBitmaps(bmp, r.bmp);
        if (sc > bestScore) { bestScore = sc; bestCh = r.ch; }
      }
      return bestCh ? { ch: bestCh, score: bestScore } : null;
    }

    const bmp = renderPdfGlyphBitmap(ctx, g, pdfScale, refs.size, refs.baseY, false);
    if (!bmp) return null;
    let bestCh = '';
    let bestScore = 0;
    for (const r of refs.baseRefs) {
      if (preferThaiOnly && !r.isThai) continue;
      const sc = compareGlyphBitmaps(bmp, r.bmp);
      if (sc > bestScore) { bestScore = sc; bestCh = r.ch; }
    }
    return bestCh ? { ch: bestCh, score: bestScore } : null;
  };

  // 1) ถอดรหัสตัวที่ยังเป็น U+FFFD
  for (const code of unknownCodes) {
    const gid = font.isCID ? font.codeToGid(code) : code;
    if (gid === null) continue;
    try {
      const g = font.program.getGlyph(gid);
      const hit = classifyGlyph(g, false);
      if (hit && hit.score >= 0.72) {
        font.toUni.set(code, hit.ch);
        font.toUniRepaired = true;
      }
    } catch { /* ignore */ }
  }

  // 2) ตรวจแก้ตัวที่ ToUnicode บอกว่าเป็น ASCII (เช่น "V") แต่เส้นขอบจริงเป็นอักษรไทยชัดเจน (เช่น "จ")
  for (const code of suspiciousAscii) {
    const claimed = font.toUni.get(code)!;
    const gid = font.isCID ? font.codeToGid(code) : code;
    if (gid === null) continue;
    try {
      const g = font.program.getGlyph(gid);
      const claimedRef = refs.refByChar.get(claimed);
      if (!claimedRef) continue;
      const bmp = renderPdfGlyphBitmap(ctx, g, pdfScale, refs.size, refs.baseY, false);
      if (!bmp) continue;
      const selfScore = compareGlyphBitmaps(bmp, claimedRef);
      if (selfScore >= 0.45) continue;
      const thaiHit = classifyGlyph(g, true);
      if (thaiHit && thaiHit.score >= 0.78 && thaiHit.score > selfScore + 0.30) {
        font.toUni.set(code, thaiHit.ch);
        font.toUniRepaired = true;
      }
    } catch { /* ignore */ }
  }
}

// ============================================================================
// 3) Interpreter: คำนวณตำแหน่งของทุก glyph บนหน้า
// ============================================================================

type Mat = [number, number, number, number, number, number];
const mul = (m1: Mat, m2: Mat): Mat => [
  m1[0] * m2[0] + m1[1] * m2[2], m1[0] * m2[1] + m1[1] * m2[3],
  m1[2] * m2[0] + m1[3] * m2[2], m1[2] * m2[1] + m1[3] * m2[3],
  m1[4] * m2[0] + m1[5] * m2[2] + m2[4], m1[4] * m2[1] + m1[5] * m2[3] + m2[5],
];
const apply = (m: Mat, x: number, y: number): [number, number] => [x * m[0] + y * m[2] + m[4], x * m[1] + y * m[3] + m[5]];

export interface GlyphRef {
  opIdx: number;
  /** index ของ element ใน TJ (0 สำหรับ Tj) */
  elemIdx: number;
  /** index ของรหัสภายใน string นั้น */
  codeIdx: number;
  code: number;
  uni: string;
  font: PdfFontInfo;
  fontKey: string;
  fontSize: number;
  /** advance ใน text space (หน่วยเดียวกับ Td) */
  advance: number;
  /** กรอบใน user space ของหน้า (PDF points) */
  bbox: [number, number, number, number];
  /** baseline origin ใน user space */
  origin: [number, number];
  /** ความสูงตัวอักษรใน user space */
  height: number;
  /** ActualText span (index ของ op BDC) */
  actualTextOp: number | null;
  /** state ของคำสั่งที่วาด glyph นี้ (ใช้คำนวณความกว้างของข้อความใหม่) */
  tc: number;
  th: number;
  inBT: number;
  /** graphics state ตอนวาด glyph นี้ (ใช้ทำตัวหนาเทียมให้ตัวอักษรที่ยืมจากฟอนต์ไม่หนา) */
  gs: GlyphGs;
  /**
   * ช่องว่างเสมือน: ไฟล์ไม่มีตัวเว้นวรรค แต่เลื่อนตำแหน่งตัวถัดไปให้ห่าง (Td/TJ) — แสดงเป็น " " ในข้อความ
   * ไม่มีรหัสในไฟล์ จึงไม่ถูกลบ/แก้ ช่องห่างเดิมคงอยู่
   */
  virtual?: boolean;
}

export interface GlyphGs {
  /** คำสั่งสีเส้น (stroke) ที่เท่ากับสีพื้น (fill) ปัจจุบัน — null ถ้าสีพื้นไม่ใช่ Device Gray/RGB/CMYK */
  fillAsStroke: string | null;
  /** คำสั่งคืนสีเส้นเดิม */
  stroke: string;
  lineWidth: number;
  renderMode: number;
  /** ความหนาเส้นสำหรับทำตัวหนาเทียม (user space ก่อน CTM) */
  boldLineWidth: number;
}

export interface TextLine {
  id: string;
  pageIndex: number;
  /** ชั้นของข้อความ: −1 = content ของหน้า, ≥0 = index ใน PageModel.forms (Form XObject) */
  unit: number;
  glyphs: GlyphRef[];
  text: string;
  bbox: [number, number, number, number];
  fontSize: number;
  fontNames: string[];
  editable: boolean;
  reason?: string;
}

/** ชุดคำสั่งวาดหนึ่งชุด: content ของหน้า หรือ Form XObject */
export interface ContentUnit {
  content: string;
  ops: CsOp[];
  fonts: Map<string, PdfFontInfo>;
}

/**
 * Form XObject ที่มีข้อความ (เช่น ฟอร์มที่กรอกแล้ว flatten เป็นชั้นแยก, ลายน้ำ, หัวกระดาษ)
 * แก้ได้เมื่อถูกวาดที่เดียวในเอกสาร — ถ้าใช้ร่วมหลายที่ การแก้จะเปลี่ยนทุกที่ จึงล็อกไว้
 */
export interface FormUnit extends ContentUnit {
  ref: PDFRef;
  name: string;
  /** CTM ตอนวาดฟอร์ม (CTM ที่ Do × /Matrix) — แปลงพิกัดในฟอร์มเป็นพิกัดหน้า */
  ctm: [number, number, number, number, number, number];
  /** ถูกวาดกี่ครั้งทั้งเอกสาร */
  uses: number;
}

export interface PageModel extends ContentUnit {
  pageIndex: number;
  lines: TextLine[];
  forms: FormUnit[];
  /** คำสั่ง Do ที่เรียก Form XObject (ข้อความในนั้นยังไม่รองรับการแก้) */
  hasFormXObjectText: boolean;
  /** หน้านี้มีแต่ภาพ (เช่น เอกสารสแกน) ไม่มีข้อความจริงให้แก้ */
  isScanned: boolean;
}

function readStrCodes(bytes: number[], bpc: 1 | 2): number[] {
  const out: number[] = [];
  if (bpc === 2) for (let i = 0; i + 1 < bytes.length; i += 2) out.push((bytes[i] << 8) | bytes[i + 1]);
  else for (const b of bytes) out.push(b);
  return out;
}


function interpretPage(
  ops: CsOp[], fonts: Map<string, PdfFontInfo>, pageIndex: number,
  initialCtm: Mat = [1, 0, 0, 1, 0, 0],
  onDo?: (name: string, ctm: Mat) => void,
): GlyphRef[] {
  const glyphs: GlyphRef[] = [];
  let ctm: Mat = initialCtm;
  type Colors = { fillAsStroke: string | null; fillCS: string; strokeCS: string; strokeSet: string; lineWidth: number; renderMode: number };
  const stack: { ctm: Mat; tc: number; tw: number; th: number; tl: number; ts: number; font: string | null; size: number; colors: Colors }[] = [];
  let tm: Mat = [1, 0, 0, 1, 0, 0];
  let tlm: Mat = [1, 0, 0, 1, 0, 0];
  let tc = 0, tw = 0, th = 1, tl = 0, ts = 0;
  let fontKey: string | null = null;
  let fontSize = 12;
  const actualStack: (number | null)[] = [];
  let btCounter = 0;
  // สีพื้นเริ่มต้น = ดำ, สีเส้นเริ่มต้น = ดำ, เส้นหนา 1, render mode 0 (ISO 32000 ตาราง 52)
  let colors: Colors = { fillAsStroke: '0 G', fillCS: 'DeviceGray', strokeCS: '', strokeSet: '0 G', lineWidth: 1, renderMode: 0 };

  const num = (t: CsToken | undefined) => (t && t.t === 'num' ? t.v : 0);
  const nums = (a: CsToken[]) => a.filter(t => t.t === 'num').map(t => fmtNum((t as { v: number }).v)).join(' ');
  const deviceStrokeOp = (cs: string, a: CsToken[]): string | null => {
    const n = a.filter(t => t.t === 'num').length;
    if (cs === 'DeviceGray' && n === 1) return `${nums(a)} G`;
    if (cs === 'DeviceRGB' && n === 3) return `${nums(a)} RG`;
    if (cs === 'DeviceCMYK' && n === 4) return `${nums(a)} K`;
    return null;
  };

  const showString = (opIdx: number, elemIdx: number, bytes: number[]) => {
    const font = fontKey ? fonts.get(fontKey) : undefined;
    if (!font) return;
    const codes = readStrCodes(bytes, font.bytesPerCode);
    codes.forEach((code, codeIdx) => {
      const w0 = font.widthOf(code) / 1000;
      const isSpace = font.bytesPerCode === 1 && code === 32;
      const adv = (w0 * fontSize + tc + (isSpace ? tw : 0)) * th;
      const trm = mul(mul([fontSize * th, 0, 0, fontSize, 0, ts], tm), ctm);
      const pts = [apply(trm, 0, -0.22), apply(trm, w0 || 0.3, -0.22), apply(trm, 0, 0.88), apply(trm, w0 || 0.3, 0.88)];
      const xs = pts.map(p => p[0]); const ys = pts.map(p => p[1]);
      const origin = apply(trm, 0, 0);
      const height = Math.hypot(trm[2], trm[3]);
      font.usedCodes.add(code);
      glyphs.push({
        opIdx, elemIdx, codeIdx, code,
        uni: font.toUni.get(code) ?? '',
        font, fontKey: fontKey!, fontSize,
        advance: adv,
        bbox: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)],
        origin, height,
        actualTextOp: actualStack.length ? actualStack[actualStack.length - 1] : null,
        tc, th, inBT: btCounter,
        gs: {
          fillAsStroke: colors.fillAsStroke,
          stroke: [colors.strokeCS, colors.strokeSet].filter(Boolean).join(' ') || '0 G',
          lineWidth: colors.lineWidth,
          renderMode: colors.renderMode,
          // เพิ่มความหนาเส้นราว 4.5% ของขนาดตัวอักษร (ใกล้เคียงส่วนต่างระหว่างตัวปกติกับตัวหนา)
          // line width อยู่ใน user space ก่อน CTM จึงหารด้วยสเกลของ CTM
          boldLineWidth: (height / (Math.hypot(ctm[2], ctm[3]) || 1)) * 0.045,
        },
      });
      tm = mul([1, 0, 0, 1, adv, 0], tm);
    });
  };

  ops.forEach((o, idx) => {
    const a = o.operands;
    switch (o.op) {
      case 'q': stack.push({ ctm, tc, tw, th, tl, ts, font: fontKey, size: fontSize, colors: { ...colors } }); break;
      case 'Q': { const s = stack.pop(); if (s) { ctm = s.ctm; tc = s.tc; tw = s.tw; th = s.th; tl = s.tl; ts = s.ts; fontKey = s.font; fontSize = s.size; colors = s.colors; } break; }
      case 'g': colors.fillCS = 'DeviceGray'; colors.fillAsStroke = deviceStrokeOp('DeviceGray', a); break;
      case 'rg': colors.fillCS = 'DeviceRGB'; colors.fillAsStroke = deviceStrokeOp('DeviceRGB', a); break;
      case 'k': colors.fillCS = 'DeviceCMYK'; colors.fillAsStroke = deviceStrokeOp('DeviceCMYK', a); break;
      case 'cs': colors.fillCS = a[0]?.t === 'name' ? a[0].v : ''; colors.fillAsStroke = null; break;
      case 'sc': case 'scn': colors.fillAsStroke = deviceStrokeOp(colors.fillCS, a); break;
      case 'G': case 'RG': case 'K': colors.strokeCS = ''; colors.strokeSet = `${nums(a)} ${o.op}`; break;
      case 'CS': colors.strokeCS = `${a.map(serializeToken).join(' ')} CS`; colors.strokeSet = ''; break;
      case 'SC': case 'SCN': colors.strokeSet = `${a.map(serializeToken).join(' ')} ${o.op}`; break;
      case 'w': colors.lineWidth = num(a[0]); break;
      case 'Tr': colors.renderMode = num(a[0]); break;
      case 'cm': ctm = mul([num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4]), num(a[5])], ctm); break;
      case 'BT': tm = [1, 0, 0, 1, 0, 0]; tlm = [1, 0, 0, 1, 0, 0]; btCounter++; break;
      case 'Tf': fontKey = a[0] && a[0].t === 'name' ? a[0].v : null; fontSize = num(a[1]); break;
      case 'Tc': tc = num(a[0]); break;
      case 'Tw': tw = num(a[0]); break;
      case 'Tz': th = num(a[0]) / 100; break;
      case 'TL': tl = num(a[0]); break;
      case 'Ts': ts = num(a[0]); break;
      case 'Td': tlm = mul([1, 0, 0, 1, num(a[0]), num(a[1])], tlm); tm = tlm; break;
      case 'TD': tl = -num(a[1]); tlm = mul([1, 0, 0, 1, num(a[0]), num(a[1])], tlm); tm = tlm; break;
      case 'Tm': tlm = [num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4]), num(a[5])]; tm = tlm; break;
      case 'T*': tlm = mul([1, 0, 0, 1, 0, -tl], tlm); tm = tlm; break;
      case 'Tj': if (a[0]?.t === 'str') showString(idx, 0, a[0].bytes); break;
      case "'": tlm = mul([1, 0, 0, 1, 0, -tl], tlm); tm = tlm; if (a[0]?.t === 'str') showString(idx, 0, a[0].bytes); break;
      case '"': tw = num(a[0]); tc = num(a[1]); tlm = mul([1, 0, 0, 1, 0, -tl], tlm); tm = tlm; if (a[2]?.t === 'str') showString(idx, 2, a[2].bytes); break;
      case 'TJ': {
        const arr = a[0];
        if (arr?.t !== 'arr') break;
        arr.items.forEach((it, ei) => {
          if (it.t === 'str') showString(idx, ei, it.bytes);
          else if (it.t === 'num') tm = mul([1, 0, 0, 1, (-it.v / 1000) * fontSize * th, 0], tm);
        });
        break;
      }
      case 'BDC': {
        const props = a[1];
        const hasActual = props?.t === 'dict' && props.entries.some(([k]) => k === 'ActualText');
        actualStack.push(hasActual ? idx : null);
        break;
      }
      case 'Do': if (onDo && a[0]?.t === 'name') onDo(a[0].v, ctm); break;
      case 'BMC': actualStack.push(null); break;
      case 'EMC': actualStack.pop(); break;
    }
  });
  void pageIndex;
  return glyphs;
}

/** แก้ ToUnicode ที่ทำให้ "ำ" ซ้ำ: glyph นิคหิต/สระอำ ตามด้วยสระอา → นับเป็นตัวเดียว */
function normalizeGlyphUnicode(glyphs: GlyphRef[]) {
  for (let i = 0; i + 1 < glyphs.length; i++) {
    const a = glyphs[i];
    const b = glyphs[i + 1];
    if (b.uni !== 'า') continue;
    if (a.uni === 'ำ') b.uni = '';
    else if (a.uni === 'ํ') { a.uni = 'ำ'; b.uni = ''; }
    else if (/^[่-๋]$/.test(a.uni) && i > 0 && glyphs[i - 1].uni === 'ํ') {
      glyphs[i - 1].uni = ''; b.uni = 'ำ';
    }
  }
}

/** แทรกช่องว่างเสมือนตรงที่ตัวอักษรห่างกันเกิน ~20% ของความสูงตัวอักษร และไม่มีตัวเว้นวรรคจริง */
function withVirtualSpaces(gs: GlyphRef[]): GlyphRef[] {
  const out: GlyphRef[] = [];
  let lastReal: GlyphRef | null = null;
  for (const g of gs) {
    const isMark = g.advance === 0 || /^[ัิ-ฺ็-๎]+$/.test(g.uni);
    if (lastReal && !isMark && g.uni.trim() && lastReal.uni.trim()) {
      const gap = g.bbox[0] - lastReal.bbox[2];
      if (gap > Math.max(g.height, lastReal.height) * 0.2) {
        out.push({ ...g, uni: ' ', code: -1, advance: 0, virtual: true, bbox: [lastReal.bbox[2], g.bbox[1], g.bbox[0], g.bbox[3]] });
      }
    }
    out.push(g);
    if (!isMark) lastReal = g;
  }
  return out;
}


function groupLines(glyphs: GlyphRef[], pageIndex: number, unit = -1): TextLine[] {
  const lines: TextLine[] = [];
  let cur: GlyphRef[] = [];
  const flush = () => {
    const meaningful = cur.filter(g => g.uni.trim() || g.uni === ' ');
    if (meaningful.length && cur.some(g => g.uni.trim())) {
      // ตัดช่องว่างหัวท้าย
      let s = 0; let e = cur.length;
      while (s < e && !cur[s].uni.trim()) s++;
      while (e > s && !cur[e - 1].uni.trim()) e--;
      const gs = withVirtualSpaces(cur.slice(s, e));
      const xs = gs.flatMap(g => [g.bbox[0], g.bbox[2]]);
      const ys = gs.flatMap(g => [g.bbox[1], g.bbox[3]]);
      const fontsUsed = [...new Set(gs.map(g => g.font))];
      const bad = fontsUsed.find(f => !f.editable);
      lines.push({
        id: `p${pageIndex}_l${lines.length}`,
        pageIndex,
        unit,
        glyphs: gs,
        text: gs.map(g => g.uni).join(''),
        bbox: [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)],
        fontSize: Math.max(...gs.map(g => g.height)),
        fontNames: fontsUsed.map(f => f.displayName),
        editable: !bad,
        reason: bad?.reason,
      });
    }
    cur = [];
  };
  for (const g of glyphs) {
    const prev = cur[cur.length - 1];
    if (prev) {
      const h = Math.max(prev.height, g.height, 1);
      const dy = Math.abs(g.origin[1] - prev.origin[1]);
      const gap = g.bbox[0] - prev.bbox[2];
      const isMark = /^[ัิ-ฺ็-๎]+$/.test(g.uni);
      const sameLine = dy < h * 0.5;
      const backwards = g.bbox[0] < prev.bbox[0] - h * 0.8 && !isMark;
      if (!sameLine || backwards || gap > h * 1.6 || g.inBT !== prev.inBT && gap > h * 0.6) flush();
    }
    cur.push(g);
  }
  flush();
  return lines;
}

// ============================================================================
// 4) Document model
// ============================================================================

export interface EditDocument {
  doc: PDFDocument;
  pages: PageModel[];
  fonts: Map<string, PdfFontInfo>;
  /** สถิติการใช้ glyph ของแต่ละฟอนต์ (เรียนรู้รูปวรรณยุกต์ตามบริบท) */
  stats: Map<string, FontUsageStats>;
  warnings: string[];
  hasSignature: boolean;
  /** จำนวนตัวอักษรที่ไฟล์ไม่ได้บอกความหมาย (แสดงเป็น U+FFFD) */
  unknownCount: number;
  /** รายชื่อ id ของฟอนต์ที่ยังมีตัวอักษรไม่ทราบความหมาย */
  unknownFontIds: string[];
}

interface FontUsageStats {
  /** cluster (เช่น "ที่") → ลำดับรหัสที่เอกสารใช้ */
  clusters: Map<string, Map<string, number>>;
  /** (ตัวก่อนหน้า + ตัวนี้) → รหัสของตัวนี้ */
  pairs: Map<string, Map<number, number>>;
  /** (กลุ่มตัวก่อนหน้า + ตัวนี้) → รหัส */
  classPairs: Map<string, Map<number, number>>;
  /** ตัวอักษร → รหัส */
  single: Map<string, Map<number, number>>;
}

/** ช่วงของ content แต่ละ stream ภายใน content ที่ต่อกันของหน้า */
interface ContentSegment {
  ref: PDFRef | null;
  /** ตำแหน่งใน array /Contents ของหน้า (−1 = Contents เป็น stream เดียว) */
  arrayIndex: number;
  start: number;
  end: number;
}

async function getPageContent(doc: PDFDocument, pageIndex: number): Promise<{ content: string; segments: ContentSegment[] }> {
  const page = doc.getPage(pageIndex);
  const contents = page.node.get(PDFName.of('Contents'));
  const segments: ContentSegment[] = [];
  let content = '';
  const pushStream = (ref: any, arrayIndex: number) => {
    const obj = doc.context.lookup(ref);
    if (!(obj instanceof PDFRawStream)) return;
    if (content.length) content += '\n';
    const text = bytesToBinaryString(decodePDFRawStream(obj).decode());
    segments.push({ ref: ref instanceof PDFRef ? ref : null, arrayIndex, start: content.length, end: content.length + text.length });
    content += text;
  };
  const target = contents instanceof PDFRef ? doc.context.lookup(contents) : contents;
  if (target instanceof PDFArray) target.asArray().forEach((r, i) => pushStream(r, i));
  else if (contents) pushStream(contents, -1);
  return { content, segments };
}

/** stream นี้ถูกใช้ร่วมกับหน้าอื่นหรือไม่ (เช่น หัว/ท้ายกระดาษ) — ถ้าใช่ต้อง copy-on-write */
function isStreamShared(doc: PDFDocument, ref: PDFRef, ownPage: number): boolean {
  for (let p = 0; p < doc.getPageCount(); p++) {
    if (p === ownPage) continue;
    const c = doc.getPage(p).node.get(PDFName.of('Contents'));
    const target = c instanceof PDFRef ? doc.context.lookup(c) : c;
    const list = target instanceof PDFArray ? target.asArray() : [c];
    if (list.some(r => r instanceof PDFRef && r.objectNumber === ref.objectNumber && r.generationNumber === ref.generationNumber)) return true;
  }
  return false;
}

const THAI_UPPER = /[ัิ-ื็]/;
const THAI_TALL = /[ปฝฟฬ]/;
const THAI_LOW = /[ฎฏฐญ]/;
function charClass(c: string | undefined): string {
  if (!c) return 'start';
  if (THAI_UPPER.test(c)) return 'upper';
  if (THAI_TALL.test(c)) return 'tall';
  if (THAI_LOW.test(c)) return 'low';
  if (/[ุ-ฺ]/.test(c)) return 'lower';
  if (/[ก-ฮ]/.test(c)) return 'cons';
  return 'other';
}

function bump<K>(m: Map<K, Map<any, number>>, k: K, v: any) {
  let inner = m.get(k);
  if (!inner) { inner = new Map(); m.set(k, inner); }
  inner.set(v, (inner.get(v) || 0) + 1);
}
function best<T>(m: Map<T, number> | undefined): T | undefined {
  if (!m) return undefined;
  let bestK: T | undefined; let bestV = -1;
  for (const [k, v] of m) if (v > bestV) { bestK = k; bestV = v; }
  return bestK;
}

function learnFromLines(stats: Map<string, FontUsageStats>, lines: TextLine[]) {
  const seg = new (Intl as any).Segmenter('th', { granularity: 'grapheme' });
  for (const line of lines) {
    let prevChar: string | undefined;
    for (const g of line.glyphs) {
      if (g.virtual) { prevChar = ' '; continue; }
      const st = stats.get(g.font.id) || { clusters: new Map(), pairs: new Map(), classPairs: new Map(), single: new Map() };
      stats.set(g.font.id, st);
      for (const ch of g.uni) {
        bump(st.single, ch, g.code);
        bump(st.pairs, (prevChar ?? '') + '|' + ch, g.code);
        bump(st.classPairs, charClass(prevChar) + '|' + ch, g.code);
        prevChar = ch;
      }
    }
    // clusters
    const clusters = mapClusters(line.glyphs, seg);
    for (const c of clusters) {
      if (c.glyphs.some(g => g.virtual)) continue;
      const fontIds = new Set(c.glyphs.map(g => g.font.id));
      if (fontIds.size !== 1) continue;
      const st = stats.get(c.glyphs[0].font.id)!;
      bump(st.clusters, c.text, c.glyphs.map(g => g.code).join(','));
    }
  }
}

interface Cluster { text: string; glyphs: GlyphRef[]; start: number; end: number }

/** จับคู่ grapheme cluster กับ glyph (glyph ที่คร่อมหลาย cluster ทำให้ cluster รวมกัน) */
function mapClusters(glyphs: GlyphRef[], seg: any): Cluster[] {
  const text = glyphs.map(g => g.uni).join('');
  const bounds: number[] = [];
  for (const s of seg.segment(text)) bounds.push(s.index);
  bounds.push(text.length);
  // ตำแหน่งเริ่ม/จบของแต่ละ glyph ใน text
  const gStart: number[] = []; let pos = 0;
  for (const g of glyphs) { gStart.push(pos); pos += g.uni.length; }
  const clusters: Cluster[] = [];
  let gi = 0;
  for (let b = 0; b + 1 < bounds.length; b++) {
    let s = bounds[b]; let e = bounds[b + 1];
    // ขยายให้ครอบ glyph ที่คร่อมขอบ
    const members: GlyphRef[] = [];
    let startIdx = gi;
    while (gi < glyphs.length && gStart[gi] < e) {
      members.push(glyphs[gi]);
      e = Math.max(e, gStart[gi] + glyphs[gi].uni.length);
      gi++;
    }
    // glyph ไม่มี Unicode (uni='') ที่ตามมา → ผูกกับ cluster นี้
    while (gi < glyphs.length && glyphs[gi].uni === '') { members.push(glyphs[gi]); gi++; }
    if (clusters.length && s < clusters[clusters.length - 1].end) {
      const last = clusters[clusters.length - 1];
      last.glyphs.push(...members); last.end = Math.max(last.end, e); last.text = text.slice(last.start, last.end);
      continue;
    }
    // ข้าม bounds ที่ถูกรวมไปแล้ว
    while (b + 2 < bounds.length && bounds[b + 1] < e) b++;
    clusters.push({ text: text.slice(s, e), glyphs: members, start: s, end: e });
    void startIdx;
  }
  return clusters.filter(c => c.text.length || c.glyphs.length);
}

export async function loadEditDocument(bytes: ArrayBuffer): Promise<EditDocument> {
  const doc = await PDFDocument.load(bytes.slice(0), { updateMetadata: false });
  const fonts = new Map<string, PdfFontInfo>();
  const fontByRef = new Map<string, PdfFontInfo>();
  const pages: PageModel[] = [];
  /** glyph ของแต่ละหน้า แยกตามชั้น: [0] = content ของหน้า, [i+1] = forms[i] */
  const pageGlyphs: GlyphRef[][][] = [];
  const warnings: string[] = [];
  /** จำนวนครั้งที่ Form XObject แต่ละตัวถูกวาดทั้งเอกสาร */
  const formUses = new Map<string, number>();

  const loadFonts = async (resources: PDFDict | undefined): Promise<Map<string, PdfFontInfo>> => {
    const out = new Map<string, PdfFontInfo>();
    const fontDict = resources?.lookup(PDFName.of('Font'));
    if (!(fontDict instanceof PDFDict)) return out;
    for (const [k, v] of fontDict.entries()) {
      const ref = v instanceof PDFRef ? v : null;
      const key = ref ? `${ref.objectNumber}_${ref.generationNumber}` : null;
      let info = key ? fontByRef.get(key) : undefined;
      if (!info) {
        const d = doc.context.lookup(v);
        if (!(d instanceof PDFDict)) continue;
        info = await loadFontInfo(doc, ref, d);
        if (key) fontByRef.set(key, info);
        fonts.set(info.id, info);
      }
      out.set(k.toString().replace(/^\//, ''), info);
    }
    return out;
  };

  for (let p = 0; p < doc.getPageCount(); p++) {
    const page = doc.getPage(p);
    const { content } = await getPageContent(doc, p);
    const ops = parseContentStream(content);
    const resources = page.node.Resources();
    const pageFonts = await loadFonts(resources);
    let imageCount = 0;
    const forms: FormUnit[] = [];
    const unitGlyphs: GlyphRef[][] = [];

    /**
     * ข้อความใน Form XObject (ISO 32000 §8.10): วาดด้วย CTM ตอนเรียก Do × /Matrix ของฟอร์ม
     * และใช้ /Resources ของฟอร์มเอง (ถ้าไม่มี ใช้ของผู้เรียก) — ไล่ฟอร์มซ้อนได้หลายชั้น
     */
    const visitForms = async (res: PDFDict | undefined, calls: { name: string; ctm: Mat }[], depth: number) => {
      if (depth > 6) return;
      const xobjects = res?.lookup(PDFName.of('XObject'));
      if (!(xobjects instanceof PDFDict)) return;
      for (const call of calls) {
        const raw = xobjects.get(PDFName.of(call.name));
        const x = raw ? doc.context.lookup(raw) : undefined;
        if (!(x instanceof PDFRawStream)) continue;
        const subtype = x.dict.get(PDFName.of('Subtype'))?.toString();
        if (subtype === '/Image') { imageCount++; continue; }
        if (subtype !== '/Form' || !(raw instanceof PDFRef)) continue;
        const refKey = `${raw.objectNumber}_${raw.generationNumber}`;
        formUses.set(refKey, (formUses.get(refKey) || 0) + 1);
        let formContent: string;
        try { formContent = bytesToBinaryString(decodePDFRawStream(x).decode()); } catch { continue; }
        if (!/\b(Tj|TJ|Do)\b|['"]/.test(formContent)) continue;
        const formRes = (x.dict.lookup(PDFName.of('Resources')) as PDFDict | undefined) ?? res;
        const formFonts = await loadFonts(formRes);
        const m = x.dict.lookup(PDFName.of('Matrix'));
        const matrix: Mat = m instanceof PDFArray && m.size() === 6
          ? m.asArray().map(v => (doc.context.lookup(v) as PDFNumber)?.asNumber?.() ?? 0) as Mat
          : [1, 0, 0, 1, 0, 0];
        const formOps = parseContentStream(formContent);
        const nested: { name: string; ctm: Mat }[] = [];
        const glyphs = interpretPage(formOps, formFonts, p, mul(matrix, call.ctm), (name, ctm) => nested.push({ name, ctm }));
        if (glyphs.length) {
          forms.push({ ref: raw, name: call.name, content: formContent, ops: formOps, fonts: formFonts, uses: 0, ctm: mul(matrix, call.ctm) });
          unitGlyphs.push(glyphs);
        }
        await visitForms(formRes, nested, depth + 1);
      }
    };

    const doCalls: { name: string; ctm: Mat }[] = [];
    const glyphs = interpretPage(ops, pageFonts, p, [1, 0, 0, 1, 0, 0], (name, ctm) => doCalls.push({ name, ctm }));
    await visitForms(resources, doCalls, 0);
    pageGlyphs.push([glyphs, ...unitGlyphs]);
    const totalGlyphs = glyphs.length + unitGlyphs.reduce((s, g) => s + g.length, 0);
    pages.push({ pageIndex: p, content, ops, lines: [], fonts: pageFonts, forms, hasFormXObjectText: false, isScanned: imageCount > 0 && totalGlyphs === 0 });
  }
  // จำนวนครั้งที่แต่ละฟอร์มถูกวาด (นับครบทุกหน้าแล้ว)
  for (const pg of pages) for (const f of pg.forms) f.uses = formUses.get(`${f.ref.objectNumber}_${f.ref.generationNumber}`) || 1;

  // รู้แล้วว่าเอกสารใช้ glyph ใดบ้าง → กู้ Unicode ที่พิสูจน์ได้ แล้วจัดบรรทัด
  for (const f of fonts.values()) recoverUnknownGlyphs(f);
  // ยังไม่รู้ (เช่น Microsoft Print to PDF เขียน U+FFFD ให้วรรณยุกต์รูปเยื้อง/ตัวต่ำ) → ใช้ GSUB ของฟอนต์ subset ที่ฝังมา
  // ถามว่า glyph นั้นเกิดจากการจัดรูปตัวอักษรไทยตัวไหน (subset ของ Windows มักเก็บ GSUB ไว้ครบ)
  for (const f of fonts.values()) {
    if (!f.programBytes || !f.isCID) continue;
    const unknown = [...f.usedCodes].filter(c => f.toUni.get(c) === '�');
    if (!unknown.length) continue;
    try {
      // font object ใหม่: fontkit แคช glyph ที่เรียกผ่าน getGlyph() โดยไม่มี codePoints
      const alt = alternatesFromLayout((await getFontkit()).create(f.programBytes));
      for (const code of unknown) {
        const gid = f.codeToGid(code);
        const u = gid !== null ? alt.get(gid) : undefined;
        if (u) f.toUni.set(code, u);
      }
    } catch { /* ignore */ }
    // รอบสอง: glyph ที่ GSUB บอกไม่ได้ อาจมีรูปเหมือนรูปสำรองที่เพิ่งรู้ (ต่างแค่ตำแหน่ง)
    recoverUnknownGlyphs(f);
  }
  // รอบสาม (ข้าม subset ของฟอนต์ตระกูลเดียวกันในเอกสารเดียวกัน — เช่น PDF หลายหน้าที่แต่ละหน้าฝัง AngsanaNew แยกชุด):
  // ถ้าชุดหนึ่งรู้เส้นขอบของตัวอักษร แต่ชุดอื่นไม่รู้ใน ToUnicode → พิสูจน์จากเส้นขอบ+ความกว้างแล้วถอดคืนให้อัตโนมัติ
  {
    const byFamily = new Map<string, PdfFontInfo[]>();
    for (const f of fonts.values()) {
      if (!f.program || !f.usedCodes.size) continue;
      const fam = fontFamily(f);
      if (!fam) continue;
      byFamily.set(fam, [...(byFamily.get(fam) || []), f]);
    }
    for (const group of byFamily.values()) {
      if (group.length < 2) continue;
      const hasAnyUnknown = group.some(f => [...f.usedCodes].some(c => !f.toUni.has(c) || f.toUni.get(c) === '\uFFFD'));
      if (!hasAnyUnknown) continue;
      const knownBySig = new Map<string, string>();
      const knownMarks = new Map<string, string>();
      for (const f of group) {
        const sE = 1000 / (f.program.unitsPerEm || 1000);
        for (const [code, u] of f.toUni) {
          if (!u || u === '\uFFFD') continue;
          const gid = f.codeToGid(code);
          if (gid === null) continue;
          try {
            const g = f.program.getGlyph(gid);
            const sig = relOutlineSig(g, sE);
            if (!sig) continue;
            const aw = Math.round((g.advanceWidth || 0) * sE);
            const key = `${sig}|${aw}`;
            if (!knownBySig.has(key)) knownBySig.set(key, u);
            if (/^[ัิ-ฺ็-๎]$/.test(u) && !knownMarks.has(sig)) knownMarks.set(sig, u);
          } catch { /* ignore */ }
        }
      }
      if (!knownBySig.size && !knownMarks.size) continue;
      for (const f of group) {
        const sE = 1000 / (f.program.unitsPerEm || 1000);
        for (const code of f.usedCodes) {
          if (f.toUni.has(code) && f.toUni.get(code) !== '\uFFFD') continue;
          const gid = f.codeToGid(code);
          if (gid === null) continue;
          try {
            const g = f.program.getGlyph(gid);
            const sig = relOutlineSig(g, sE);
            if (!sig) continue;
            const aw = Math.round((g.advanceWidth || 0) * sE);
            const hit = knownBySig.get(`${sig}|${aw}`) ?? (aw === 0 ? knownMarks.get(sig) : undefined);
            if (hit) { f.toUni.set(code, hit); f.toUniRepaired = true; }
          } catch { /* ignore */ }
        }
      }
    }
  }
  // รอบสี่ (กู้อัตโนมัติจากภาพเส้นขอบ glyph บน Canvas — แก้ AngsanaNew / AngsanaNew-Bold ที่ ToUnicode ขาดหรือเพี้ยน เช่น "จ" → "V")
  for (const f of fonts.values()) recoverGlyphsByCanvas(f);
  let unknownCount = 0;
  pages.forEach((pg, i) => {
    const lines: TextLine[] = [];
    pageGlyphs[i].forEach((glyphs, u) => {
      for (const g of glyphs) { g.uni = g.font.toUni.get(g.code) ?? ''; if (g.uni === '�') unknownCount++; }
      normalizeGlyphUnicode(glyphs);
      const unit = u - 1;
      const unitLines = groupLines(glyphs, i, unit);
      const form = unit >= 0 ? pg.forms[unit] : null;
      if (form && form.uses > 1) {
        for (const l of unitLines) if (l.editable) {
          l.editable = false;
          l.reason = `ข้อความนี้อยู่ในชั้นที่ใช้ร่วม ${form.uses} ตำแหน่ง (เช่น หัวกระดาษทุกหน้า) — แก้ที่นี่จะเปลี่ยนทุกตำแหน่ง จึงยังไม่เปิดให้แก้`;
        }
        pg.hasFormXObjectText = true;
      }
      lines.push(...unitLines);
    });
    lines.forEach((l, n) => { l.id = `p${i}_l${n}`; });
    pg.lines = lines;
    if (pg.hasFormXObjectText) warnings.push(`หน้า ${i + 1}: มีข้อความในชั้นที่ใช้ร่วมหลายตำแหน่ง (เช่น หัวกระดาษ) ซึ่งยังแก้ไม่ได้`);
  });
  const scannedPages = pages.filter(pg => pg.isScanned).map(pg => pg.pageIndex + 1);
  if (scannedPages.length) {
    warnings.push(scannedPages.length === pages.length
      ? `ทุกหน้า (${pages.length} หน้า) เป็นภาพสแกน — ตัวหนังสือที่เห็นเป็นพิกเซลในรูป ไม่มีข้อความหรือฟอนต์อยู่ในไฟล์ จึงแก้ด้วยฟอนต์เดิมไม่ได้`
      : `หน้า ${scannedPages.join(', ')} เป็นภาพสแกน ไม่มีข้อความจริงให้แก้`);
  }
  if (unknownCount) warnings.push(`มีตัวอักษร ${unknownCount} ตัวที่ไฟล์ไม่ได้บอกความหมาย (แสดงเป็น �) — ถ้าไม่แก้ส่วนนั้นจะคงเดิมทุกประการ หรือเลือกฟอนต์ฉบับเต็มเพื่อถอดความหมาย`);

  const stats = new Map<string, FontUsageStats>();
  for (const pg of pages) learnFromLines(stats, pg.lines);

  // ลายเซ็นดิจิทัล
  let hasSignature = false;
  try {
    const acro = doc.catalog.lookup(PDFName.of('AcroForm'));
    if (acro instanceof PDFDict) {
      const sigFlags = acro.lookup(PDFName.of('SigFlags'));
      if (sigFlags instanceof PDFNumber && (sigFlags.asNumber() & 1)) hasSignature = true;
    }
  } catch { /* ignore */ }
  if (hasSignature) warnings.push('เอกสารนี้มีลายเซ็นดิจิทัล — การแก้ไขข้อความจะทำให้ลายเซ็นเดิมไม่สมบูรณ์ (invalid)');

  const unknownFontIds = [...fonts.values()]
    .filter(f => [...f.usedCodes].some(c => f.toUni.get(c) === '\uFFFD'))
    .map(f => f.id);

  return { doc, pages, fonts, stats, warnings, hasSignature, unknownCount, unknownFontIds };
}

// ============================================================================
// 5) Encode ข้อความใหม่เป็นรหัสของฟอนต์เดิม (เลือกรูปวรรณยุกต์ตามบริบท)
// ============================================================================

export interface EncodeResult {
  codes: number[];
  missing: string[];
}

function candidatesFor(font: PdfFontInfo, ch: string): number[] {
  const out: number[] = [];
  for (const [code, u] of font.toUni) if (u === ch && glyphUsable(font, code)) out.push(code);
  if (font.program && font.isCID) {
    try {
      const cp = ch.codePointAt(0)!;
      if (font.program.hasGlyphForCodePoint(cp)) {
        const gid = font.program.glyphForCodePoint(cp).id;
        const code = font.gidToCode(gid);
        if (code !== null && glyphUsable(font, code) && !out.includes(code)) out.push(code);
      }
    } catch { /* ignore */ }
  }
  return out;
}


/** glyph ใช้ได้จริงไหม: เคยถูกใช้ในเอกสาร หรือมีเส้นขอบอยู่ใน font program */
function glyphUsable(font: PdfFontInfo, code: number): boolean {
  if (font.usedCodes.has(code)) return true;
  if (!font.program) return !font.isSubset;
  const gid = font.codeToGid(code);
  if (gid === null || gid === 0 || gid >= (font.program.numGlyphs || 0)) return false;
  try {
    const g = font.program.getGlyph(gid);
    const u = font.toUni.get(code) || '';
    if (/^\s$/.test(u)) return true;
    return !!g && (g.path?.commands?.length || 0) > 0;
  } catch { return false; }
}

export function encodeText(ed: EditDocument, font: PdfFontInfo, text: string, prevChar?: string): EncodeResult {
  const st = ed.stats.get(font.id);
  const seg = new (Intl as any).Segmenter('th', { granularity: 'grapheme' });
  const codes: number[] = [];
  const missing: string[] = [];
  let prev = prevChar;
  for (const { segment } of seg.segment(text)) {
    // 1) cluster ที่เอกสารเคยวาดไว้แล้ว — ใช้รหัสชุดเดิมตรงตัว (รูปวรรณยุกต์ถูกต้องแน่นอน)
    const learned = best(st?.clusters.get(segment));
    if (learned) {
      codes.push(...learned.split(',').map(Number));
      prev = segment[segment.length - 1];
      continue;
    }
    // 2) ประกอบทีละตัว เลือกรูป glyph ตามบริบทที่เรียนรู้จากเอกสาร
    let chars = [...segment];
    if (chars.includes('ำ') && !candidatesFor(font, 'ำ').length) {
      chars = chars.flatMap(c => (c === 'ำ' ? ['ํ', 'า'] : [c]));
    }
    for (const ch of chars) {
      const cands = candidatesFor(font, ch);
      if (!cands.length) { if (!missing.includes(ch)) missing.push(ch); prev = ch; continue; }
      const pick =
        (st && best(filterMap(st.pairs.get((prev ?? '') + '|' + ch), cands))) ??
        (st && best(filterMap(st.classPairs.get(charClass(prev) + '|' + ch), cands))) ??
        (st && best(filterMap(st.single.get(ch), cands))) ??
        cands[cands.length - 1];
      codes.push(pick);
      prev = ch;
    }
  }
  return { codes, missing };
}
function filterMap(m: Map<number, number> | undefined, allowed: number[]): Map<number, number> | undefined {
  if (!m) return undefined;
  const out = new Map<number, number>();
  for (const [k, v] of m) if (allowed.includes(k)) out.set(k, v);
  return out.size ? out : undefined;
}

/** ถอดรหัสกลับเป็นข้อความ (ใช้ตรวจว่า "คัดลอก/ค้นหา" จะได้ข้อความที่ผู้ใช้พิมพ์) */
export function decodeCodes(font: PdfFontInfo, codes: number[]): string {
  const fake = codes.map(code => ({ uni: font.toUni.get(code) ?? '' })) as GlyphRef[];
  normalizeGlyphUnicode(fake);
  return fake.map(g => g.uni).join('');
}

// ============================================================================
// 6) แก้ไขบรรทัด: เปลี่ยนเฉพาะรหัสที่ต่าง + เลื่อนส่วนที่เหลือของบรรทัดตามความกว้างใหม่
// ============================================================================

export interface LineEditPlan {
  ok: boolean;
  error?: string;
  missing?: string[];
  missingFont?: PdfFontInfo;
  /** content ใหม่ของหน้า */
  newContent?: string;
  /** จุดที่แก้ใน content (ใช้เขียนเฉพาะ stream ที่เกี่ยวข้อง) */
  edits?: ContentEdit[];
  /** ความกว้างที่เปลี่ยน (text space) */
  widthDelta?: number;
  /** ข้อความที่จะถอดได้หลังแก้ */
  decodedText?: string;
  changedClusters?: number;
  /** มีตัวที่ยืมจากฟอนต์ต่างตระกูล (รูปไม่เหมือนเดิม) — ถ้ามีฟอนต์ฉบับเต็มตัวเดียวกัน ควรใช้ฟอนต์คู่แทน */
  borrowedOtherFamily?: boolean;
}

/**
 * ชิ้นข้อความที่จะแทรก: รหัสของฟอนต์หนึ่งตัว (ฟอนต์เดิมของคำสั่ง หรือฟอนต์อื่นที่เอกสารใช้อยู่แล้ว)
 * scale = ตัวคูณขนาดเมื่อยืมจากฟอนต์ต่างตระกูล ให้ความสูงตัวอักษรที่เห็นเท่าฟอนต์เดิม
 * (เช่น AngsanaUPC ตัวเล็กกว่า Sarabun ราว 1.6 เท่าที่ขนาด pt เดียวกัน)
 */
interface InsertSeg { font: PdfFontInfo; codes: number[]; scale?: number }

/** ความสูงเหนือเส้นฐานของตัวอักษร ch ในฟอนต์ (หน่วย 1/1000 em) — null ถ้าไม่มีตัวนั้นหรืออ่านรูปไม่ได้ */
function inkTop(ed: EditDocument, font: PdfFontInfo, ch: string): number | null {
  if (!font.program) return null;
  const enc = encodeText(ed, font, ch);
  if (enc.missing.length || enc.codes.length !== 1) return null;
  const code = enc.codes[0];
  const upm = font.program.unitsPerEm || 1000;
  const tries: (() => any)[] = [];
  const gid = font.codeToGid(code);
  if (gid !== null) tries.push(() => font.program.getGlyph(gid));
  if (!font.isCID) { tries.push(() => font.program.getGlyph(code)); tries.push(() => font.program.glyphForCodePoint(ch.codePointAt(0)!)); }
  for (const t of tries) {
    try {
      const g = t();
      const top = g?.bbox?.maxY;
      if (g && g.id !== 0 && Number.isFinite(top) && top > 0) return (top * 1000) / upm;
    } catch { /* ลองวิธีถัดไป */ }
  }
  return null;
}

/** ตัวคูณขนาดให้ตัวอักษรของ other สูงเท่า base — เทียบตัวอ้างอิงชนิดเดียวกับข้อความ (ตัวเลข/ไทย/อังกฤษ) ที่ทั้งสองฟอนต์มี */
function visualScale(ed: EditDocument, base: PdfFontInfo, other: PdfFontInfo, text: string): number {
  const first = text.trim()[0] || text[0] || '0';
  const refs = /\d/.test(first) ? '0123456789'
    : /[฀-๿]/.test(first) ? 'กนอบมาร'
      : /[a-z]/.test(first) ? 'xonaerus' : 'HONEBD0123456789';
  for (const ch of refs) {
    const a = inkTop(ed, base, ch);
    const b = inkTop(ed, other, ch);
    if (a && b) {
      const r = a / b;
      if (Math.abs(r - 1) < 0.04) return 1;
      return Math.min(2.5, Math.max(0.4, r));
    }
  }
  return 1;
}

interface OpEdit {
  /** สำหรับแต่ละ element (string) ใน op: รายการรหัสใหม่ (null = ลบ glyph นั้น) */
  removed: Set<string>; // `${elemIdx}:${codeIdx}`
  inserts: Map<string, InsertSeg[]>; // `${elemIdx}:${codeIdx}` → ชิ้นที่แทรก "ก่อน" รหัสนั้น ; `${elemIdx}:-1:${codeIdx}` → แทรก "หลัง"
}

/**
 * เข้ารหัสข้อความใหม่โดยเลือกฟอนต์ทีละ cluster แบบเดียวกับที่เอกสารทำเอง:
 * ใช้ฟอนต์ของตำแหน่งที่แทรกก่อน ถ้าไม่มีตัวอักษรนั้น ใช้ฟอนต์อื่นที่บรรทัด/หน้านี้ใช้อยู่แล้ว
 * (เช่น เอกสารที่ตัวเลข/อังกฤษเป็น Times New Roman และภาษาไทยเป็น Tahoma)
 */
function encodeMixed(ed: EditDocument, candidates: PdfFontInfo[], text: string, prevChar?: string): { segments: InsertSeg[]; missing: string[]; missingFont?: PdfFontInfo } {
  const seg = new (Intl as any).Segmenter('th', { granularity: 'grapheme' });
  const segments: InsertSeg[] = [];
  const missing: string[] = [];
  let missingFont: PdfFontInfo | undefined;
  let prev = prevChar;
  for (const { segment } of seg.segment(text)) {
    let chosen: { font: PdfFontInfo; codes: number[] } | null = null;
    // ถ้าไม่มีฟอนต์ไหนพิมพ์ได้ครบ ให้รายงานจากฟอนต์ที่ขาดน้อยที่สุด (ใกล้เคียงที่สุด)
    let closest: { font: PdfFontInfo; missing: string[] } | null = null;
    for (const f of candidates) {
      const enc = encodeText(ed, f, segment, prev);
      if (!enc.missing.length) { chosen = { font: f, codes: enc.codes }; break; }
      if (!closest || enc.missing.length < closest.missing.length) closest = { font: f, missing: enc.missing };
    }
    if (!chosen) {
      for (const m of closest?.missing || [...segment]) if (!missing.includes(m)) missing.push(m);
      missingFont = missingFont ?? closest?.font;
      prev = segment.slice(-1);
      continue;
    }
    const last = segments[segments.length - 1];
    if (last && last.font === chosen.font) last.codes.push(...chosen.codes);
    else segments.push(chosen);
    prev = segment.slice(-1);
  }
  return { segments, missing, missingFont };
}

function lcsClusters(a: string[], b: string[]): { aStart: number; aEnd: number; bStart: number; bEnd: number }[] {
  const n = a.length, m = b.length;
  const dp: number[][] = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = a[i] === b[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
  const hunks: { aStart: number; aEnd: number; bStart: number; bEnd: number }[] = [];
  let i = 0, j = 0;
  let cur: { aStart: number; aEnd: number; bStart: number; bEnd: number } | null = null;
  while (i < n || j < m) {
    if (i < n && j < m && a[i] === b[j]) { if (cur) { hunks.push(cur); cur = null; } i++; j++; continue; }
    if (!cur) cur = { aStart: i, aEnd: i, bStart: j, bEnd: j };
    if (j >= m || (i < n && dp[i + 1][j] >= dp[i][j + 1])) { i++; cur.aEnd = i; }
    else { j++; cur.bEnd = j; }
  }
  if (cur) hunks.push(cur);
  return hunks;
}

/** ตระกูลฟอนต์ (ตัดส่วนบอกน้ำหนัก/สไตล์ออก) เช่น "Tahoma,Bold" / "Tahoma-Bold" → "tahoma" */
function fontFamily(f: PdfFontInfo): string {
  let fam = '';
  try { const v = f.program?.familyName; if (typeof v === 'string') fam = v; } catch { /* ignore */ }
  // ตัด prefix subset ("LJCBNC+AngsanaUPC") และเลขท้ายที่ pdf-lib ต่อให้ฟอนต์ที่ฝังแต่ละครั้ง ("Sarabun-Regular-5563")
  // ไม่อย่างนั้นฟอนต์เดียวกันที่ฝังคนละรอบ/ฟอนต์คู่ จะถูกนับเป็นคนละตระกูล
  return (fam || f.displayName).replace(/^[A-Z]{6}\+/, '').replace(/-\d+$/, '').toLowerCase()
    .replace(/[-,\s]*(bold|italic|oblique|regular|black|heavy|semibold|demibold|light|medium|mt|ps|psmt|bd|it)\b/g, '')
    .replace(/[^a-z0-9ก-๙]/g, '');
}

/** ชื่อ resource ของฟอนต์ในหน้านี้ (เช่น F4) */
function unitOfLine(ed: EditDocument, line: TextLine): ContentUnit {
  const pg = ed.pages[line.pageIndex];
  return line.unit >= 0 ? pg.forms[line.unit] : pg;
}

function fontKeyOf(page: ContentUnit, font: PdfFontInfo): string | null {
  for (const [k, f] of page.fonts) if (f === font) return k;
  return null;
}

export function planLineEdit(ed: EditDocument, line: TextLine, newText: string): LineEditPlan {
  if (!line.editable) return { ok: false, error: line.reason || 'บรรทัดนี้แก้ไขไม่ได้' };
  // ชั้นที่บรรทัดนี้อยู่: content ของหน้า หรือ Form XObject — คำสั่ง ฟอนต์ และตำแหน่งที่แก้ อ้างอิงชั้นนั้น
  const page: ContentUnit = unitOfLine(ed, line);
  const seg = new (Intl as any).Segmenter('th', { granularity: 'grapheme' });
  const oldClusters = mapClusters(line.glyphs, seg);
  const newClusters: string[] = [...seg.segment(newText)].map((s: any) => s.segment);
  const hunks = lcsClusters(oldClusters.map(c => c.text), newClusters);
  if (!hunks.length) return { ok: true, newContent: page.content, edits: [], widthDelta: 0, decodedText: line.text, changedClusters: 0 };

  const opEdits = new Map<number, OpEdit>();
  const getEdit = (opIdx: number) => {
    let e = opEdits.get(opIdx);
    if (!e) { e = { removed: new Set(), inserts: new Map() }; opEdits.set(opIdx, e); }
    return e;
  };
  // ความกว้างที่เปลี่ยน แยกตาม op ที่แทรก (เพื่อเลื่อนส่วนที่เหลือของบรรทัด)
  const deltaByOp = new Map<number, number>();
  const addDelta = (opIdx: number, d: number) => deltaByOp.set(opIdx, (deltaByOp.get(opIdx) || 0) + d);
  const allMissing: string[] = [];
  let missingFont: PdfFontInfo | undefined;
  let borrowedOtherFamily = false;
  const decodedParts: string[] = [];

  for (const h of hunks) {
    // ช่องว่างเสมือนไม่มีรหัสในไฟล์: ลบไม่ได้ (ช่องห่างเดิมคงอยู่) และใช้เป็นจุดแทรกไม่ได้
    const removedGlyphs = oldClusters.slice(h.aStart, h.aEnd).flatMap(c => c.glyphs).filter(g => !g.virtual);
    let insertText = newClusters.slice(h.bStart, h.bEnd).join('');
    const removedVirtual = oldClusters.slice(h.aStart, h.aEnd).some(c => c.glyphs.some(g => g.virtual));
    // แทนที่ช่องว่างเสมือนด้วยข้อความที่ยังมีช่องว่างอยู่ → ช่องห่างเดิมทำหน้าที่เป็นช่องว่างนั้นแล้ว ไม่ต้องเพิ่มตัวเว้นวรรคจริง
    if (removedVirtual && / /.test(insertText)) insertText = insertText.replace(' ', '');
    else if (removedVirtual) {
      // ผู้ใช้ลบช่องว่างเสมือน → ปิดช่องห่าง: เลื่อนข้อความที่ตามมาไปทางซ้ายเท่าความกว้างช่อง
      // (ทำได้เมื่อช่องห่างเกิดจากคำสั่งวางตำแหน่งระหว่าง op — ถ้าอยู่ใน TJ เดียวกัน ช่องห่างคงเดิม)
      for (const c of oldClusters.slice(h.aStart, h.aEnd)) for (const v of c.glyphs) {
        if (!v.virtual) continue;
        const idx = line.glyphs.indexOf(v);
        const before = line.glyphs.slice(0, idx).reverse().find(g => !g.virtual);
        if (!before || before.opIdx === v.opIdx) continue;
        const userToText = v.fontSize / (v.height || v.fontSize);
        addDelta(before.opIdx, -(v.bbox[2] - v.bbox[0]) * userToText);
      }
    }
    // จุดแทรก: glyph แรกของส่วนที่ถูกแทนที่ หรือ glyph จริงตัวถัดไป / ก่อนหน้า
    const realAt = (from: number, dir: 1 | -1): GlyphRef | undefined => {
      for (let i = from; i >= 0 && i < oldClusters.length; i += dir) {
        const gs = oldClusters[i].glyphs.filter(g => !g.virtual);
        if (gs.length) return dir === 1 ? gs[0] : gs[gs.length - 1];
      }
      return undefined;
    };
    const anchorAfter = removedGlyphs[0] ?? realAt(h.aStart, 1);
    const anchorBefore = realAt(h.aStart - 1, -1);
    const anchor = anchorAfter ?? anchorBefore;
    if (!anchor) return { ok: false, error: 'หาตำแหน่งแทรกข้อความไม่พบ' };
    const font = anchor.font;
    const prevChar = oldClusters[h.aStart - 1]?.text.slice(-1);
    // ฟอนต์ที่ใช้ได้: ฟอนต์ของตำแหน่งนี้ → ฟอนต์อื่นในบรรทัด → ฟอนต์อื่นในหน้า (ต้องอยู่ใน resource ของหน้าและแก้ไขได้)
    // เรียงฟอนต์สำรองให้ใกล้ฟอนต์เดิมที่สุด: น้ำหนักเดียวกัน (หนา/ปกติ) ก่อน แล้วตระกูลเดียวกัน
    // (เช่น ตัวหนาไม่มี "5" → ใช้ Tahoma-Bold subset อีกชุดก่อน Tahoma ปกติ)
    const others = [...line.glyphs.map(g => g.font), ...page.fonts.values()]
      .filter((f, i, arr) => f !== font && arr.indexOf(f) === i);
    const score = (f: PdfFontInfo) => (f.bold === font.bold ? 2 : 0) + (fontFamily(f) === fontFamily(font) ? 1 : 0);
    const candidates = [font, ...others.map((f, i) => ({ f, i })).sort((x, y) => score(y.f) - score(x.f) || x.i - y.i).map(x => x.f)]
      .filter(f => f.editable && fontKeyOf(page, f) !== null);
    const enc: { segments: InsertSeg[]; missing: string[]; missingFont?: PdfFontInfo } = insertText ? encodeMixed(ed, candidates, insertText, prevChar) : { segments: [], missing: [] };
    if (enc.missing.length) { allMissing.push(...enc.missing); missingFont = missingFont ?? enc.missingFont ?? font; continue; }
    // ตัวที่ยืมจากฟอนต์ต่างตระกูล: ปรับขนาดให้สูงเท่าตัวอักษรเดิม (ไม่อย่างนั้น "9" จาก Sarabun ใหญ่กว่า AngsanaUPC มาก
    // หรือ "0" จาก AngsanaUPC เล็กกว่า Sarabun มาก)
    for (const sg of enc.segments) {
      if (sg.font === font || fontFamily(sg.font) === fontFamily(font)) continue;
      borrowedOtherFamily = true;
      const s = visualScale(ed, font, sg.font, decodeCodes(sg.font, sg.codes));
      if (s !== 1) sg.scale = s;
    }

    // ลบ glyph เดิม
    for (const g of removedGlyphs) {
      getEdit(g.opIdx).removed.add(`${g.elemIdx}:${g.codeIdx}`);
      addDelta(anchor.opIdx, 0); // ensure entry
      addDelta(g.opIdx, -g.advance);
    }
    // แทรกรหัสใหม่
    if (enc.segments.length) {
      const useAfter = !!anchorAfter;
      const key = useAfter ? `${anchor.elemIdx}:${anchor.codeIdx}` : `${anchor.elemIdx}:-1:${anchor.codeIdx}`;
      const e = getEdit(anchor.opIdx);
      e.inserts.set(key, [...(e.inserts.get(key) || []), ...enc.segments]);
      const w = enc.segments.reduce((s, sg) => s + sg.codes.reduce((s2, c) => s2 + ((sg.font.widthOf(c) / 1000) * anchor.fontSize * (sg.scale ?? 1) + anchor.tc) * anchor.th, 0), 0);
      addDelta(anchor.opIdx, w);
    }
    decodedParts.push(insertText);
  }
  if (allMissing.length) {
    return { ok: false, error: `ฟอนต์ที่ฝังในไฟล์ (ทุกตัวที่หน้านี้ใช้) ไม่มีตัวอักษร: ${[...new Set(allMissing)].join(' ')} — เติมด้วยฟอนต์ "${missingFont?.displayName}" ฉบับเต็มได้`, missing: [...new Set(allMissing)], missingFont };
  }

  // สร้าง op ใหม่
  const ops = page.ops;
  const replacements = new Map<number, string>();
  // คำสั่งสุดท้ายของบรรทัดมีข้อความของบรรทัด/คอลัมน์อื่นต่อท้าย (เช่น "BTU." กับจำนวน "3" อยู่ใน TJ เดียวกัน)
  // → ใส่ตัวเลขปรับระยะชดเชยไว้หน้าข้อความนั้นใน TJ ให้กลับที่เดิม แทนการชดเชยที่คำสั่งขึ้นบรรทัดใหม่
  const realGlyphs = line.glyphs.filter(g => !g.virtual);
  const lastOpIdx = Math.max(...realGlyphs.map(g => g.opIdx));
  const lastG = realGlyphs.filter(g => g.opIdx === lastOpIdx).reduce((a, b) => (b.elemIdx > a.elemIdx || (b.elemIdx === a.elemIdx && b.codeIdx > a.codeIdx) ? b : a));
  let trailAt: { elem: number; code: number } | null = null;
  {
    const op = ops[lastOpIdx];
    const strs: { elem: number; bytes: number[] }[] = op.op === 'TJ' && op.operands[0]?.t === 'arr'
      ? op.operands[0].items.map((it, ei) => (it.t === 'str' ? { elem: ei, bytes: it.bytes } : null)).filter((x): x is { elem: number; bytes: number[] } => !!x)
      : op.op === 'Tj' && op.operands[0]?.t === 'str' ? [{ elem: 0, bytes: op.operands[0].bytes }] : [];
    for (const s of strs) {
      const n = readStrCodes(s.bytes, lastG.font.bytesPerCode).length;
      for (let c = 0; c < n && !trailAt; c++) {
        if (s.elem > lastG.elemIdx || (s.elem === lastG.elemIdx && c > lastG.codeIdx)) trailAt = { elem: s.elem, code: c };
      }
      if (trailAt) break;
    }
  }
  if (trailAt) getEdit(lastOpIdx);
  let trailCompensated = false;
  for (const [opIdx, e] of [...opEdits].sort((a, b) => a[0] - b[0])) {
    const op = ops[opIdx];
    const g0 = line.glyphs.find(g => g.opIdx === opIdx);
    if (!g0) continue;
    const font = g0.font;
    const opKey = g0.fontKey;
    const size = g0.fontSize;
    const toBytes = (f: PdfFontInfo, codes: number[]) => f.bytesPerCode === 2 ? codes.flatMap(c => [(c >> 8) & 0xff, c & 0xff]) : codes.map(c => c & 0xff);

    // ชิ้นของคำสั่งใหม่: array ของ TJ (ฟอนต์เดิม) สลับกับชิ้นที่ใช้ฟอนต์อื่นของเอกสาร
    type Piece = { kind: 'arr'; items: CsToken[] } | { kind: 'foreign'; seg: InsertSeg };
    const pieces: Piece[] = [{ kind: 'arr', items: [] }];
    const curArr = (): { kind: 'arr'; items: CsToken[] } => {
      const last = pieces[pieces.length - 1];
      if (last.kind === 'arr') return last;
      const fresh = { kind: 'arr' as const, items: [] as CsToken[] };
      pieces.push(fresh);
      return fresh;
    };
    let buf: number[] = [];
    const flushBuf = () => { if (buf.length) curArr().items.push({ t: 'str', bytes: toBytes(font, buf), hex: true }); buf = []; };
    const pushSegs = (segs: InsertSeg[]) => segs.forEach(s => {
      if (s.font === font) buf.push(...s.codes);
      else { flushBuf(); pieces.push({ kind: 'foreign', seg: s }); }
    });
    const processString = (elemIdx: number, bytes: number[]) => {
      const codes = readStrCodes(bytes, font.bytesPerCode);
      let kept = 0, inserted = false;
      codes.forEach((c, ci) => {
        if (trailAt && opIdx === lastOpIdx && elemIdx === trailAt.elem && ci === trailAt.code) {
          // ระยะที่บรรทัดเปลี่ยนไปทั้งหมด (รวมทุกจุดที่แก้ก่อนหน้านี้) → เลื่อนข้อความที่ตามมากลับที่เดิม
          const total = [...deltaByOp.values()].reduce((s, d) => s + d, 0);
          if (Math.abs(total) > 1e-6) {
            flushBuf();
            const n = (total * 1000) / (size * (g0.th || 1));
            curArr().items.push({ t: 'num', v: n, raw: fmtNum(n) });
            trailCompensated = true;
          }
        }
        const ins = e.inserts.get(`${elemIdx}:${ci}`);
        if (ins) { pushSegs(ins); inserted = true; }
        if (!e.removed.has(`${elemIdx}:${ci}`)) { buf.push(c); kept++; }
        const after = e.inserts.get(`${elemIdx}:-1:${ci}`);
        if (after) { pushSegs(after); inserted = true; }
      });
      flushBuf();
      return { before: codes.length, kept, inserted };
    };

    let strIdx = 0;
    if (op.op === 'TJ' && op.operands[0]?.t === 'arr') {
      op.operands[0].items.forEach((it, ei) => {
        if (it.t !== 'str') { curArr().items.push(it); return; }
        const arr = curArr();
        const lenBefore = arr.items.length;
        const r = processString(ei, it.bytes);
        // ข้อความใน string นี้ถูกลบหมด → ลบตัวเลขปรับระยะที่อยู่หน้ามันด้วย
        if (r.before > 0 && r.kept === 0 && !r.inserted && lenBefore > 0 && arr.items[lenBefore - 1]?.t === 'num') {
          const prevNum = arr.items[lenBefore - 1] as { t: 'num'; v: number; raw: string };
          addDelta(opIdx, (prevNum.v / 1000) * size * g0.th);
          arr.items.splice(lenBefore - 1, 1);
        }
      });
    } else if ((op.op === 'Tj' || op.op === "'" ) && op.operands[0]?.t === 'str') {
      processString(0, op.operands[0].bytes); strIdx = 0;
    } else if (op.op === '"' && op.operands[2]?.t === 'str') {
      processString(2, op.operands[2].bytes); strIdx = 2;
    } else continue;
    void strIdx;

    const hasForeign = pieces.some(p => p.kind === 'foreign');
    if (hasForeign && (op.op === "'" || op.op === '"')) {
      return { ok: false, error: 'ตำแหน่งนี้ใช้คำสั่งขึ้นบรรทัดพร้อมแสดงข้อความ (\' หรือ ") ยังแทรกตัวอักษรจากฟอนต์อื่นไม่ได้' };
    }
    if (!hasForeign) {
      const items = (pieces[0] as { kind: 'arr'; items: CsToken[] }).items;
      if (op.op === 'TJ' || (op.op === 'Tj' && items.some(i => i.t === 'num'))) replacements.set(opIdx, serializeToken({ t: 'arr', items }) + ' TJ');
      else {
        const allCodes = items.filter(i => i.t === 'str').flatMap(i => readStrCodes((i as { bytes: number[] }).bytes, font.bytesPerCode));
        const hex = bytesToHex(toBytes(font, allCodes));
        replacements.set(opIdx, op.op === '"' ? `${serializeToken(op.operands[0])} ${serializeToken(op.operands[1])} ${hex} "` : `${hex} ${op.op}`);
      }
    } else {
      // แยกคำสั่ง: [ข้อความเดิม] TJ /ฟอนต์อื่น ขนาดเดิม Tf <รหัส> Tj /ฟอนต์เดิม ขนาดเดิม Tf [ข้อความเดิมที่เหลือ] TJ
      const parts = pieces.map(p => {
        if (p.kind === 'arr') return p.items.length ? serializeToken({ t: 'arr', items: p.items }) + ' TJ' : '';
        const key = fontKeyOf(page, p.seg.font)!;
        const show = `/${key} ${fmtNum(size * (p.seg.scale ?? 1))} Tf ${bytesToHex(toBytes(p.seg.font, p.seg.codes))} Tj /${opKey} ${fmtNum(size)} Tf`;
        // ฟอนต์เดิมเป็นตัวหนาแต่ตัวที่ยืมมาไม่หนา → ทำตัวหนาเทียม: วาดพื้น + เส้นขอบสีเดียวกัน (Tr 2)
        // แล้วคืนค่า Tr / ความหนาเส้น / สีเส้นเดิม (q/Q ใช้ใน BT ไม่ได้ตามมาตรฐาน)
        const gs = g0.gs;
        if (font.bold && !p.seg.font.bold && gs.fillAsStroke && gs.renderMode === 0) {
          return `${gs.fillAsStroke} ${fmtNum(gs.boldLineWidth)} w 2 Tr ${show} 0 Tr ${fmtNum(gs.lineWidth)} w ${gs.stroke}`;
        }
        return show;
      }).filter(Boolean);
      replacements.set(opIdx, parts.join('\n'));
    }
  }

  // เลื่อนข้อความที่เหลือในบรรทัดเดียวกัน (อยู่หลัง op ที่แก้) ให้ต่อกันพอดีกับความกว้างใหม่
  const lineOps = [...new Set(line.glyphs.map(g => g.opIdx))].sort((a, b) => a - b);
  let totalDelta = 0;
  const sortedDeltaOps = [...deltaByOp.keys()].sort((a, b) => a - b);
  // รวมระยะเลื่อนของแต่ละคำสั่งวางตำแหน่งก่อน แล้วค่อยเขียนครั้งเดียว
  // (แก้หลายจุดในบรรทัดเดียว คำสั่งชดเชยตอนขึ้นบรรทัดใหม่ต้องได้ผลรวม — เดิมเขียนทับกันจนบรรทัดถัดไปเลื่อน)
  const shifts: LineShifts = { td: new Map(), tm: new Map(), tstar: new Map() };
  for (const opIdx of sortedDeltaOps) {
    const delta = deltaByOp.get(opIdx) || 0;
    totalDelta += delta;
    if (Math.abs(delta) < 1e-6) continue;
    shiftRestOfLine(ops, opIdx, lineOps, delta, shifts, line);
  }
  const numOf = (t: CsToken | undefined) => (t && t.t === 'num' ? t.v : 0);
  if (trailCompensated) {
    // ชดเชยใน TJ แล้ว — ตำแหน่งหลังคำสั่งสุดท้ายของบรรทัดกลับที่เดิม ไม่ต้องชดเชยซ้ำที่คำสั่งขึ้นบรรทัดใหม่
    for (const i of [...shifts.td.keys()]) if (i > lastOpIdx) shifts.td.delete(i);
    shifts.tstar.clear();
  }
  for (const [i, dx] of shifts.td) {
    if (Math.abs(dx) < 1e-9 || replacements.has(i)) continue;
    const o = ops[i];
    replacements.set(i, `${fmtNum(numOf(o.operands[0]) + dx)} ${fmtNum(numOf(o.operands[1]))} ${o.op}`);
  }
  for (const [i, dx] of shifts.tm) {
    if (Math.abs(dx) < 1e-9 || replacements.has(i)) continue;
    const a = ops[i].operands.map(x => numOf(x));
    replacements.set(i, `${fmtNum(a[0])} ${fmtNum(a[1])} ${fmtNum(a[2])} ${fmtNum(a[3])} ${fmtNum(a[4] + dx * a[0])} ${fmtNum(a[5] + dx * a[1])} Tm`);
  }
  for (const [i, dx] of shifts.tstar) {
    if (Math.abs(dx) < 1e-9 || replacements.has(i)) continue;
    // T* = 0 −TL Td → แทนด้วย Td ที่ชดเชยระยะเลื่อน
    replacements.set(i, `${fmtNum(dx)} ${fmtNum(-estimateLeading(line))} Td`);
  }

  // ActualText (บท 15): ถ้าข้อความอยู่ใน span ที่มี ActualText ให้แก้ให้ตรงข้อความใหม่
  const actualOps = new Set(line.glyphs.map(g => g.actualTextOp).filter((x): x is number => x !== null));
  for (const bdcIdx of actualOps) {
    const op = ops[bdcIdx];
    const props = op.operands[1];
    if (props?.t !== 'dict') continue;
    const entries = props.entries.map(([k, v]) => {
      if (k !== 'ActualText') return [k, v] as [string, CsToken];
      const utf16 = [0xfe, 0xff];
      for (const ch of newText) { const c = ch.charCodeAt(0); utf16.push((c >> 8) & 0xff, c & 0xff); }
      return [k, { t: 'str', bytes: utf16, hex: true }] as [string, CsToken];
    });
    replacements.set(bdcIdx, `${serializeToken(op.operands[0])} ${serializeToken({ t: 'dict', entries })} BDC`);
  }

  // ประกอบ content ใหม่ (แทนที่เฉพาะ op ที่เปลี่ยน — byte อื่นคงเดิมทุกตัว)
  const edits: ContentEdit[] = [...replacements.keys()].sort((a, b) => a - b)
    .map(idx => ({ start: ops[idx].start, end: ops[idx].end, text: replacements.get(idx)! }));
  let out = '';
  let last = 0;
  for (const e of edits) { out += page.content.slice(last, e.start) + e.text; last = e.end; }
  out += page.content.slice(last);
  return { ok: true, newContent: out, edits, widthDelta: totalDelta, decodedText: newText, changedClusters: hunks.length, borrowedOtherFamily };
}

/**
 * Td ใช้ตำแหน่ง "ต้นบรรทัด" (line matrix) ไม่ได้ต่อจากตัวอักษรก่อนหน้า
 * เมื่อความกว้างข้อความเปลี่ยน ต้องเลื่อนคำสั่งวางตำแหน่งตัวแรกที่ตามมาในบรรทัดเดียวกันด้วย delta
 * และชดเชย −delta ที่คำสั่งแรกที่ขึ้นบรรทัดใหม่ (เพื่อให้บรรทัดอื่นอยู่ที่เดิม)
 */
interface LineShifts {
  /** Td/TD → ระยะเลื่อน x สะสม */
  td: Map<number, number>;
  /** Tm ในบรรทัด → ระยะเลื่อน x สะสม (text space) */
  tm: Map<number, number>;
  /** T* ที่ต้องแปลงเป็น Td ชดเชย → ระยะเลื่อน x สะสม */
  tstar: Map<number, number>;
}

/**
 * บันทึกระยะเลื่อนของข้อความที่เหลือในบรรทัด (หลัง op ที่แก้) ลงใน shifts — ยังไม่เขียน
 * Td อ้างจากต้นบรรทัดก่อนหน้า (line matrix): เลื่อน Td ตัวแรกที่ตามมาในบรรทัด +delta
 * แล้วชดเชย −delta ที่ Td ตัวแรกที่ขึ้นบรรทัดใหม่ เพื่อให้บรรทัดอื่นอยู่ที่เดิม
 */
function shiftRestOfLine(ops: CsOp[], editedOp: number, lineOps: number[], delta: number, shifts: LineShifts, line: TextLine) {
  const lastLineOp = Math.max(...lineOps);
  let shifted = false;
  const add = (m: Map<number, number>, i: number, d: number) => m.set(i, (m.get(i) || 0) + d);
  for (let i = editedOp + 1; i < ops.length; i++) {
    const o = ops[i];
    const inLine = i <= lastLineOp;
    if (o.op === 'ET') continue;
    if (o.op === 'BT') {
      // บล็อกข้อความใหม่ (BT รีเซ็ตตำแหน่ง) — ถ้ายังเป็นบรรทัดเดียวกัน (เช่น Microsoft Print to PDF วาดทีละตัวอักษร
      // ตัวละ BT…ET) ต้องเลื่อนคำสั่งวางตำแหน่งตัวแรกของบล็อกนี้ด้วย; บล็อกของบรรทัดอื่นไม่ต้องชดเชย
      if (!inLine) return;
      // บล็อกนี้วางตำแหน่งแยกต่างหาก (มีช่องห่างจากตัวก่อนหน้า เช่น ตัวเลขในกล่องคนละช่อง) → ไม่ใช่ข้อความต่อเนื่อง ไม่ต้องเลื่อน
      const real = line.glyphs.filter(g => !g.virtual);
      const next = real.find(g => g.opIdx > i);
      const prev = [...real].reverse().find(g => g.opIdx < i);
      if (next && prev && next.bbox[0] - prev.bbox[2] > Math.max(next.height, prev.height) * 0.5) return;
      shifted = false;
      continue;
    }
    if (o.op === 'Td' || o.op === 'TD') {
      if (inLine && !shifted) { add(shifts.td, i, delta); shifted = true; }
      else if (!inLine && shifted) { add(shifts.td, i, -delta); return; }
      else if (!inLine) return;
    } else if (o.op === 'Tm') {
      // Tm ในบรรทัดเดียวกันเลื่อนตาม (delta อยู่ใน text space ของ Tm นี้); Tm บรรทัดอื่นเป็นตำแหน่งสัมบูรณ์ ไม่ต้องชดเชย
      if (inLine) { add(shifts.tm, i, delta); shifted = true; } else return;
    } else if ((o.op === 'T*' || o.op === "'" || o.op === '"') && !inLine) {
      if (shifted && o.op === 'T*') add(shifts.tstar, i, -delta);
      return;
    }
  }
}
function estimateLeading(line: TextLine): number { return line.glyphs[0]?.fontSize ? line.glyphs[0].fontSize * 1.2 : 14; }

// ============================================================================
// 7) เขียนกลับลงไฟล์ + ตรวจผล
// ============================================================================

/**
 * เขียนเฉพาะ stream ที่มีคำสั่งถูกแก้
 * - stream ที่ใช้ร่วมกับหน้าอื่น (หัว/ท้ายกระดาษ): สร้าง stream ใหม่ให้หน้านี้หน้าเดียว (copy-on-write) ไม่แตะของเดิม
 * - stream ของหน้านี้เอง: เขียนทับ object เดิม (ข้อความเก่าไม่ค้างในไฟล์)
 */
export async function writePageContent(ed: EditDocument, pageIndex: number, edits: ContentEdit[]): Promise<void> {
  const doc = ed.doc;
  const page = doc.getPage(pageIndex);
  const { content, segments } = await getPageContent(doc, pageIndex);
  const sorted = [...edits].sort((a, b) => a.start - b.start);
  for (const seg of segments) {
    const inside = sorted.filter(e => e.start >= seg.start && e.end <= seg.end);
    const crossing = sorted.filter(e => e.start < seg.end && e.end > seg.start && !(e.start >= seg.start && e.end <= seg.end));
    if (crossing.length) throw new Error('คำสั่งที่ต้องแก้คร่อมระหว่าง content stream สองชุด ยังไม่รองรับ');
    if (!inside.length) continue;
    let text = '';
    let last = seg.start;
    for (const e of inside) { text += content.slice(last, e.start) + e.text; last = e.end; }
    text += content.slice(last, seg.end);
    const stream = doc.context.flateStream(Uint8Array.from(text, c => c.charCodeAt(0) & 0xff));
    if (seg.ref && !isStreamShared(doc, seg.ref, pageIndex)) {
      doc.context.assign(seg.ref, stream);
    } else {
      const newRef = doc.context.register(stream);
      const contents = page.node.get(PDFName.of('Contents'));
      const arr = contents instanceof PDFRef ? doc.context.lookup(contents) : contents;
      if (seg.arrayIndex >= 0 && arr instanceof PDFArray) {
        // ถ้า array เองก็ใช้ร่วม ให้สร้าง array ใหม่ของหน้านี้
        const items = arr.asArray().slice();
        items[seg.arrayIndex] = newRef;
        page.node.set(PDFName.of('Contents'), doc.context.obj(items));
      } else {
        page.node.set(PDFName.of('Contents'), newRef);
      }
    }
  }
}

export interface ContentEdit { start: number; end: number; text: string }

/**
 * เขียนคำสั่งที่แก้กลับลง Form XObject เดิม (object เดิม ข้อความเก่าไม่ค้างในไฟล์)
 * คง /BBox /Matrix /Resources และค่าอื่นของฟอร์มไว้ทั้งหมด เปลี่ยนเฉพาะเนื้อ stream
 * ฟอร์มที่ใช้ร่วมหลายที่ถูกล็อกตั้งแต่ตอนโหลด จึงไม่มาถึงตรงนี้
 */
export function writeFormContent(ed: EditDocument, form: FormUnit, edits: ContentEdit[]): void {
  const ctx = ed.doc.context;
  const old = ctx.lookup(form.ref);
  if (!(old instanceof PDFRawStream)) throw new Error('ไม่พบชั้นข้อความ (Form XObject) เดิม');
  const sorted = [...edits].sort((a, b) => a.start - b.start);
  let text = '';
  let last = 0;
  for (const e of sorted) { text += form.content.slice(last, e.start) + e.text; last = e.end; }
  text += form.content.slice(last);
  const keep: Record<string, any> = {};
  for (const [k, v] of old.dict.entries()) {
    const name = k.asString().replace(/^\//, '');
    if (name === 'Length' || name === 'Filter' || name === 'DecodeParms') continue;
    keep[name] = v;
  }
  ctx.assign(form.ref, ctx.flateStream(Uint8Array.from(text, c => c.charCodeAt(0) & 0xff), keep));
}

export interface ApplyLineEditOptions {
  /**
   * ฟอนต์ฉบับเต็มที่มีให้ (เช่น Sarabun ที่มากับแอป) — ถ้าฟอนต์ในไฟล์ไม่มีตัวที่พิมพ์ และฟอนต์ฉบับเต็ม
   * ตรวจแล้วว่าเป็นฟอนต์เดียวกันทุก glyph ที่ใช้อยู่ จะเพิ่มเป็นฟอนต์คู่ (companion) แล้วใช้เฉพาะตัวที่ขาด
   */
  fullFonts?: { name: string; bytes: Uint8Array }[];
}

export async function applyLineEdit(bytes: ArrayBuffer, lineId: string, newText: string, opts: ApplyLineEditOptions = {}): Promise<{ ok: boolean; bytes?: Uint8Array; plan: LineEditPlan; addedFont?: string }> {
  let ed = await loadEditDocument(bytes);
  let line = ed.pages.flatMap(p => p.lines).find(l => l.id === lineId);
  if (!line) return { ok: false, plan: { ok: false, error: 'ไม่พบบรรทัดที่เลือก (เอกสารอาจเปลี่ยนไปแล้ว)' } };
  let plan = planLineEdit(ed, line, newText);
  let addedFont: string | undefined;
  // ฟอนต์คู่ (ฉบับเต็มตัวเดียวกัน) ใช้เมื่อ: ไม่มีฟอนต์ไหนในหน้ามีตัวนั้น หรือมีแต่ต้องยืมจากฟอนต์ต่างตระกูล (รูปไม่เหมือน)
  const borrowed = plan.ok && plan.borrowedOtherFamily;
  if (((!plan.ok && plan.missing?.length) || borrowed) && opts.fullFonts?.length) {
    const added = await addCompanionFont(ed, line, opts.fullFonts);
    if (added) {
      // โหลดใหม่ให้ฟอนต์คู่เป็นหนึ่งในฟอนต์ของชั้นนี้ แล้ววางแผนอีกครั้ง
      const ed2 = await loadEditDocument((await ed.doc.save({ useObjectStreams: false })).slice().buffer);
      const line2 = ed2.pages.flatMap(p => p.lines).find(l => l.id === lineId);
      const retry = line2 ? planLineEdit(ed2, line2, newText) : null;
      if (retry?.ok && line2 && !(borrowed && retry.borrowedOtherFamily)) { ed = ed2; line = line2; plan = retry; addedFont = added; }
      else if (borrowed) {
        // ฟอนต์คู่ไม่ช่วย → ใช้แผนเดิม (ยืมแบบปรับขนาด) บนเอกสารเดิมที่ไม่มีฟอนต์คู่ค้างอยู่
        ed = await loadEditDocument(bytes.slice(0));
        line = ed.pages.flatMap(p => p.lines).find(l => l.id === lineId)!;
        plan = planLineEdit(ed, line, newText);
      } else if (!line2) return { ok: false, plan: { ok: false, error: 'ไม่พบบรรทัดที่เลือกหลังเพิ่มฟอนต์' } };
    }
  }
  return finishLineEdit(ed, line, plan, addedFont);
}

async function finishLineEdit(ed: EditDocument, line: TextLine, plan: LineEditPlan, addedFont?: string): Promise<{ ok: boolean; bytes?: Uint8Array; plan: LineEditPlan; addedFont?: string }> {
  if (!plan.ok || !plan.edits) return { ok: false, plan };
  if (line.unit >= 0) writeFormContent(ed, ed.pages[line.pageIndex].forms[line.unit], plan.edits);
  else await writePageContent(ed, line.pageIndex, plan.edits);
  // ถ้าฟอนต์ในบรรทัดนี้ถูกซ่อม ToUnicode อัตโนมัติไว้ ให้เขียนตาราง ToUnicode ที่ถูกต้องลงไฟล์ที่บันทึกด้วย
  const ctx = ed.doc.context;
  for (const f of ed.fonts.values()) {
    if (!f.toUniRepaired) continue;
    const entries = [...f.toUni.entries()].filter(([, u]) => u && u !== '\uFFFD').sort((a, b) => a[0] - b[0]);
    if (!entries.length) continue;
    const cmap = buildToUnicodeCMapStream(entries, f.bytesPerCode);
    const tuStream = ctx.flateStream(cmap);
    const tuRef = f.dict.get(PDFName.of('ToUnicode'));
    if (tuRef instanceof PDFRef) ctx.assign(tuRef, tuStream);
    else f.dict.set(PDFName.of('ToUnicode'), ctx.register(tuStream));
  }
  const out = await ed.doc.save({ useObjectStreams: false });
  return { ok: true, bytes: out, plan, addedFont };
}

// ----------------------------------------------------------------------------
// ฟอนต์คู่ (companion): ฟอนต์ฉบับเต็มตัวเดียวกับที่ฝัง เพิ่มเป็น resource ใหม่ข้าง ๆ ฟอนต์เดิม
// ใช้กับฟอนต์ทุกแบบ (รวม TrueType ธรรมดาที่เติม glyph ลงตัวเดิมไม่ได้) — ฟอนต์เดิมไม่ถูกแตะ
// ----------------------------------------------------------------------------

const glyphSig = (g: any, scale: number) =>
  (g?.path?.commands || []).map((c: any) => c.command + c.args.map((v: number) => Math.round(v * scale)).join(',')).join(';');

/** ฟอนต์ฉบับเต็มเป็นฟอนต์เดียวกับที่ฝังไหม: ทุก glyph ที่เอกสารใช้ ต้องมีรูปเหมือนกันทุกจุดและกว้างเท่ากันในฉบับเต็ม */
function isSameFontAs(font: PdfFontInfo, full: any): boolean {
  if (!font.program || !font.usedCodes.size) return false;
  const sE = 1000 / (font.program.unitsPerEm || 1000);
  const sF = 1000 / (full.unitsPerEm || 1000);
  const byAbs = new Map<string, number[]>();
  const byRel = new Map<string, number[]>();
  for (let gid = 0; gid < full.numGlyphs; gid++) {
    try {
      const g = full.getGlyph(gid);
      const aw = Math.round((g.advanceWidth || 0) * sF);
      const s = glyphSig(g, sF);
      const r = relOutlineSig(g, sF);
      if (s) byAbs.set(s, [...(byAbs.get(s) || []), aw]);
      if (r) byRel.set(r, [...(byRel.get(r) || []), aw]);
    } catch { /* ignore */ }
  }
  let checked = 0;
  let matched = 0;
  for (const code of font.usedCodes) {
    const glyphs: any[] = [];
    try {
      if (font.isCID) { const gid = font.codeToGid(code); if (gid !== null) glyphs.push(font.program.getGlyph(gid)); }
      else {
        glyphs.push(font.program.getGlyph(code));
        try { glyphs.push(font.program.glyphForCodePoint(code)); } catch { /* ignore */ }
      }
    } catch { /* ignore */ }
    const w = font.widthOf(code);
    const found = glyphs.some(g => {
      const gw = Math.round((g?.advanceWidth || 0) * sE);
      const absList = byAbs.get(glyphSig(g, sE)) || [];
      if (absList.some(fw => Math.abs(fw - w) <= 3 || Math.abs(fw - gw) <= 3)) return true;
      const relList = byRel.get(relOutlineSig(g, sE)) || [];
      return relList.some(fw => Math.abs(fw - w) <= 3 || Math.abs(fw - gw) <= 3);
    });
    if (found) matched++;
    checked++;
  }
  return checked > 0 && matched / checked >= 0.85;
}

/**
 * เพิ่มฟอนต์ฉบับเต็ม (ที่ตรวจแล้วว่าเป็นตัวเดียวกับฟอนต์ในบรรทัดนี้) เป็นฟอนต์ Type0 ใหม่
 * ใน /Resources ทุกชุดที่ใช้ฟอนต์เดิม — คืนชื่อฟอนต์ที่เพิ่ม หรือ null ถ้าไม่มีตัวที่ตรง
 */
async function addCompanionFont(ed: EditDocument, line: TextLine, fullFonts: { name: string; bytes: Uint8Array }[]): Promise<string | null> {
  const fontkit = await getFontkit();
  const lineFonts = [...new Set(line.glyphs.map(g => g.font))];
  for (const ff of fullFonts) {
    let full: any;
    try { full = fontkit.create(ff.bytes); if (full.fonts) continue; } catch { continue; }
    const target = lineFonts.find(f => isSameFontAs(f, full));
    if (!target) continue;
    const ctx = ed.doc.context;
    const sF = 1000 / (full.unitsPerEm || 1000);
    let psName = 'Font';
    try { const n = full.postscriptName; if (typeof n === 'string' && n) psName = n.replace(/[^A-Za-z0-9-]/g, ''); } catch { /* ignore */ }
    const baseFont = `QSFULL+${psName}`;
    // 1) font program + descriptor
    const ffStream = ctx.flateStream(ff.bytes, { Length1: ff.bytes.length });
    const bbox = full.bbox || { minX: 0, minY: -250, maxX: 1000, maxY: 1000 };
    const descriptor = ctx.obj({
      Type: 'FontDescriptor', FontName: baseFont, Flags: 4,
      FontBBox: [bbox.minX, bbox.minY, bbox.maxX, bbox.maxY].map(v => Math.round(v * sF)),
      ItalicAngle: full.italicAngle || 0,
      Ascent: Math.round((full.ascent || 1000) * sF), Descent: Math.round((full.descent || -250) * sF),
      CapHeight: Math.round((full.capHeight || 700) * sF), StemV: 80,
      FontFile2: ctx.register(ffStream),
    });
    // 2) ความกว้างทุก glyph (รหัส = GID)
    const widths: number[] = [];
    for (let gid = 0; gid < full.numGlyphs; gid++) {
      let w = 0; try { w = Math.round(full.getGlyph(gid).advanceWidth * sF); } catch { /* ignore */ }
      widths.push(w);
    }
    const cidFont = ctx.obj({
      Type: 'Font', Subtype: 'CIDFontType2', BaseFont: baseFont,
      CIDSystemInfo: { Registry: PDFString.of('Adobe'), Ordering: PDFString.of('Identity'), Supplement: 0 },
      FontDescriptor: ctx.register(descriptor), DW: 1000,
      W: [0, widths], CIDToGIDMap: 'Identity',
    });
    // 3) ToUnicode: cmap ของฟอนต์ + รูปสำรองที่ GSUB บอกได้ (คัดลอก/ค้นหาข้อความได้ถูกในทุกโปรแกรม)
    const uni = new Map<number, string>();
    for (const cp of full.characterSet || []) {
      try {
        const gid = full.glyphForCodePoint(cp).id;
        if (gid && !uni.has(gid)) {
          const ch = THAI_PUA_MAP[cp] ?? (!(cp >= 0xE000 && cp <= 0xF8FF) ? String.fromCodePoint(cp) : '');
          if (ch) uni.set(gid, ch);
        }
      } catch { /* ignore */ }
    }
    for (const [gid, ch] of alternatesFromLayout(fontkit.create(ff.bytes))) if (!uni.has(gid)) uni.set(gid, ch);
    const entries = [...uni.entries()].sort((a, b) => a[0] - b[0]);
    let cmap = '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n';
    for (let i = 0; i < entries.length; i += 100) {
      const chunk = entries.slice(i, i + 100);
      cmap += `${chunk.length} beginbfchar\n` + chunk.map(([code, u]) => `<${code.toString(16).padStart(4, '0')}> <${[...u].map(c => c.charCodeAt(0).toString(16).padStart(4, '0')).join('')}>`).join('\n') + '\nendbfchar\n';
    }
    cmap += 'endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend';
    const type0Ref = ctx.register(ctx.obj({
      Type: 'Font', Subtype: 'Type0', BaseFont: baseFont, Encoding: 'Identity-H',
      DescendantFonts: [ctx.register(cidFont)], ToUnicode: ctx.register(ctx.flateStream(cmap)),
    }));
    // 4) เพิ่มใน /Font ของทุก resources ที่มีฟอนต์เดิม (หน้าและ Form XObject)
    const fontDicts = new Set<PDFDict>();
    ed.pages.forEach((pg, p) => {
      if ([...pg.fonts.values()].includes(target)) {
        const fd = ed.doc.getPage(p).node.Resources()?.lookup(PDFName.of('Font'));
        if (fd instanceof PDFDict) fontDicts.add(fd);
      }
      for (const form of pg.forms) {
        if (![...form.fonts.values()].includes(target)) continue;
        const x = ctx.lookup(form.ref);
        const res = x instanceof PDFRawStream ? x.dict.lookup(PDFName.of('Resources')) : undefined;
        const fd = res instanceof PDFDict ? res.lookup(PDFName.of('Font')) : ed.doc.getPage(p).node.Resources()?.lookup(PDFName.of('Font'));
        if (fd instanceof PDFDict) fontDicts.add(fd);
      }
    });
    if (!fontDicts.size) continue;
    for (const fd of fontDicts) {
      let n = 1;
      while (fd.has(PDFName.of(`QSF${n}`))) n++;
      fd.set(PDFName.of(`QSF${n}`), type0Ref);
    }
    return ff.name;
  }
  return null;
}

// ============================================================================
// 8) ฟอนต์ฉบับเต็ม: ใช้เติม glyph ที่ subset ไม่มี โดยต้องพิสูจน์ว่าเป็นฟอนต์เดียวกัน
// ============================================================================

export interface FontMatchReport {
  ok: boolean;
  checked: number;
  mismatched: number;
  message: string;
}

/**
 * ตรวจว่าฟอนต์ฉบับเต็มเป็นฟอนต์เดียวกับที่ฝัง: ทุก glyph ที่เอกสารใช้ต้องมีความกว้างและกรอบรูปตรงกัน (GID เดียวกัน)
 */
export async function verifyFullFont(font: PdfFontInfo, fullFontBytes: Uint8Array): Promise<FontMatchReport & { full?: any }> {
  if (!font.isCID) return { ok: false, checked: 0, mismatched: 0, message: 'รองรับการเติม glyph เฉพาะฟอนต์แบบ Type0 (CID) เท่านั้น' };
  const fontkit = await getFontkit();
  let full: any;
  try { full = fontkit.create(fullFontBytes); } catch { return { ok: false, checked: 0, mismatched: 0, message: 'อ่านไฟล์ฟอนต์ไม่ได้' }; }
  if (full.fonts) full = full.fonts[0]; // .ttc
  if (!font.program) return { ok: false, checked: 0, mismatched: 0, message: 'ไม่มีฟอนต์ที่ฝังให้เทียบ' };
  const scaleE = 1000 / (font.program.unitsPerEm || 1000);
  const scaleF = 1000 / (full.unitsPerEm || 1000);
  let checked = 0, mismatched = 0;
  for (const code of font.usedCodes) {
    const gid = font.codeToGid(code);
    if (gid === null) continue;
    let ge: any, gf: any;
    try { ge = font.program.getGlyph(gid); gf = full.getGlyph(gid); } catch { mismatched++; continue; }
    checked++;
    // เข้มงวด: ความกว้างเท่ากันพอดี และเส้นขอบเหมือนกันทุกจุด (ฟอนต์ที่ "หน้าตาคล้าย" แต่ไม่ใช่ตัวเดียวกันจะไม่ผ่าน)
    const awE = Math.round(ge.advanceWidth * scaleE);
    const awF = Math.round(gf.advanceWidth * scaleF);
    const sig = (g: any, s: number) => (g?.path?.commands || []).map((c: any) => c.command + c.args.map((v: number) => Math.round(v * s)).join(',')).join(';');
    if (awE !== awF || sig(ge, scaleE) !== sig(gf, scaleF)) mismatched++;
  }
  const ok = checked > 0 && mismatched === 0;
  return {
    ok, checked, mismatched, full,
    message: ok
      ? `ตรวจแล้ว: glyph ที่เอกสารใช้ ${checked} ตัว ตรงกับฟอนต์ที่เลือกทุกตัว (ความกว้าง/รูปทรง/ลำดับ glyph)`
      : `ฟอนต์ที่เลือกไม่ตรงกับฟอนต์ในเอกสาร (ต่างกัน ${mismatched} จาก ${checked} glyph) — ถ้าใช้จะทำให้ตัวอักษรเดิมเปลี่ยนรูป จึงไม่อนุญาต`,
  };
}

/**
 * แทน font program ที่ฝัง (subset) ด้วยฉบับเต็มที่ตรวจแล้ว: ข้อความเดิมยังใช้รหัสเดิม รูปเดิม
 * และเพิ่มความกว้าง/ToUnicode ให้ glyph ใหม่ เพื่อให้พิมพ์ตัวอักษรที่ subset ไม่มีได้ด้วยฟอนต์เดียวกัน
 */
export async function installFullFont(bytes: ArrayBuffer, fontId: string, fullFontBytes: Uint8Array): Promise<{ ok: boolean; bytes?: Uint8Array; report: FontMatchReport }> {
  const ed = await loadEditDocument(bytes);
  const font = ed.fonts.get(fontId);
  if (!font) return { ok: false, report: { ok: false, checked: 0, mismatched: 0, message: 'ไม่พบฟอนต์' } };
  const report = await verifyFullFont(font, fullFontBytes);
  if (!report.ok || !report.full) return { ok: false, report };
  const full = report.full;
  const ctx = ed.doc.context;
  const desc = ctx.lookup(font.dict.get(PDFName.of('DescendantFonts')));
  const cidFont = desc instanceof PDFArray ? desc.lookup(0) : null;
  if (!(cidFont instanceof PDFDict)) return { ok: false, report: { ...report, ok: false, message: 'โครงสร้างฟอนต์ไม่รองรับ' } };
  const descriptor = cidFont.lookup(PDFName.of('FontDescriptor'));
  if (!(descriptor instanceof PDFDict)) return { ok: false, report: { ...report, ok: false, message: 'ไม่พบ FontDescriptor' } };
  if (cidFont.get(PDFName.of('CIDToGIDMap')) && cidFont.get(PDFName.of('CIDToGIDMap'))!.toString() !== '/Identity') {
    return { ok: false, report: { ...report, ok: false, message: 'ฟอนต์นี้ใช้ CIDToGIDMap แบบตาราง ยังไม่รองรับการเติม glyph' } };
  }
  // 1) แทน font program (ถ้าเป็น .ttc ให้ใช้ไฟล์ตามที่ผู้ใช้เลือก — รองรับเฉพาะ .ttf/.otf เดี่ยว)
  const isTtc = String.fromCharCode(...fullFontBytes.slice(0, 4)) === 'ttcf';
  if (isTtc) return { ok: false, report: { ...report, ok: false, message: 'ไฟล์ .ttc (หลายฟอนต์ในไฟล์เดียว) ยังไม่รองรับ กรุณาเลือกไฟล์ .ttf' } };
  const key = descriptor.get(PDFName.of('FontFile2')) ? 'FontFile2' : 'FontFile3';
  const ffStream = ctx.flateStream(fullFontBytes, key === 'FontFile2' ? { Length1: fullFontBytes.length } : { Subtype: 'OpenType' });
  const oldRef = descriptor.get(PDFName.of(key));
  if (oldRef instanceof PDFRef) ctx.assign(oldRef, ffStream);
  else descriptor.set(PDFName.of(key), ctx.register(ffStream));
  // 2) ความกว้าง /W: glyph ที่เอกสารใช้อยู่ "คงค่าเดิมทุกตัว" (ตำแหน่งตัวอักษรเดิมไม่ขยับแม้เศษหน่วย)
  //    เฉพาะ glyph ใหม่ใช้ค่าจากฟอนต์ฉบับเต็ม
  const scale = 1000 / (full.unitsPerEm || 1000);
  const widths: PDFNumber[] = [];
  for (let gid = 0; gid < full.numGlyphs; gid++) {
    if (font.usedCodes.has(gid)) { widths.push(PDFNumber.of(font.widthOf(gid))); continue; }
    let w = 0; try { w = Math.round(full.getGlyph(gid).advanceWidth * scale); } catch { /* ignore */ }
    widths.push(PDFNumber.of(w));
  }
  cidFont.set(PDFName.of('W'), ctx.obj([PDFNumber.of(0), ctx.obj(widths)]));
  // 3) ToUnicode: เดิม + glyph ทั้งหมดจาก cmap ของฉบับเต็ม + รูปสำรองที่ GSUB ของฉบับเต็มระบุได้
  const merged = new Map([...font.toUni].filter(([, u]) => u !== '�'));
  for (const cp of full.characterSet || []) {
    try {
      const gid = full.glyphForCodePoint(cp).id;
      if (gid && !merged.has(gid)) {
        const ch = THAI_PUA_MAP[cp] ?? (!(cp >= 0xE000 && cp <= 0xF8FF) ? String.fromCodePoint(cp) : '');
        if (ch) merged.set(gid, ch);
      }
    } catch { /* ignore */ }
  }
  // ใช้ font object ใหม่สำหรับ shaping: fontkit แคช glyph ที่เรียกผ่าน getGlyph() โดยไม่มี codePoints
  const __alt = alternatesFromLayout((await getFontkit()).create(fullFontBytes));
  for (const [gid, ch] of __alt) if (!merged.has(gid)) merged.set(gid, ch);
  const entries = [...merged.entries()].sort((a, b) => a[0] - b[0]);
  let cmap = '/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n';
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = entries.slice(i, i + 100);
    cmap += `${chunk.length} beginbfchar\n` + chunk.map(([code, u]) => `<${code.toString(16).padStart(4, '0')}> <${[...u].map(c => c.charCodeAt(0).toString(16).padStart(4, '0')).join('')}>`).join('\n') + '\nendbfchar\n';
  }
  cmap += 'endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend';
  const tuStream = ctx.flateStream(cmap);
  const tuRef = font.dict.get(PDFName.of('ToUnicode'));
  if (tuRef instanceof PDFRef) ctx.assign(tuRef, tuStream);
  else font.dict.set(PDFName.of('ToUnicode'), ctx.register(tuStream));
  // ชื่อฟอนต์: ตัด prefix subset (ไม่ใช่ subset แล้ว)
  const out = await ed.doc.save({ useObjectStreams: false });
  return { ok: true, bytes: out, report };
}

/** สร้างสตรีม ToUnicode CMap จาก Map<code, unicode> (รองรับทั้ง 1-byte และ 2-byte code) */
function buildToUnicodeCMapStream(entries: [number, string][], bytesPerCode: 1 | 2): string {
  const padLen = bytesPerCode === 2 ? 4 : 2;
  const maxCode = bytesPerCode === 2 ? 'FFFF' : 'FF';
  let cmap = `/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def\n/CMapName /Adobe-Identity-UCS def\n/CMapType 2 def\n1 begincodespacerange\n<${'0'.repeat(padLen)}> <${maxCode}>\nendcodespacerange\n`;
  for (let i = 0; i < entries.length; i += 100) {
    const chunk = entries.slice(i, i + 100);
    cmap += `${chunk.length} beginbfchar\n` + chunk.map(([code, u]) => `<${code.toString(16).padStart(padLen, '0')}> <${[...u].map(c => c.charCodeAt(0).toString(16).padStart(4, '0')).join('')}>`).join('\n') + '\nendbfchar\n';
  }
  cmap += 'endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend';
  return cmap;
}

/**
 * ถอดรหัส ToUnicode ของฟอนต์ทุกชุดในเอกสารที่ยังมีตัวอักษรไม่ทราบความหมาย (U+FFFD)
 * โดยเทียบ "เส้นขอบ glyph จริง" กับฟอนต์ฉบับเต็ม — ใช้ได้แม้ฟอนต์ subset จะเรียงหมายเลข GID ใหม่
 * หรือใช้ตาราง CIDToGIDMap หรือฝังแยกหลายชุดตามหน้า (ไม่แก้ FontFile2 จึงไม่เปลี่ยนภาพหน้าแม้แต่พิกเซลเดียว)
 */
export async function repairToUnicodeWithFullFonts(
  bytes: ArrayBuffer,
  fullFonts: { name: string; bytes: Uint8Array }[]
): Promise<{
  ok: boolean;
  bytes?: Uint8Array;
  recoveredCodes: number;
  matchedFontNames: string[];
  matchedFullFonts: { name: string; bytes: Uint8Array }[];
  remainingUnknown: number;
  message: string;
}> {
  const ed = await loadEditDocument(bytes);
  const targets = [...ed.fonts.values()].filter(f =>
    f.program && [...f.usedCodes].some(c => !f.toUni.has(c) || f.toUni.get(c) === '\uFFFD')
  );
  if (!targets.length) {
    return { ok: true, recoveredCodes: 0, matchedFontNames: [], matchedFullFonts: [], remainingUnknown: 0, message: 'ไม่พบตัวอักษรที่ขาดความหมายในเอกสาร' };
  }

  const fontkit = await getFontkit();
  type FullLookup = {
    name: string;
    bytes: Uint8Array;
    full: any;
    byAbs: Map<string, { uni: string; aw: number }[]>;
    byRel: Map<string, { uni: string; aw: number; isMark: boolean }[]>;
  };

  const buildLookup = (ff: { name: string; bytes: Uint8Array }): FullLookup | null => {
    let full: any;
    try { full = fontkit.create(ff.bytes); if (full.fonts) full = full.fonts[0]; } catch { return null; }
    if (!full || !full.numGlyphs) return null;
    const sF = 1000 / (full.unitsPerEm || 1000);
    const gidToUni = new Map<number, string>();
    for (const cp of full.characterSet || []) {
      try {
        const gid = full.glyphForCodePoint(cp)?.id;
        if (!gid || gidToUni.has(gid) || cp < 0x20 || cp === 0xFFFF) continue;
        if (THAI_PUA_MAP[cp]) gidToUni.set(gid, THAI_PUA_MAP[cp]);
        else if (!(cp >= 0xE000 && cp <= 0xF8FF)) gidToUni.set(gid, String.fromCodePoint(cp));
      } catch { /* ignore */ }
    }
    try {
      for (const [gid, ch] of alternatesFromLayout(fontkit.create(ff.bytes))) {
        if (!gidToUni.has(gid)) gidToUni.set(gid, normalizeThaiPua(ch));
      }
    } catch { /* ignore */ }
    for (let gid = 1; gid < full.numGlyphs; gid++) {
      if (gidToUni.has(gid)) continue;
      try {
        const u = unicodeFromGlyphName(full.getGlyph(gid)?.name);
        if (u) gidToUni.set(gid, u);
      } catch { /* ignore */ }
    }

    const byAbs = new Map<string, { uni: string; aw: number }[]>();
    const byRel = new Map<string, { uni: string; aw: number; isMark: boolean }[]>();
    for (const [gid, uni] of gidToUni) {
      try {
        const g = full.getGlyph(gid);
        const aw = Math.round((g.advanceWidth || 0) * sF);
        const abs = glyphSig(g, sF);
        const rel = relOutlineSig(g, sF);
        const isMark = /^[ัิ-ฺ็-๎]+$/.test(uni);
        if (abs) byAbs.set(abs, [...(byAbs.get(abs) || []), { uni, aw }]);
        if (rel) byRel.set(rel, [...(byRel.get(rel) || []), { uni, aw, isMark }]);
      } catch { /* ignore */ }
    }
    return { name: ff.name, bytes: ff.bytes, full, byAbs, byRel };
  };

  const lookups = new Map<string, FullLookup | null>();
  const getLookup = (ff: { name: string; bytes: Uint8Array }) => {
    if (!lookups.has(ff.name)) lookups.set(ff.name, buildLookup(ff));
    return lookups.get(ff.name) ?? null;
  };

  const ctx = ed.doc.context;
  let recoveredCodes = 0;
  const matchedFontNames = new Set<string>();
  const matchedFullMap = new Map<string, { name: string; bytes: Uint8Array }>();

  for (const font of targets) {
    // หาฟอนต์ฉบับเต็มที่ตรงกับฟอนต์ชุดนี้ (ลองตัวที่ชื่อตระกูลตรงก่อนเพื่อความเร็ว)
    const wantFam = fontFamily(font);
    const ordered = [...fullFonts].sort((a, b) => {
      const aHit = a.name.toLowerCase().replace(/[^a-z0-9ก-๙]/g, '').includes(wantFam) ? 0 : 1;
      const bHit = b.name.toLowerCase().replace(/[^a-z0-9ก-๙]/g, '').includes(wantFam) ? 0 : 1;
      return aHit - bHit;
    });

    let chosen: FullLookup | null = null;
    for (const ff of ordered) {
      const lk = getLookup(ff);
      if (!lk) continue;
      if (isSameFontAs(font, lk.full)) { chosen = lk; break; }
    }
    if (!chosen) continue;

    const sE = 1000 / (font.program.unitsPerEm || 1000);
    const merged = new Map<number, string>();
    for (const [code, u] of font.toUni) if (u && u !== '\uFFFD') merged.set(code, u);

    let fontRecovered = 0;
    for (const code of font.usedCodes) {
      const existing = merged.get(code);
      const checkCorruptAscii = !!existing && /^[\x21-\x7E]$/.test(existing);
      if (existing && !checkCorruptAscii) continue;
      const gid = font.isCID ? font.codeToGid(code) : code;
      if (gid === null) continue;
      try {
        const g = font.program.getGlyph(gid);
        const wPdf = font.widthOf(code);
        const wEmb = Math.round((g.advanceWidth || 0) * sE);
        const abs = glyphSig(g, sE);
        const rel = relOutlineSig(g, sE);
        let hit: string | undefined;
        // 1) ตรงเส้นขอบพิกัดจริง + ความกว้าง (±3)
        const absList = abs ? chosen.byAbs.get(abs) : undefined;
        if (absList?.length) {
          hit = (absList.find(x => Math.abs(x.aw - wPdf) <= 3 || Math.abs(x.aw - wEmb) <= 3) ?? absList[0]).uni;
        }
        // 2) ตรงเส้นขอบสัมพัทธ์ (กรณีเลื่อนตำแหน่ง) + ความกว้าง (±3)
        if (!hit && rel) {
          const relList = chosen.byRel.get(rel);
          if (relList?.length) {
            hit = (relList.find(x => Math.abs(x.aw - wPdf) <= 3 || Math.abs(x.aw - wEmb) <= 3)
              ?? (wEmb === 0 ? relList.find(x => x.isMark) : undefined))?.uni;
          }
        }
        if (hit && (!checkCorruptAscii || (/[ก-๛]/.test(hit) && hit !== existing))) {
          merged.set(code, hit);
          fontRecovered++;
        }
      } catch { /* ignore */ }
    }

    if (fontRecovered > 0) {
      const entries = [...merged.entries()].sort((a, b) => a[0] - b[0]);
      const cmap = buildToUnicodeCMapStream(entries, font.bytesPerCode);
      const tuStream = ctx.flateStream(cmap);
      const tuRef = font.dict.get(PDFName.of('ToUnicode'));
      if (tuRef instanceof PDFRef) ctx.assign(tuRef, tuStream);
      else font.dict.set(PDFName.of('ToUnicode'), ctx.register(tuStream));
      recoveredCodes += fontRecovered;
      matchedFontNames.add(chosen.name);
      matchedFullMap.set(chosen.name, { name: chosen.name, bytes: chosen.bytes });
    }
  }

  if (recoveredCodes === 0) {
    return {
      ok: false,
      recoveredCodes: 0,
      matchedFontNames: [],
      matchedFullFonts: [],
      remainingUnknown: ed.unknownCount,
      message: 'ไม่พบฟอนต์ฉบับเต็มที่เส้นขอบตัวอักษรตรงกับฟอนต์ในไฟล์นี้',
    };
  }

  const out = await ed.doc.save({ useObjectStreams: false });
  const verify = await loadEditDocument(out.slice().buffer);
  return {
    ok: true,
    bytes: out,
    recoveredCodes,
    matchedFontNames: [...matchedFontNames],
    matchedFullFonts: [...matchedFullMap.values()],
    remainingUnknown: verify.unknownCount,
    message: verify.unknownCount === 0
      ? `ถอดรหัสข้อความสำเร็จครบทุกตัวอักษร (${recoveredCodes} รหัส) ด้วยฟอนต์ ${[...matchedFontNames].join(', ')}`
      : `ถอดรหัสเพิ่มได้ ${recoveredCodes} รหัส (เหลือไม่ทราบความหมายอีก ${verify.unknownCount} ตัว)`,
  };
}

// ============================================================================
// 9) ตรวจผลด้วยภาพ: ส่วนอื่นของหน้าต้องไม่เปลี่ยน (บท 25)
// ============================================================================

export interface VisualCheck {
  changedPixelsOutside: number;
  changedPixelsInside: number;
  ok: boolean;
  /** กรอบของพิกเซลที่เปลี่ยนนอกบริเวณที่อนุญาต (พิกัดภาพที่ scale 1.5) */
  outsideBox?: [number, number, number, number] | null;
  allowed?: [number, number, number, number];
}

/**
 * เรนเดอร์หน้าเดิมและหน้าใหม่ แล้วนับพิกเซลที่เปลี่ยน "นอก" บริเวณที่อนุญาต (บรรทัดที่แก้ ขยายไปถึงขอบขวาหน้า)
 */
export async function visualCheckEdit(
  pdfjs: any,
  before: ArrayBuffer | Uint8Array,
  after: Uint8Array,
  pageIndex: number,
  allowBox: [number, number, number, number]
): Promise<VisualCheck> {
  const render = async (data: ArrayBuffer | Uint8Array) => {
    const d = await pdfjs.getDocument({ data: data instanceof Uint8Array ? data.slice(0) : new Uint8Array((data as ArrayBuffer).slice(0)) }).promise;
    const pg = await d.getPage(pageIndex + 1);
    const vp = pg.getViewport({ scale: 1.5 });
    const c = document.createElement('canvas');
    c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
    const ctx = c.getContext('2d')!;
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
    await pg.render({ canvasContext: ctx, viewport: vp, canvas: c }).promise;
    return { c, vp };
  };
  const a = await render(before);
  const b = await render(after);
  const w = Math.min(a.c.width, b.c.width);
  const h = Math.min(a.c.height, b.c.height);
  const da = a.c.getContext('2d')!.getImageData(0, 0, w, h).data;
  const db = b.c.getContext('2d')!.getImageData(0, 0, w, h).data;
  const [x0, y0] = a.vp.convertToViewportPoint(allowBox[0], allowBox[1]);
  const [x1, y1] = a.vp.convertToViewportPoint(allowBox[2], allowBox[3]);
  // บริเวณที่อนุญาต = บรรทัดที่แก้ รวมวรรณยุกต์/สระบนและล่างของบรรทัดนั้น ไปจนสุดขอบขวา (ข้อความที่เหลือเลื่อนตาม)
  const lineH = Math.abs(y1 - y0);
  const minX = Math.min(x0, x1) - 4, maxX = w;
  const minY = Math.min(y0, y1) - lineH * 0.45 - 2, maxY = Math.max(y0, y1) + lineH * 0.3 + 2;
  let outside = 0, inside = 0;
  let outBox: [number, number, number, number] | null = null;
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const p = (y * w + x) * 4;
      const diff = Math.abs(da[p] - db[p]) + Math.abs(da[p + 1] - db[p + 1]) + Math.abs(da[p + 2] - db[p + 2]);
      if (diff < 30) continue;
      if (x >= minX && x <= maxX && y >= minY && y <= maxY) inside++;
      else {
        outside++;
        outBox = outBox ? [Math.min(outBox[0], x), Math.min(outBox[1], y), Math.max(outBox[2], x), Math.max(outBox[3], y)] : [x, y, x, y];
      }
    }
  }
  return { changedPixelsOutside: outside, changedPixelsInside: inside, ok: outside === 0, outsideBox: outBox, allowed: [minX, minY, maxX, maxY] };
}

export function describeFont(f: PdfFontInfo): { name: string; type: string; status: string; editable: boolean } {
  const type = f.isCID ? 'Type0 / CID' : f.subtype.replace('/', '');
  return {
    name: f.displayName,
    type: `${type}${f.isSubset ? ' • ฝังแบบ subset' : f.embedded ? ' • ฝังทั้งชุด' : ' • ไม่ฝัง'}`,
    status: f.editable ? 'แก้ไขได้ด้วยฟอนต์เดิม' : (f.reason || 'แก้ไขไม่ได้'),
    editable: f.editable,
  };
}

// re-export helper
export { PDFHexString };

// ============================================================================
// ซ่อมชื่อเอกสาร (Info /Title) ที่เสียมาจากโปรแกรมสร้าง PDF
// ============================================================================

/**
 * บางโปรแกรม (เช่น "Microsoft: Print To PDF") เขียน /Title ภาษาไทยโดยตัด byte สูงของ UTF-16 ทิ้ง
 * เหลือแค่ byte ต่ำ เช่น "ใ" (U+0E43) → "C", "บ" (U+0E1A) → 0x1A จนแท็บเบราว์เซอร์แสดงชื่อเพี้ยน
 * ฟังก์ชันนี้ตรวจรูปแบบนั้น แล้วกู้กลับเป็นภาษาไทย (ใส่ byte 0x0E คืน) ถ้ากู้ไม่ได้จะใช้ชื่อไฟล์แทน
 * ไม่แตะไฟล์ที่ชื่อเอกสารปกติ
 */
const isTitleCtl = (n: number) => n < 0x20 && n !== 9 && n !== 10 && n !== 13;

/** raw = byte ดิบของ /Title (ต้องใช้ byte ดิบ เพราะ PDFDocEncoding แปลง 0x18–0x1F เป็นเครื่องหมายเสียง) */
export function recoverTruncatedThaiTitle(raw: Uint8Array): string | null {
  // ต้องมีอักขระควบคุม (< 0x20) ซึ่งชื่อเอกสารปกติไม่มี จึงถือว่าเสียแน่นอน
  if (!raw.some(isTitleCtl)) return null;
  if (raw.some(n => n > 0x7f)) return null;
  const m = String.fromCharCode(...raw).match(/^([\s\S]*?)(\.[A-Za-z0-9]{2,5})?$/)!;
  const body = m[1];
  const ext = m[2] || '';
  let out = '';
  for (const c of body) {
    const n = c.charCodeAt(0);
    // ช่วงอักษรไทยที่มีจริง U+0E01–U+0E3A และ U+0E3F–U+0E5B
    if ((n >= 0x01 && n <= 0x3a) || (n >= 0x3f && n <= 0x5b)) out += String.fromCharCode(0x0e00 + n);
    else return null;
  }
  return out + ext;
}

/** คืน bytes ใหม่ถ้าซ่อม /Title แล้ว, คืน null ถ้าชื่อเอกสารปกติอยู่แล้ว */
export async function repairBrokenTitle(bytes: Uint8Array | ArrayBuffer, fallbackTitle: string): Promise<Uint8Array | null> {
  const doc = await PDFDocument.load(bytes.slice(0), { updateMetadata: false });
  const infoRef = doc.context.trailerInfo.Info;
  const info = infoRef ? doc.context.lookup(infoRef) : undefined;
  if (!(info instanceof PDFDict)) return null;
  const t = info.lookup(PDFName.of('Title'));
  // แตะเฉพาะ literal string ที่ไม่ใช่ UTF-16 — ชื่อที่เป็น hex/UTF-16 ถูกต้องอยู่แล้ว
  if (!(t instanceof PDFString)) return null;
  const raw = t.asBytes();
  if (raw[0] === 0xfe && raw[1] === 0xff) return null;
  if (!raw.some(isTitleCtl)) return null;
  doc.setTitle(recoverTruncatedThaiTitle(raw) ?? fallbackTitle);
  return doc.save({ useObjectStreams: false });
}

// ============================================================================
// 10) ช่องฟอร์ม (AcroForm) ที่ไฟล์มีอยู่แล้ว: แสดงเป็นช่องสีฟ้าให้พิมพ์ได้ทันที
// ============================================================================

export interface FormFieldBox {
  name: string;
  type: 'text' | 'checkbox';
  pageIndex: number;
  /** [x1, y1, x2, y2] ใน user space ของหน้า */
  rect: [number, number, number, number];
  value: string;
  checked: boolean;
  maxLen?: number;
  /** แบ่งช่องเท่า ๆ กันทีละตัว (เช่น เลขประจำตัวผู้เสียภาษี 13 หลัก) */
  comb: boolean;
  multiline: boolean;
  readOnly: boolean;
}

/** รายการช่องฟอร์มทุกหน้า (เฉพาะช่องข้อความและช่องติ๊ก) — ไฟล์ที่ไม่มีฟอร์มคืน [] */
export async function listFormFields(bytes: ArrayBuffer | Uint8Array): Promise<FormFieldBox[]> {
  const { PDFTextField, PDFCheckBox } = await import('pdf-lib');
  let doc: PDFDocument;
  try { doc = await PDFDocument.load(bytes.slice(0), { updateMetadata: false, ignoreEncryption: true }); } catch { return []; }
  if (!doc.catalog.lookup(PDFName.of('AcroForm'))) return [];
  // widget dict → หน้า (จาก /Annots ของแต่ละหน้า)
  const pageOf = new Map<PDFDict, number>();
  doc.getPages().forEach((p, i) => {
    const annots = p.node.lookup(PDFName.of('Annots'));
    if (annots instanceof PDFArray) for (const a of annots.asArray()) {
      const d = doc.context.lookup(a);
      if (d instanceof PDFDict) pageOf.set(d, i);
    }
  });
  const out: FormFieldBox[] = [];
  let fields: any[] = [];
  try { fields = doc.getForm().getFields(); } catch { return []; }
  for (const f of fields) {
    const isText = f instanceof PDFTextField;
    const isCheck = f instanceof PDFCheckBox;
    if (!isText && !isCheck) continue;
    let widgets: any[] = [];
    try { widgets = f.acroField.getWidgets(); } catch { continue; }
    for (const w of widgets) {
      const pageIndex = pageOf.get(w.dict);
      if (pageIndex === undefined) continue; // ช่องที่ไม่ได้อยู่บนหน้าใด (เช่น flatten ไปแล้ว)
      let r: { x: number; y: number; width: number; height: number };
      try { r = w.getRectangle(); } catch { continue; }
      if (r.width < 2 || r.height < 2) continue;
      const box: FormFieldBox = {
        name: f.getName(), type: isText ? 'text' : 'checkbox', pageIndex,
        rect: [r.x, r.y, r.x + r.width, r.y + r.height],
        value: '', checked: false, comb: false, multiline: false, readOnly: false,
      };
      try { box.readOnly = f.isReadOnly(); } catch { /* ignore */ }
      if (isText) {
        try { box.value = f.getText() ?? ''; } catch { /* ignore */ }
        try { box.maxLen = f.getMaxLength(); } catch { /* ignore */ }
        try { box.comb = f.isCombed(); } catch { /* ignore */ }
        try { box.multiline = f.isMultiline(); } catch { /* ignore */ }
      } else {
        try { box.checked = f.isChecked(); } catch { /* ignore */ }
      }
      out.push(box);
    }
  }
  return out;
}


/**
 * ใส่ค่าในช่องฟอร์ม แล้วสร้างภาพของช่อง (appearance) ใหม่ด้วยฟอนต์ไทย เพื่อให้ทุกโปรแกรมแสดงและพิมพ์ได้เหมือนกัน
 * ช่องอื่นไม่ถูกแตะ — ฟอร์มยังกรอกต่อได้ (ไม่ flatten)
 */
export async function fillFormFields(
  bytes: ArrayBuffer | Uint8Array,
  values: Record<string, string | boolean>,
  fontBytes?: Uint8Array,
): Promise<Uint8Array> {
  const { PDFTextField, PDFCheckBox } = await import('pdf-lib');
  const doc = await PDFDocument.load(bytes.slice(0), { updateMetadata: false });
  let font: any = null;
  let metrics: { ascent: number; descent: number; upm: number } | null = null;
  if (fontBytes) {
    const fk = await getFontkit();
    doc.registerFontkit(fk);
    font = await doc.embedFont(fontBytes, { subset: true });
    try { const fp = fk.create(fontBytes); metrics = { ascent: fp.ascent, descent: fp.descent, upm: fp.unitsPerEm || 1000 }; } catch { /* ignore */ }
  }
  const form = doc.getForm();
  for (const [name, v] of Object.entries(values)) {
    const f: any = form.getField(name);
    if (f instanceof PDFTextField) {
      const text = String(v ?? '');
      const max = f.getMaxLength();
      f.setText(max !== undefined ? text.slice(0, max) : text);
      // ขนาดตัวอักษรของช่อง: "อัตโนมัติ" (0 Tf) หรือใหญ่เกินช่อง → ลดให้พอดีความสูงช่อง (รวมส่วนที่ห้อยลงของ ุ ู)
      // ช่องที่ตั้งขนาดไว้แล้วและพอดีอยู่แล้ว ไม่แตะ
      try {
        const da = f.acroField.getDefaultAppearance?.() ?? '';
        const m = /([\d.]+)\s+Tf/.exec(da);
        const current = m ? Number(m[1]) : 0;
        {
          const r = f.acroField.getWidgets()[0]?.getRectangle();
          if (r) {
            // pdf-lib จัดกึ่งกลางเฉพาะส่วนเหนือเส้นฐาน ส่วนที่ห้อยลง (g, y, ุ ู) จะล้นขอบล่าง
            // จึงต้องให้ ascent + 2×descent พอดีช่อง: size ≤ H / ((ascent + 2|descent|) / unitsPerEm)
            const em = metrics ? (metrics.ascent + 2 * Math.abs(metrics.descent)) / metrics.upm : 1.6;
            let size = (r.height - 4) / em;
            if (f.isCombed() && max) size = Math.min(size, (r.width / max) * 1.1);
            size = Math.max(6, Math.floor(size * 10) / 10);
            if (current === 0 || current > size) f.setFontSize(size);
          }
        }
      } catch { /* คงค่าเดิม */ }
      if (font) f.updateAppearances(font);
    } else if (f instanceof PDFCheckBox) {
      if (v) f.check(); else f.uncheck();
    }
  }
  return doc.save({ useObjectStreams: false, updateFieldAppearances: !font });
}

// ============================================================================
// 11) ช่องว่างให้กรอก (ไฟล์ที่ไม่มีช่องฟอร์มจริง เช่น ฟอร์มที่ flatten แล้ว)
//     หาเส้นจุดไข่ปลา "....." แล้วแบ่งตามเส้นตั้งของตาราง เป็นช่องสีฟ้าให้พิมพ์
// ============================================================================

export interface BlankSlot {
  id: string;
  pageIndex: number;
  /** [x1, y1, x2, y2] ใน user space — y1 อยู่ใต้เส้นฐานเล็กน้อย */
  rect: [number, number, number, number];
  /** เส้นฐานสำหรับวางข้อความ (เหนือจุดไข่ปลาเล็กน้อย) */
  baseline: number;
  /** เส้นฐานของจุดไข่ปลาเอง */
  dotBase: number;
  /** ขนาดตัวอักษรที่แนะนำ */
  fontSize: number;
  /**
   * รูปแบบที่เรียนจากช่องที่กรอกแล้วในคอลัมน์เดียวกัน (เช่น แถวแรกของตาราง):
   * ขนาด การจัดวาง ระยะจากขอบ ระยะจากเส้นฐาน และการใส่จุลภาคหลักพัน
   */
  style?: { fontSize: number; align: 'left' | 'center' | 'right'; inset: number; rise: number; thousands: boolean };
  /** กล่องกรอกตัวเลขชุดเดียวกัน (เช่น เลขประจำตัว 10/13 หลัก) — กรอกทีเดียวทั้งชุดได้ */
  group?: { id: string; index: number; size: number; /** จำนวนช่องของแต่ละกล่องย่อย เช่น [1,4,4,1] */ pattern: number[] };
}

/** สี่เหลี่ยมที่วาดด้วย re (กล่องกรอกตัวเลข ช่องติ๊ก ฯลฯ) ใน user space */
let lastRects: { x1: number; y1: number; x2: number; y2: number }[] = [];

/** เส้นตั้งที่วาดบนหน้า (เส้นแบ่งคอลัมน์ตาราง) ใน user space — เก็บสี่เหลี่ยมไว้ใน lastRects ด้วย */
function collectVerticalRules(ops: CsOp[]): { x: number; y1: number; y2: number }[] {
  const out: { x: number; y1: number; y2: number }[] = [];
  lastRects = [];
  let ctm: Mat = [1, 0, 0, 1, 0, 0];
  const stack: Mat[] = [];
  let pathStart: [number, number] | null = null;
  let cur: [number, number] | null = null;
  const pending: { x1: number; y1: number; x2: number; y2: number }[] = [];
  const num = (t: CsToken | undefined) => (t && t.t === 'num' ? t.v : 0);
  const addSeg = (a: [number, number], b: [number, number]) => {
    const p = apply(ctm, a[0], a[1]); const q = apply(ctm, b[0], b[1]);
    pending.push({ x1: p[0], y1: p[1], x2: q[0], y2: q[1] });
  };
  for (const o of ops) {
    const a = o.operands;
    switch (o.op) {
      case 'q': stack.push(ctm); break;
      case 'Q': ctm = stack.pop() ?? ctm; break;
      case 'cm': ctm = mul([num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4]), num(a[5])], ctm); break;
      case 'm': cur = [num(a[0]), num(a[1])]; pathStart = cur; break;
      case 'l': { const n: [number, number] = [num(a[0]), num(a[1])]; if (cur) addSeg(cur, n); cur = n; break; }
      case 'h': if (cur && pathStart) addSeg(cur, pathStart); cur = pathStart; break;
      case 're': {
        const x = num(a[0]), y = num(a[1]), w = num(a[2]), h = num(a[3]);
        {
          const p = apply(ctm, x, y); const q = apply(ctm, x + w, y + h);
          lastRects.push({ x1: Math.min(p[0], q[0]), y1: Math.min(p[1], q[1]), x2: Math.max(p[0], q[0]), y2: Math.max(p[1], q[1]) });
        }
        // สี่เหลี่ยมผอม (เส้นที่วาดเป็นแท่ง) → เส้นกลาง; สี่เหลี่ยมทั่วไป → ขอบซ้าย/ขวา
        if (Math.abs(w) < 2) addSeg([x + w / 2, y], [x + w / 2, y + h]);
        else { addSeg([x, y], [x, y + h]); addSeg([x + w, y], [x + w, y + h]); }
        break;
      }
      case 'S': case 's': case 'f': case 'F': case 'f*': case 'B': case 'B*': case 'b': case 'b*':
        for (const s of pending) {
          if (Math.abs(s.x1 - s.x2) < 1.2 && Math.abs(s.y1 - s.y2) > 6) out.push({ x: (s.x1 + s.x2) / 2, y1: Math.min(s.y1, s.y2), y2: Math.max(s.y1, s.y2) });
        }
        // ช่องสี่เหลี่ยมที่วาดด้วยเส้น m/l 4 ด้านแทนคำสั่ง re (เช่น ช่องติ๊ก ☐ ในใบเสร็จ/ใบกำกับภาษี)
        if (pending.length === 4) {
          let hCnt = 0, vCnt = 0;
          for (const s of pending) {
            if (Math.abs(s.y1 - s.y2) < 0.8 && Math.abs(s.x1 - s.x2) >= 4) hCnt++;
            else if (Math.abs(s.x1 - s.x2) < 0.8 && Math.abs(s.y1 - s.y2) >= 4) vCnt++;
          }
          if (hCnt === 2 && vCnt === 2) {
            const xs = pending.flatMap(s => [s.x1, s.x2]);
            const ys = pending.flatMap(s => [s.y1, s.y2]);
            const x1 = Math.min(...xs), x2 = Math.max(...xs), y1 = Math.min(...ys), y2 = Math.max(...ys);
            if (x2 - x1 >= 5 && y2 - y1 >= 5) lastRects.push({ x1, y1, x2, y2 });
          }
        }
        pending.length = 0; cur = null; pathStart = null;
        break;
      case 'n': pending.length = 0; cur = null; pathStart = null; break;
    }
  }
  return out;
}


/** ชุดกล่องกรอกตัวเลข (เช่น เลขประจำตัวผู้เสียภาษี) ทั้งที่กรอกแล้วและยังว่าง */
export interface BoxGroup {
  id: string;
  pageIndex: number;
  /** จำนวนช่องของแต่ละกล่องย่อย เช่น [1,4,5,2,1] */
  pattern: number[];
  cells: { slot: BlankSlot; existing?: { lineId: string; glyphIndex: number; char: string } }[];
}

let boxGroupsOut: BoxGroup[] = [];
/** ทุกช่องกล่อง (รวมช่องที่มีของอยู่แล้ว เช่น ช่องติ๊กที่กากบาทไว้) */
let boxCellsOut: { pageIndex: number; rect: [number, number, number, number] }[] = [];

export function detectBoxCells(ed: EditDocument) {
  detectBlankSlots(ed);
  return boxCellsOut;
}

export function detectBoxGroups(ed: EditDocument): BoxGroup[] {
  detectBlankSlots(ed);
  return boxGroupsOut;
}

export function detectBlankSlots(ed: EditDocument): BlankSlot[] {
  boxGroupsOut = [];
  boxCellsOut = [];
  const slots: BlankSlot[] = [];
  /** รูปแบบของช่องที่กรอกแล้ว แยกตามคอลัมน์ (ขอบซ้าย-ขวาของช่อง) */
  const columnStyles: { page: number; a: number; b: number; style: NonNullable<BlankSlot['style']> }[] = [];
  ed.pages.forEach((pg, p) => {
    const rules = collectVerticalRules(pg.ops);
    const rects = lastRects;
    // ข้อความจริงทั้งหน้า (ไม่รวมจุด) ใช้ตัดช่องที่มีคนกรอกแล้ว
    const inked = pg.lines.flatMap(l => l.glyphs).filter(g => !g.virtual && g.uni.trim() && g.uni !== '.');
    // จุดไข่ปลาแนวตั้ง (ข้อความหมุน 90°) = เส้นประแบ่งช่องในกล่องกรอกตัวเลข ไม่ใช่ที่ว่างให้กรอก
    const isVerticalDots = (l: TextLine) => /^\.+$/.test(l.text) && (l.bbox[3] - l.bbox[1]) > (l.bbox[2] - l.bbox[0]) * 1.3;
    const dotDividers = pg.lines.filter(isVerticalDots).map(l => ({ x: (l.bbox[0] + l.bbox[2]) / 2, y1: l.bbox[1], y2: l.bbox[3] }));

    // --- กล่องกรอกตัวเลข/ข้อความสั้น (สี่เหลี่ยมสูง 8–24 pt): แบ่งเป็นช่องตามเส้นแบ่งภายใน ---
    const boxCells: { rect: [number, number, number, number]; h: number; box: number }[] = [];
    const seenRect = new Set<string>();
    for (const r of rects) {
      const w = r.x2 - r.x1, h = r.y2 - r.y1;
      if (h < 8 || h > 24 || w < h * 0.6 || w > 320) continue;
      const k = `${Math.round(r.x1)},${Math.round(r.y1)},${Math.round(r.x2)},${Math.round(r.y2)}`;
      if (seenRect.has(k)) continue;
      seenRect.add(k);
      const inRow = (y1: number, y2: number) => Math.min(y2, r.y2) - Math.max(y1, r.y1) > h * 0.5;
      const dividers = [
        ...dotDividers.filter(d => d.x > r.x1 + 3 && d.x < r.x2 - 3 && inRow(d.y1, d.y2)),
        ...rules.filter(d => d.x > r.x1 + 3 && d.x < r.x2 - 3 && inRow(d.y1, d.y2)),
      ];
      const n = dividers.length + 1;
      const cw = w / n;
      const boxId = seenRect.size;
      for (let c = 0; c < n; c++) {
        boxCells.push({ rect: [r.x1 + c * cw + 1, r.y1 + 1, r.x1 + (c + 1) * cw - 1, r.y2 - 1], h, box: boxId });
      }
    }
    // รูปแบบตัวเลขในกล่องที่กรอกแล้ว (ขนาด/ความสูงจากขอบล่าง) ใช้กับกล่องว่างที่สูงเท่ากัน
    const boxStyles: { h: number; fontSize: number; rise: number }[] = [];
    const cellInside = new Map<(typeof boxCells)[number], GlyphRef[]>();
    for (const c of boxCells) boxCellsOut.push({ pageIndex: p, rect: c.rect });
    for (const c of boxCells) {
      const inside = inked.filter(g => { const cx = (g.bbox[0] + g.bbox[2]) / 2; const cy = g.origin[1] + g.height * 0.3; return cx > c.rect[0] && cx < c.rect[2] && cy > c.rect[1] && cy < c.rect[3]; });
      cellInside.set(c, inside);
      if (inside.length) boxStyles.push({ h: c.h, fontSize: inside[0].height, rise: inside[0].origin[1] - (c.rect[1] - 1) });
    }
    // ชุดกล่อง: ช่องแถวเดียวกันที่อยู่ติดกัน (ระยะห่างไม่เกิน ~1.2 เท่าของความกว้างช่อง เช่น ขีดเชื่อมระหว่างกล่อง)
    // รวมทั้งช่องที่กรอกแล้วและช่องว่าง — แก้/กรอกทั้งชุดได้ที่แผงขวา
    // จัดเป็นแถวก่อน (กล่องในแถวเดียวกันอาจสูงต่างกันเศษ pt) แล้วเรียงซ้าย→ขวาในแถว
    // (เทียบกึ่งกลางแนวตั้ง — กล่องสุดท้ายของแถวบางไฟล์เตี้ยกว่ากล่องอื่น 2 pt)
    const midY = (c: (typeof boxCells)[number]) => (c.rect[1] + c.rect[3]) / 2;
    const rowsOfCells: (typeof boxCells)[] = [];
    for (const c of [...boxCells].sort((a, b) => midY(b) - midY(a))) {
      const row = rowsOfCells.find(r => Math.abs(midY(r[0]) - midY(c)) < 2.5 && Math.abs(r[0].h - c.h) < 3);
      if (row) row.push(c); else rowsOfCells.push([c]);
    }
    const sortedCells = rowsOfCells.flatMap(r => r.sort((a, b) => a.rect[0] - b.rect[0]));
    const groups: (typeof boxCells)[] = [];
    for (const c of sortedCells) {
      const g = groups[groups.length - 1];
      const prev = g?.[g.length - 1];
      const cw = c.rect[2] - c.rect[0];
      if (prev && Math.abs(midY(prev) - midY(c)) < 2.5 && Math.abs(prev.h - c.h) < 3 && c.rect[0] - prev.rect[2] < cw * 1.2 + 2) g.push(c);
      else groups.push([c]);
    }
    groups.forEach((g, gi) => {
      // รูปแบบชุด: นับช่องของแต่ละกล่องย่อยตามลำดับ (เช่น 1-4-4-1)
      const pattern: number[] = [];
      g.forEach((c, i) => { if (i === 0 || c.box !== g[i - 1].box) pattern.push(1); else pattern[pattern.length - 1]++; });
      const gid = `g${p}_${gi}`;
      const cells: BoxGroup['cells'] = [];
      // ทั้งชุดใช้ขนาดตัวอักษรและเส้นฐานเดียวกัน (อิงกล่องแรกของชุด) — กล่องท้ายบางไฟล์เตี้ยกว่า 2 pt
      // ถ้าคิดแยกทีละกล่อง ตัวในกล่องนั้นจะเล็กกว่า/ต่ำกว่าตัวอื่น
      const ref = g[0];
      const refStyle = boxStyles.find(s => Math.abs(s.h - ref.h) < 2);
      const groupFont = refStyle?.fontSize ?? Math.min(12, ref.h * 0.62);
      const groupRise = refStyle?.rise ?? (ref.h - groupFont * 0.72) / 2;
      const groupBase = ref.rect[1] - 1;
      g.forEach((c, i) => {
        const fontSize = groupFont;
        const rise = groupRise;
        const slot: BlankSlot = {
          id: `b${p}_${gi}_${i}`, pageIndex: p, rect: c.rect,
          baseline: groupBase + rise, dotBase: groupBase, fontSize,
          style: { fontSize, align: 'center', inset: 0, rise, thousands: false },
          group: g.length > 1 ? { id: gid, index: i, size: g.length, pattern } : undefined,
        };
        const inside = (cellInside.get(c) || []).filter(x => x.advance > 0);
        const glyph = inside[0];
        const line = glyph ? pg.lines.find(l => l.glyphs.includes(glyph)) : undefined;
        cells.push({ slot, existing: glyph && line ? { lineId: line.id, glyphIndex: line.glyphs.indexOf(glyph), char: glyph.uni } : undefined });
        if (!glyph) slots.push(slot);
      });
      if (g.length > 1) boxGroupsOut.push({ id: gid, pageIndex: p, pattern, cells });
    });
    const inBox = (x: number, y: number) => boxCells.some(c => x > c.rect[0] - 1 && x < c.rect[2] + 1 && y > c.rect[1] - 1 && y < c.rect[3] + 1);

    for (const line of pg.lines) {
      if (isVerticalDots(line)) continue;
      const gs = line.glyphs.filter(g => !g.virtual);
      for (let i = 0; i < gs.length;) {
        if (gs[i].uni !== '.') { i++; continue; }
        let j = i;
        while (j + 1 < gs.length && gs[j + 1].uni === '.') j++;
        if (j - i + 1 >= 5) {
          const first = gs[i], last = gs[j];
          const base = first.origin[1];
          const h = Math.max(first.height, 8);
          const x1 = first.bbox[0], x2 = last.bbox[2];
          // แบ่งตามเส้นตั้งที่ตัดผ่านแถวนี้
          const cuts = rules.filter(r => r.x > x1 + 2 && r.x < x2 - 2 && r.y1 <= base + h * 0.5 && r.y2 >= base + h * 0.2).map(r => r.x).sort((a, b) => a - b);
          const edges = [x1, ...cuts, x2];
          for (let k = 0; k + 1 < edges.length; k++) {
            const a = edges[k] + (k ? 1.5 : 0), b = edges[k + 1] - (k + 1 < edges.length - 1 ? 1.5 : 0);
            if (b - a < 8) continue;
            const rect: [number, number, number, number] = [a, base - h * 0.15, b, base + h * 0.85];
            // จุดที่อยู่ในกล่องกรอกตัวเลข → ใช้ช่องของกล่องแทน
            if (inBox((a + b) / 2, base + h * 0.3)) continue;
            // มีข้อความอยู่ในช่องแล้ว (กรอกแล้ว) → ไม่ทำเป็นช่องว่าง
            const inside = inked.filter(g => {
              const cx = (g.bbox[0] + g.bbox[2]) / 2;
              return cx > rect[0] && cx < rect[2] && g.origin[1] > rect[1] - h * 0.3 && g.origin[1] < rect[3] - h * 0.3;
            });
            if (inside.length) {
              // ช่องที่กรอกแล้ว: จำรูปแบบไว้ให้ช่องว่างในคอลัมน์เดียวกัน
              const tx1 = Math.min(...inside.map(g => g.bbox[0])), tx2 = Math.max(...inside.map(g => g.bbox[2]));
              const left = tx1 - a, right = b - tx2;
              const align = Math.abs(left - right) < 3 ? 'center' : right < left ? 'right' : 'left';
              const main = inside.find(g => g.advance > 0) ?? inside[0];
              const text = inside.map(g => g.uni).join('');
              columnStyles.push({
                page: p, a, b,
                style: {
                  fontSize: main.height, align,
                  inset: align === 'right' ? right : align === 'left' ? left : 0,
                  rise: main.origin[1] - base,
                  thousands: /\d,\d{3}/.test(text),
                },
              });
              continue;
            }
            slots.push({ id: `s${p}_${slots.length}`, pageIndex: p, rect, baseline: base + h * 0.12, dotBase: base, fontSize: Math.max(7, Math.min(14, h * 0.68)) });
          }
        }
        i = j + 1;
      }
    }
  });
  // ช่องว่างที่อยู่คอลัมน์เดียวกับช่องที่กรอกแล้ว → ใช้รูปแบบเดียวกัน (แถวที่ใกล้ที่สุด)
  for (const s of slots) {
    // กล่องกรอกตัวเลขใช้รูปแบบของชุดตัวเอง — ไม่ใช้ของคอลัมน์ตาราง (กล่องท้ายแถวบางทีตรงแนวคอลัมน์สตางค์พอดี)
    if (s.group || s.id.startsWith('b')) continue;
    const same = columnStyles.filter(c => c.page === s.pageIndex && Math.abs(c.a - s.rect[0]) < 2.5 && Math.abs(c.b - s.rect[2]) < 2.5);
    if (same.length) s.style = same[0].style;
  }
  // ช่องซ้ำตำแหน่งเดียวกัน (จุดซ้อนกันสองชั้น) เหลือช่องเดียว
  return slots.filter((s, i) => !slots.slice(0, i).some(o => o.pageIndex === s.pageIndex && Math.abs(o.rect[0] - s.rect[0]) < 2 && Math.abs(o.rect[1] - s.rect[1]) < 2));
}

/**
 * เขียนข้อความลงช่องว่าง: วางบนเส้นฐานของจุดไข่ปลา ด้วยฟอนต์ไทยที่ให้มา (เช่น Sarabun)
 * ตัวเลขในช่องแคบ (คอลัมน์จำนวนเงิน) ชิดขวา ข้อความอื่นชิดซ้าย — ย่อขนาดถ้ายาวเกินช่อง
 */
export async function writeTextInSlot(bytes: ArrayBuffer | Uint8Array, slot: BlankSlot, text: string, fontBytes: Uint8Array): Promise<Uint8Array> {
  return writeTextInSlots(bytes, [{ slot, text }], fontBytes);
}

/** เขียนหลายช่องในครั้งเดียว (เช่น เลขประจำตัวทั้งชุด) — ฝังฟอนต์ครั้งเดียว บันทึกครั้งเดียว */
export async function writeTextInSlots(bytes: ArrayBuffer | Uint8Array, items: { slot: BlankSlot; text: string }[], fontBytes: Uint8Array): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes.slice(0), { updateMetadata: false });
  doc.registerFontkit(await getFontkit());
  const font = await doc.embedFont(fontBytes, { subset: true });
  for (const { slot, text: raw } of items) {
    let text = raw;
    if (!text) continue;
    const page = doc.getPage(slot.pageIndex);
    const [x1, , x2] = slot.rect;
    const st = slot.style;
    // จำนวนเงินในคอลัมน์ที่ช่องอื่นใส่จุลภาค: 25000 → 25,000
    if (st?.thousands && /^\d{4,}(\.\d+)?$/.test(text)) {
      const [i, d] = text.split('.');
      text = i.replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (d !== undefined ? `.${d}` : '');
    }
    // ย่อเฉพาะเมื่อยาวเกินความกว้างช่องจริง (ช่องสตางค์กว้างแค่ ~12 pt — เผื่อขอบมากไปจะย่อ "00" จนเล็กกว่าแถวอื่น)
    // เผื่อขอบตามสัดส่วนช่อง (ช่องกว้าง 76 pt เผื่อ 2 pt/ข้าง, ช่องสตางค์ 12 pt เผื่อ ~0.5 pt) — ข้อความยาวจะไม่ชนเส้นคอลัมน์
    const pad = Math.min(2, Math.max(0.25, (x2 - x1) * 0.04));
    const width = x2 - x1 - 2 * pad;
    let size = st?.fontSize ?? slot.fontSize;
    const w0 = font.widthOfTextAtSize(text, size);
    const shrunk = w0 > width;
    if (shrunk) size = Math.max(5, size * (width / w0));
    const w = font.widthOfTextAtSize(text, size);
    let x: number;
    if (shrunk) {
      // ย่อแล้วเต็มช่อง → วางกึ่งกลาง ระยะห่างจากเส้นสองข้างเท่ากัน
      x = (x1 + x2) / 2 - w / 2;
    } else if (st) {
      // วางแบบเดียวกับช่องที่กรอกแล้วในคอลัมน์นี้
      x = st.align === 'right' ? x2 - st.inset - w : st.align === 'center' ? (x1 + x2) / 2 - w / 2 : x1 + st.inset;
    } else {
      const numeric = /^[\d\s,.\-+%]+$/.test(text) && x2 - x1 < 130;
      x = numeric ? x2 - 2 - w : x1 + 2;
    }
    const y = st ? slot.dotBase + st.rise : slot.baseline;
    page.drawText(text, { x, y, size, font });
  }
  return doc.save({ useObjectStreams: false });
}

/**
 * กรอก/แก้/ลบชุดกล่องตัวเลขทั้งชุด: chars[i] = ตัวที่ต้องการในช่องที่ i ('' = ช่องว่าง)
 * - ช่องที่มีตัวอยู่แล้วและต่างจากที่ต้องการ → แก้หรือลบตัวเดิมในที่ (ฟอนต์/ตำแหน่งเดิม ผ่าน applyLineEdit)
 *   ช่องที่อยู่บรรทัดเดียวกันแก้พร้อมกันในครั้งเดียว
 * - ช่องว่าง → เขียนตัวใหม่กึ่งกลางช่อง
 */
export async function fillBoxGroup(
  bytes: ArrayBuffer | Uint8Array, groupId: string, chars: string[], fontBytes: Uint8Array, opts: ApplyLineEditOptions = {},
): Promise<{ bytes: Uint8Array; changed: number; failed: string[] }> {
  let cur = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let ed = await loadEditDocument(cur.slice().buffer);
  let group = detectBoxGroups(ed).find(g => g.id === groupId);
  if (!group) throw new Error('ไม่พบชุดช่องนี้ (เอกสารอาจเปลี่ยนไปแล้ว)');
  const failed: string[] = [];
  let changed = 0;
  // 1) แก้/ลบตัวที่มีอยู่แล้ว — ทีละบรรทัด (ทุกช่องในบรรทัดเดียวกันพร้อมกัน) แล้วโหลดใหม่
  //    เพราะรหัสบรรทัดอ้างตำแหน่งในไฟล์ และบรรทัดที่ลบหมดจะหายไป
  const skip = new Set<number>();
  for (let guard = 0; guard < group.cells.length + 2; guard++) {
    const need = group.cells.findIndex((c, i) => !skip.has(i) && c.existing && (chars[i] ?? '') !== c.existing.char);
    if (need < 0) break;
    const lineId = group.cells[need].existing!.lineId;
    const line = ed.pages[group.pageIndex].lines.find(l => l.id === lineId);
    const members = group.cells.map((c, i) => ({ c, i })).filter(x => !skip.has(x.i) && x.c.existing?.lineId === lineId && (chars[x.i] ?? '') !== x.c.existing.char);
    if (!line) { members.forEach(m => { skip.add(m.i); failed.push(`ช่อง ${m.i + 1}`); }); continue; }
    const repl = new Map(members.map(m => [m.c.existing!.glyphIndex, chars[m.i] ?? '']));
    const text = line.glyphs.map((g, gi) => (repl.has(gi) ? repl.get(gi)! : g.uni)).join('');
    let res: Awaited<ReturnType<typeof applyLineEdit>>;
    try { res = await applyLineEdit(cur.slice().buffer, line.id, text, opts); }
    catch (e: any) { res = { ok: false, plan: { ok: false, error: String(e?.message || e) } }; }
    if (!res.ok || !res.bytes) { members.forEach(m => { skip.add(m.i); failed.push(`ช่อง ${m.i + 1}: ${res.plan.error || ''}`); }); continue; }
    cur = res.bytes;
    changed += members.length;
    ed = await loadEditDocument(cur.slice().buffer);
    group = detectBoxGroups(ed).find(g => g.id === groupId) ?? group;
  }
  // 2) เขียนลงช่องว่าง
  const empties = group.cells.map((c, i) => ({ c, t: chars[i] ?? '' })).filter(x => !x.c.existing && x.t);
  if (empties.length) {
    cur = await writeTextInSlots(cur, empties.map(x => ({ slot: x.c.slot, text: x.t })), fontBytes);
    changed += empties.length;
  }
  return { bytes: cur, changed, failed };
}

// ============================================================================
// 12) เครื่องหมายติ๊กถูก / กากบาท (วาดเป็นเส้น ไม่ใช่ตัวอักษร — แสดงเหมือนกันทุกโปรแกรม)
// ============================================================================

/**
 * วาดเครื่องหมายลงในกรอบ rect (user space) — ถ้าเป็นช่องติ๊ก ส่งกรอบของช่องมา เครื่องหมายจะอยู่กึ่งกลางพอดีช่อง
 */
export async function drawMark(
  bytes: ArrayBuffer | Uint8Array, pageIndex: number, rect: [number, number, number, number], kind: 'check' | 'cross',
): Promise<Uint8Array> {
  const { rgb, LineCapStyle } = await import('pdf-lib');
  const doc = await PDFDocument.load(bytes.slice(0), { updateMetadata: false });
  const page = doc.getPage(pageIndex);
  const [x1, y1, x2, y2] = rect;
  const s = Math.min(x2 - x1, y2 - y1);
  const cx = (x1 + x2) / 2, cy = (y1 + y2) / 2;
  const half = s * 0.34; // ขอบในของเครื่องหมาย (เว้นขอบช่อง)
  const l = cx - half, r = cx + half, b = cy - half, t = cy + half;
  const thickness = Math.max(0.8, s * 0.12);
  const line = (sx: number, sy: number, ex: number, ey: number) =>
    page.drawLine({ start: { x: sx, y: sy }, end: { x: ex, y: ey }, thickness, color: rgb(0, 0, 0), lineCap: LineCapStyle.Round });
  // ห่อเครื่องหมายด้วย Marked Content (/QSMark BMC ... EMC) เพื่อให้ตอน "ลบ" ลบเฉพาะเครื่องหมายจริง ๆ ไม่แตะขอบช่องเดิม
  page.pushOperators(PDFOperator.of('BMC' as any, [PDFName.of('QSMark')]));
  if (kind === 'cross') {
    line(l, b, r, t);
    line(l, t, r, b);
  } else {
    // ✓ : จากซ้ายกลาง ลงมุมล่าง แล้วขึ้นขวาบน
    const mx = l + (r - l) * 0.38;
    line(l, cy, mx, b);
    line(mx, b, r, t);
  }
  page.pushOperators(PDFOperator.of('EMC' as any));
  return doc.save({ useObjectStreams: false });
}

/**
 * ลบเครื่องหมายในกรอบ rect (user space ของหน้า):
 * 1) ถ้ามีเครื่องหมายที่วาดจากแอป (/QSMark BMC ... EMC) ในบริเวณที่คลิก จะลบเฉพาะเครื่องหมายนั้นเท่านั้น — ขอบช่องเดิมไม่ถูกแตะ 100%
 * 2) ถ้าเป็นเครื่องหมายที่มีอยู่เดิมในไฟล์ PDF จะลบเฉพาะเส้น/รูปทรงที่ไม่ใช่กรอบช่องสี่เหลี่ยม (re หรือสี่เหลี่ยมแนวนอน/แนวตั้ง m/l)
 * 3) ตัวอักษรที่อยู่ในกรอบ (เช่น "X" ที่พิมพ์เป็นข้อความ) ผ่าน applyLineEdit
 */
export async function eraseInBox(
  bytes: ArrayBuffer | Uint8Array, pageIndex: number, rect: [number, number, number, number],
): Promise<{ bytes: Uint8Array; shapes: number; chars: number }> {
  let cur = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let ed = await loadEditDocument(cur.slice().buffer);
  const pg = ed.pages[pageIndex];
  const inside = (x: number, y: number) => x >= rect[0] - 0.01 && x <= rect[2] + 0.01 && y >= rect[1] - 0.01 && y <= rect[3] + 0.01;
  const nearRect = (x: number, y: number) => x >= rect[0] - 2.5 && x <= rect[2] + 2.5 && y >= rect[1] - 2.5 && y <= rect[3] + 2.5;
  const PAINT = new Set(['S', 's', 'f', 'F', 'f*', 'B', 'B*', 'b', 'b*', 'n']);
  const PATH = new Set(['m', 'l', 'c', 'v', 'y', 'h', 're', 'W', 'W*']);
  const num = (t: CsToken | undefined) => (t && t.t === 'num' ? t.v : 0);

  /** รอบแรก: หาและลบเฉพาะบล็อก /QSMark BMC ... EMC ที่จุดวาดอยู่ในหรือใกล้กรอบที่คลิก */
  const scanQsMarks = (ops: CsOp[], startCtm: Mat): ContentEdit[] => {
    const edits: ContentEdit[] = [];
    let ctm: Mat = startCtm;
    const stack: Mat[] = [];
    let markStartIdx = -1;
    let markDepth = 0;
    let markPts: [number, number][] = [];
    for (let i = 0; i < ops.length; i++) {
      const o = ops[i];
      const a = o.operands.map(num);
      if (o.op === 'q') stack.push(ctm);
      else if (o.op === 'Q') ctm = stack.pop() ?? ctm;
      else if (o.op === 'cm') ctm = mul([a[0], a[1], a[2], a[3], a[4], a[5]], ctm);
      else if (o.op === 'BMC' || o.op === 'BDC') {
        if (markStartIdx >= 0) markDepth++;
        else if (o.op === 'BMC' && o.operands[0]?.t === 'name' && o.operands[0].v === 'QSMark') {
          markStartIdx = i;
          markDepth = 1;
          markPts = [];
        }
      } else if (o.op === 'EMC') {
        if (markStartIdx >= 0) {
          markDepth--;
          if (markDepth === 0) {
            if (markPts.length && markPts.some(([x, y]) => nearRect(x, y))) {
              edits.push({ start: ops[markStartIdx].start, end: o.end, text: '' });
            }
            markStartIdx = -1;
            markPts = [];
          }
        }
      } else if (markStartIdx >= 0 && PATH.has(o.op)) {
        const add = (x: number, y: number) => markPts.push(apply(ctm, x, y) as [number, number]);
        if (o.op === 're') { add(a[0], a[1]); add(a[0] + a[2], a[1] + a[3]); }
        else for (let k = 0; k + 1 < a.length; k += 2) add(a[k], a[k + 1]);
      }
    }
    return edits;
  };

  let qsMarkCount = 0;
  const pageMarkEdits = scanQsMarks(pg.ops, [1, 0, 0, 1, 0, 0]);
  if (pageMarkEdits.length) { await writePageContent(ed, pageIndex, pageMarkEdits); qsMarkCount += pageMarkEdits.length; }
  for (const form of pg.forms) {
    if (form.uses > 1) continue;
    const fe = scanQsMarks(form.ops, form.ctm);
    if (fe.length) { writeFormContent(ed, form, fe); qsMarkCount += fe.length; }
  }
  if (qsMarkCount > 0) {
    cur = await ed.doc.save({ useObjectStreams: false });
    return { bytes: cur, shapes: qsMarkCount, chars: 0 };
  }

  /** ตรวจว่าเป็นกรอบสี่เหลี่ยม/พื้นช่องติ๊ก (re หรือเส้น m/l แนวนอน-แนวตั้งปิดเป็นกล่อง) — ห้ามลบเด็ดขาด */
  const isBoxOrBorderPath = (pathOps: CsOp[], pts: [number, number][], segs: { x1: number; y1: number; x2: number; y2: number }[]): boolean => {
    if (pathOps.some(p => p.op === 're')) return true;
    if (pathOps.some(p => p.op === 'c' || p.op === 'v' || p.op === 'y')) return false;
    if (!segs.length) return false;
    const allAxisAligned = segs.every(s => Math.abs(s.x1 - s.x2) <= 0.6 || Math.abs(s.y1 - s.y2) <= 0.6);
    if (!allAxisAligned) return false;
    // ปิดเป็นสี่เหลี่ยม (เช่น 73 175 m 83 175 l 83 185 l 73 185 l 73 175 l f/S)
    const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
    const w = Math.max(...xs) - Math.min(...xs);
    const h = Math.max(...ys) - Math.min(...ys);
    if (w >= 4 && h >= 4) return true;
    // เส้นเดี่ยวแนวนอนหรือแนวตั้งที่อยู่บนขอบกรอบช่อง
    if (segs.length === 1) {
      const s = segs[0];
      const onVertEdge = Math.abs(s.x1 - s.x2) <= 0.6 && (Math.abs(s.x1 - rect[0]) <= 1.2 || Math.abs(s.x1 - rect[2]) <= 1.2);
      const onHorizEdge = Math.abs(s.y1 - s.y2) <= 0.6 && (Math.abs(s.y1 - rect[1]) <= 1.2 || Math.abs(s.y1 - rect[3]) <= 1.2);
      if (onVertEdge || onHorizEdge) return true;
    }
    return false;
  };

  /** รอบสอง (สำหรับเครื่องหมายเดิมที่มีอยู่ในไฟล์ PDF): หา path ที่อยู่ในกรอบทั้งหมดและไม่ใช่กรอบสี่เหลี่ยมของช่อง */
  const scan = (ops: CsOp[], startCtm: Mat): ContentEdit[] => {
    const edits: ContentEdit[] = [];
    let ctm: Mat = startCtm;
    const stack: Mat[] = [];
    let start = -1;
    let pts: [number, number][] = [];
    let pathOps: CsOp[] = [];
    let segs: { x1: number; y1: number; x2: number; y2: number }[] = [];
    let curPt: [number, number] | null = null;
    let firstPt: [number, number] | null = null;
    for (let i = 0; i < ops.length; i++) {
      const o = ops[i];
      const a = o.operands.map(num);
      if (o.op === 'q') stack.push(ctm);
      else if (o.op === 'Q') ctm = stack.pop() ?? ctm;
      else if (o.op === 'cm') ctm = mul([a[0], a[1], a[2], a[3], a[4], a[5]], ctm);
      else if (PATH.has(o.op)) {
        if (start < 0) { start = i; pts = []; pathOps = []; segs = []; curPt = null; firstPt = null; }
        pathOps.push(o);
        const add = (x: number, y: number) => {
          const p = apply(ctm, x, y) as [number, number];
          pts.push(p);
          return p;
        };
        if (o.op === 're') { add(a[0], a[1]); add(a[0] + a[2], a[1] + a[3]); add(a[0] + a[2], a[1]); add(a[0], a[1] + a[3]); }
        else if (o.op === 'm') { curPt = add(a[0], a[1]); firstPt = curPt; }
        else if (o.op === 'l') {
          const p = add(a[0], a[1]);
          if (curPt) segs.push({ x1: curPt[0], y1: curPt[1], x2: p[0], y2: p[1] });
          curPt = p;
        } else if (o.op === 'h') {
          if (curPt && firstPt) segs.push({ x1: curPt[0], y1: curPt[1], x2: firstPt[0], y2: firstPt[1] });
          curPt = firstPt;
        } else for (let k = 0; k + 1 < a.length; k += 2) curPt = add(a[k], a[k + 1]);
      } else if (PAINT.has(o.op)) {
        if (start >= 0 && pts.length && o.op !== 'n' && !isBoxOrBorderPath(pathOps, pts, segs) && pts.every(([x, y]) => inside(x, y))) {
          edits.push({ start: ops[start].start, end: o.end, text: '' });
        }
        start = -1; pts = []; pathOps = []; segs = []; curPt = null; firstPt = null;
      }
    }
    return edits;
  };

  let shapes = 0;
  const pageEdits = scan(pg.ops, [1, 0, 0, 1, 0, 0]);
  if (pageEdits.length) { await writePageContent(ed, pageIndex, pageEdits); shapes += pageEdits.length; }
  for (const form of pg.forms) {
    if (form.uses > 1) continue; // ชั้นที่ใช้ร่วมหลายที่ ไม่แตะ
    const fe = scan(form.ops, form.ctm);
    if (fe.length) { writeFormContent(ed, form, fe); shapes += fe.length; }
  }
  if (shapes) {
    cur = await ed.doc.save({ useObjectStreams: false });
    ed = await loadEditDocument(cur.slice().buffer);
  }

  // ตัวอักษรในกรอบ — ลบทีละบรรทัด (โหลดใหม่ทุกครั้งเพราะรหัสบรรทัดอ้างตำแหน่ง)
  let chars = 0;
  for (let guard = 0; guard < 20; guard++) {
    // เส้นจุด (จุดไข่ปลา/เส้นประแบ่งช่องที่เป็นตัวอักษร ".") เป็นส่วนของแบบฟอร์ม ไม่ใช่เครื่องหมาย — ไม่ลบ
    const lines = ed.pages[pageIndex].lines.filter(l => !/^[.\s]+$/.test(l.text));
    const hit = lines.find(l => l.editable && l.glyphs.some(g => !g.virtual && g.uni.trim() && inside((g.bbox[0] + g.bbox[2]) / 2, g.origin[1] + g.height * 0.3)));
    if (!hit) break;
    const keep = hit.glyphs.map(g => (!g.virtual && g.uni.trim() && inside((g.bbox[0] + g.bbox[2]) / 2, g.origin[1] + g.height * 0.3) ? '' : g.uni));
    const removed = hit.glyphs.length - keep.filter((t, i) => t === hit.glyphs[i].uni).length;
    let res: Awaited<ReturnType<typeof applyLineEdit>>;
    try { res = await applyLineEdit(cur.slice().buffer, hit.id, keep.join('')); } catch { break; }
    if (!res.ok || !res.bytes) break;
    cur = res.bytes;
    chars += removed;
    ed = await loadEditDocument(cur.slice().buffer);
  }
  return { bytes: cur, shapes, chars };
}
