/**
 * ฟอนต์สำหรับตัวแปลงเอกสาร Office → PDF (Word / PowerPoint)
 * - ฟอนต์จริงจากเครื่องผู้ใช้ (Local Font Access) หรือฟอนต์ที่ฝังมาในไฟล์ → ขนาด/ระยะบรรทัดตามค่าของฟอนต์นั้นเอง
 * - ไม่มีฟอนต์จริง → ใช้ Sarabun ปรับขนาดตามขนาดที่มองเห็นของฟอนต์ต้นฉบับ
 */
import type { PDFDocument, PDFFont } from 'pdf-lib';

/** โหลดไฟล์ฟอนต์ตามชื่อครอบครัว — bytes อาจเป็นไฟล์รวม (.ttc) ให้ระบุ postscriptName ของแบบที่ต้องการ */
export type LoadFontFn = (family: string, bold: boolean, italic: boolean) => Promise<{ bytes: Uint8Array; postscriptName?: string } | null>;

/** ฟอนต์ที่ฝังแล้ว + ค่าวัด (เท่าของขนาด pt) */
export interface FontFace { pf: PDFFont; cmap: Set<number>; asc: number; dsc: number; lineF: number }
export type FaceKey = 'r' | 'b' | 'i' | 'bi';
export const faceKey = (bold: boolean, italic: boolean): FaceKey => (bold && italic ? 'bi' : bold ? 'b' : italic ? 'i' : 'r');

/** ขนาดที่ "มองเห็น" เมื่อแทนด้วย Sarabun */
export function visualScale(name: string | undefined): number {
  const n = (name ?? '').toLowerCase();
  if (/angsana|cordia|browallia|th ?sarabun|eucrosia|jasmine|lily|iris|freesia|kodchiang|dillenia|th ?niramit|th ?k2d|th ?chakra|th ?baijam|th ?charm|th ?fah|th ?krub|th ?mali|th ?srisakdi|th ?kodchasal/.test(n)) return 0.7;
  if (/calibri/.test(n)) return 0.9;
  if (/cambria|times|garamond|georgia/.test(n)) return 0.88;
  if (/tahoma|verdana|leelawadee/.test(n)) return 0.95;
  return 0.93;
}
/** ความสูงบรรทัดเดี่ยว (เท่าของขนาด pt) ตามฟอนต์ */
export function lineFactor(name: string | undefined): number {
  const n = (name ?? '').toLowerCase();
  if (/th ?sarabun|th ?niramit|th ?k2d|th ?chakra|th ?baijam|th ?charm|th ?fah|th ?krub|th ?mali|th ?srisakdi|th ?kodchasal/.test(n)) return 1.27;
  if (/angsana|cordia|browallia|eucrosia|jasmine|lily|iris|freesia|kodchiang|dillenia/.test(n)) return 1.15;
  if (/calibri/.test(n)) return 1.22;
  if (/cambria/.test(n)) return 1.17;
  if (/times|arial|helvetica|garamond/.test(n)) return 1.15;
  if (/tahoma|verdana|leelawadee/.test(n)) return 1.21;
  if (/sarabun/.test(n)) return 1.3;
  return 1.2;
}

/** ตัดคำ (ไทย) เป็นชิ้นเล็กสำหรับขึ้นบรรทัด */
export function splitWords(s: string): string[] {
  try { return [...new (Intl as any).Segmenter('th', { granularity: 'word' }).segment(s)].map((x: any) => x.segment); }
  catch { return s.split(/(\s+)/).filter(Boolean); }
}

/** ดึงฟอนต์เดียวออกจากไฟล์รวม TrueType Collection (.ttc) เป็น sfnt ธรรมดา (pdf-lib ฝัง .ttc ตรง ๆ ไม่ได้) */
export function sfntFromCollection(bytes: Uint8Array, index: number): Uint8Array {
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (dv.getUint32(0) !== 0x74746366 /* 'ttcf' */) return bytes;
  const n = dv.getUint32(8);
  const off = dv.getUint32(12 + Math.min(index, n - 1) * 4);
  const numTables = dv.getUint16(off + 4);
  const recs: { tag: number; sum: number; o: number; len: number }[] = [];
  for (let i = 0; i < numTables; i++) {
    const r = off + 12 + i * 16;
    recs.push({ tag: dv.getUint32(r), sum: dv.getUint32(r + 4), o: dv.getUint32(r + 8), len: dv.getUint32(r + 12) });
  }
  const head = 12 + numTables * 16;
  const total = head + recs.reduce((a, t) => a + ((t.len + 3) & ~3), 0);
  const out = new Uint8Array(total);
  const ov = new DataView(out.buffer);
  out.set(bytes.subarray(off, off + 12), 0); // sfnt version + numTables + searchRange…
  let p = head;
  recs.forEach((t, i) => {
    const r = 12 + i * 16;
    ov.setUint32(r, t.tag); ov.setUint32(r + 4, t.sum); ov.setUint32(r + 8, p); ov.setUint32(r + 12, t.len);
    out.set(bytes.subarray(t.o, t.o + t.len), p);
    p += (t.len + 3) & ~3;
  });
  return out;
}

/**
 * ฟอนต์ที่ฝังมาใน PowerPoint (.fntdata) เป็นแบบ Embedded OpenType (EOT) — ตัดส่วนหัวออกให้เหลือ TrueType
 * (รองรับแบบไม่บีบอัด และแบบ XOR 0x50; แบบบีบอัด MTX คืน null)
 */
export function eotToSfnt(bytes: Uint8Array): Uint8Array | null {
  if (bytes.length < 82) return null;
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const tag = dv.getUint32(0);
  if (tag === 0x00010000 || tag === 0x4f54544f || tag === 0x74727565) return bytes; // เป็น sfnt อยู่แล้ว
  const eotSize = dv.getUint32(0, true), dataSize = dv.getUint32(4, true), flags = dv.getUint32(12, true);
  if (dv.getUint16(34, true) !== 0x504c /* 'LP' */ || eotSize > bytes.length || dataSize > eotSize) return null;
  if (flags & 0x4) return null; // MTX compressed
  const out = bytes.slice(eotSize - dataSize, eotSize);
  if (flags & 0x10000000) for (let i = 0; i < out.length; i++) out[i] ^= 0x50;
  return out;
}

/**
 * ทดสอบว่าตัดฟอนต์เฉพาะตัวที่ใช้ (subset) ได้ถูกต้อง — บางฟอนต์ (เช่น Leelawadee UI) ตัดแล้วเส้นตัวอักษรเสีย
 * วิธี: ตัดตัวอย่างไม่กี่ตัว อ่านกลับ แล้วเทียบเส้นและความกว้างกับต้นฉบับ
 */
async function subsetWorks(prog: any): Promise<boolean> {
  try {
    const run = prog.layout('Hxgก1');
    const sub = prog.createSubset();
    const ids: number[] = run.glyphs.map((g: any) => sub.includeGlyph(g));
    const parts: Uint8Array[] = [];
    await new Promise<void>((resolve, reject) => {
      sub.encodeStream().on('data', (b: Uint8Array) => parts.push(b)).on('end', () => resolve()).on('error', reject);
    });
    const total = parts.reduce((a, b) => a + b.length, 0);
    const bytes = new Uint8Array(total);
    let o = 0; for (const b of parts) { bytes.set(b, o); o += b.length; }
    const m: any = await import('@pdf-lib/fontkit');
    const back = (m.default || m).create(bytes);
    return run.glyphs.every((g: any, i: number) => {
      const h = back.getGlyph(ids[i]);
      return h.path.commands.length === g.path.commands.length && Math.abs(h.advanceWidth - g.advanceWidth) < 1;
    });
  } catch { return false; }
}

/** ชุดฟอนต์จริงของเอกสาร: ครอบครัว → แบบปกติ/หนา/เอียง/หนาเอียง */
export class FontBook {
  readonly faces = new Map<string, Partial<Record<FaceKey, FontFace>>>();
  /** ฟอนต์ที่วาดจริง — ฟอนต์ที่โหลดแต่ไม่ได้ใช้จะไม่ถูกฝังลงไฟล์ */
  readonly used = new Set<PDFFont>();
  /** อักขระที่วาดได้ (ฟอนต์สำรอง + ฟอนต์จริงทั้งหมด) */
  readonly supported: Set<number>;
  private fk: any = null;
  private readonly doc: PDFDocument;
  readonly fallback: PDFFont;
  constructor(doc: PDFDocument, fallback: PDFFont) {
    this.doc = doc; this.fallback = fallback;
    this.supported = new Set<number>(fallback.getCharacterSet());
  }
  private async fontkit() {
    if (!this.fk) { const m: any = await import('@pdf-lib/fontkit'); this.fk = m.default || m; }
    return this.fk;
  }
  /** ฝังไฟล์ฟอนต์ (ttf/otf/ttc) เป็นแบบ key ของครอบครัว family — คืน false ถ้าใช้ไม่ได้ */
  async addBytes(family: string, key: FaceKey, bytes: Uint8Array, postscriptName?: string): Promise<boolean> {
    try {
      const fk = await this.fontkit();
      const probe = fk.create(bytes);
      if (probe.fonts) {
        const idx = Math.max(0, probe.fonts.findIndex((f: any) => !postscriptName || f.postscriptName === postscriptName));
        bytes = sfntFromCollection(bytes, idx);
      }
      const prog = fk.create(bytes);
      const upm = prog.unitsPerEm || 1000;
      const os2 = prog['OS/2'];
      const winA = os2?.winAscent || prog.ascent || upm * 0.9;
      const winD = os2?.winDescent || Math.abs(prog.descent || upm * 0.25);
      const pf = await this.doc.embedFont(bytes, { subset: (prog.numGlyphs ?? 0) < 3000 && await subsetWorks(prog) });
      const face: FontFace = { pf, cmap: new Set<number>(prog.characterSet ?? []), asc: winA / upm, dsc: winD / upm, lineF: (winA + winD) / upm };
      const k = family.toLowerCase();
      const set = this.faces.get(k) ?? {};
      set[key] = face;
      this.faces.set(k, set);
      for (const c of face.cmap) this.supported.add(c);
      return true;
    } catch { return false; }
  }
  /** โหลดทั้ง 4 แบบของครอบครัวจากเครื่อง (ข้ามแบบที่มีอยู่แล้ว) */
  async addFamily(family: string, loadFont: LoadFontFn) {
    const have = this.faces.get(family.toLowerCase()) ?? {};
    for (const [key, b, i] of [['r', false, false], ['b', true, false], ['i', false, true], ['bi', true, true]] as const) {
      if (have[key]) continue;
      let got: { bytes: Uint8Array; postscriptName?: string } | null = null;
      try { got = await loadFont(family, b, i); } catch { got = null; }
      if (got) await this.addBytes(family, key, got.bytes, got.postscriptName);
    }
  }
  /** หาฟอนต์จริง — แบบหนา/เอียงไม่มีไฟล์ ใช้แบบที่ใกล้ที่สุดแล้วจำลอง */
  pick(family: string, bold: boolean, italic: boolean): { fe: FontFace; fakeBold: boolean; fakeItalic: boolean } | null {
    const set = this.faces.get(family.toLowerCase());
    if (!set) return null;
    const want = faceKey(bold, italic);
    if (set[want]) return { fe: set[want]!, fakeBold: false, fakeItalic: false };
    if (bold && italic && set.b) return { fe: set.b, fakeBold: false, fakeItalic: true };
    if (bold && italic && set.i) return { fe: set.i, fakeBold: true, fakeItalic: false };
    if (set.r) return { fe: set.r, fakeBold: bold, fakeItalic: italic };
    const any = set.b ?? set.i ?? set.bi;
    return any ? { fe: any, fakeBold: false, fakeItalic: false } : null;
  }
  /** ก่อน save: ทิ้งฟอนต์ที่ไม่ได้ใช้ (pdf-lib ฝังทุกฟอนต์ที่ embedFont ไว้) */
  prune() {
    const docFonts = (this.doc as unknown as { fonts?: PDFFont[] }).fonts;
    if (!Array.isArray(docFonts)) return;
    const keep = docFonts.filter(f => f === this.fallback || this.used.has(f));
    docFonts.length = 0; docFonts.push(...keep);
  }
}
