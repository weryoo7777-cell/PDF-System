/**
 * เบลอข้อมูลส่วนบุคคลในเนื้อหา PDF (ใช้กับเครื่องมือ "ลบข้อมูลเมตา (PDPA)")
 *
 * ทำ 2 ชั้นเพื่อให้ปลอดภัยจริง ไม่ใช่แค่ทับภาพ:
 * 1. ลบตัวอักษรจริงในบริเวณนั้นออกจาก content stream (คัดลอก/ค้นหา/ดึงข้อความไม่ได้อีก)
 *    — ลบเฉพาะตัวอักษร เส้นกรอบ/กล่องของแบบฟอร์มคงเดิม
 * 2. วางภาพเบลอของบริเวณเดิม (วาดจากไฟล์ต้นฉบับแล้วย่อ-ขยายให้เบลอ) ทับตำแหน่งเดิม
 *
 * สิ่งที่หา: ชุดกล่องกรอกตัวเลขที่มีตัวเลขอยู่ (เลขประจำตัวผู้เสียภาษี 13/10 หลัก ฯลฯ)
 * และในบรรทัดข้อความ: เลข 13 หลัก (บัตรประชาชน/ผู้เสียภาษี) และเบอร์โทรศัพท์
 */
import { PDFDocument } from 'pdf-lib';
import { loadEditDocument, applyLineEdit, detectBoxGroups, type EditDocument, type TextLine } from './pdfTextEditEngine';

type Rect = [number, number, number, number];

export interface SensitiveRegion {
  pageIndex: number;
  /** [x1, y1, x2, y2] ใน user space ของหน้า */
  rect: Rect;
  kind: 'id-boxes' | 'id-number' | 'phone';
}

/** เลข 13 หลัก (มีขีด/ช่องว่างคั่นได้) และเบอร์โทรไทย (0X-XXX-XXXX, 0XX-XXX-XXXX) */
const PATTERNS: { kind: SensitiveRegion['kind']; re: RegExp }[] = [
  { kind: 'id-number', re: /(?<!\d)\d(?:[\s-]?\d){12}(?!\d)/g },
  { kind: 'phone', re: /(?<!\d)0\d{1,2}[\s-]?\d{3}[\s-]?\d{4}(?!\d)/g },
];

const PAD = 1.5;
const union = (rs: Rect[]): Rect => [
  Math.min(...rs.map(r => r[0])), Math.min(...rs.map(r => r[1])),
  Math.max(...rs.map(r => r[2])), Math.max(...rs.map(r => r[3])),
];
const pad = (r: Rect, p = PAD): Rect => [r[0] - p, r[1] - p, r[2] + p, r[3] + p];
const glyphInside = (g: TextLine['glyphs'][number], r: Rect) => {
  const x = (g.bbox[0] + g.bbox[2]) / 2, y = g.origin[1] + g.height * 0.3;
  return x >= r[0] && x <= r[2] && y >= r[1] && y <= r[3];
};

/** หาบริเวณข้อมูลส่วนบุคคลทุกหน้า */
export function findSensitiveRegions(ed: EditDocument): SensitiveRegion[] {
  const out: SensitiveRegion[] = [];
  let groups: ReturnType<typeof detectBoxGroups> = [];
  try { groups = detectBoxGroups(ed); } catch { groups = []; }
  for (const g of groups) {
    if (!g.cells.some(c => c.existing)) continue; // ชุดที่ยังว่าง ไม่มีอะไรให้เบลอ
    out.push({ pageIndex: g.pageIndex, rect: pad(union(g.cells.map(c => c.slot.rect))), kind: 'id-boxes' });
  }
  for (const pg of ed.pages) for (const line of pg.lines) {
    const starts: number[] = []; let pos = 0;
    for (const g of line.glyphs) { starts.push(pos); pos += g.uni.length; }
    for (const { kind, re } of PATTERNS) {
      re.lastIndex = 0;
      for (const m of line.text.matchAll(re)) {
        const a = m.index ?? 0, b = a + m[0].length;
        const gs = line.glyphs.filter((g, gi) => !g.virtual && starts[gi] < b && starts[gi] + Math.max(1, g.uni.length) > a);
        if (!gs.length) continue;
        const r = pad(union(gs.map(g => g.bbox as Rect)));
        // อยู่ในชุดกล่องที่เจอแล้ว → ไม่ซ้ำ
        if (out.some(o => o.pageIndex === pg.pageIndex && o.rect[0] <= r[0] && o.rect[1] <= r[1] && o.rect[2] >= r[2] && o.rect[3] >= r[3])) continue;
        out.push({ pageIndex: pg.pageIndex, rect: r, kind });
      }
    }
  }
  return out;
}

/** ลบเฉพาะตัวอักษรที่อยู่ในกรอบ (ไม่แตะเส้น/กล่อง) — ทีละบรรทัด โหลดใหม่ทุกครั้งเพราะรหัสบรรทัดอ้างตำแหน่งในไฟล์ */
async function removeCharsInRects(bytes: Uint8Array, pageIndex: number, rects: Rect[]): Promise<{ bytes: Uint8Array; chars: number; failed: number }> {
  let cur = bytes;
  let ed = await loadEditDocument(cur.slice().buffer);
  let chars = 0, failed = 0;
  const skip = new Set<string>();
  const inAny = (g: TextLine['glyphs'][number]) => !g.virtual && !!g.uni.trim() && rects.some(r => glyphInside(g, r));
  for (let guard = 0; guard < 200; guard++) {
    // เส้นจุด (จุดไข่ปลา/เส้นประแบ่งช่องที่เป็นตัว ".") เป็นส่วนของแบบฟอร์ม — ไม่ลบ
    const hit = ed.pages[pageIndex].lines.find(l => !skip.has(l.id) && !/^[.\s]+$/.test(l.text) && l.glyphs.some(inAny));
    if (!hit) break;
    const removed = hit.glyphs.filter(inAny).length;
    const keep = hit.glyphs.map(g => (inAny(g) ? '' : g.uni)).join('');
    let res: Awaited<ReturnType<typeof applyLineEdit>> | null = null;
    try { res = hit.editable ? await applyLineEdit(cur.slice().buffer, hit.id, keep) : null; } catch { res = null; }
    if (!res?.ok || !res.bytes) { skip.add(hit.id); failed += removed; continue; }
    cur = res.bytes;
    chars += removed;
    ed = await loadEditDocument(cur.slice().buffer);
  }
  return { bytes: cur, chars, failed };
}

export interface BlurResult {
  bytes: Uint8Array;
  regions: SensitiveRegion[];
  /** ตัวอักษรจริงที่ลบออกจากไฟล์ */
  removedChars: number;
  /** ตัวอักษรที่ลบไม่ได้ (เช่น ฟอนต์แก้ไม่ได้) — ยังมีภาพเบลอทับ แต่ข้อความเดิมยังคัดลอกได้ */
  unremovedChars: number;
}

/**
 * เบลอข้อมูลส่วนบุคคลในไฟล์ — คืนไฟล์เดิมถ้าไม่พบอะไร
 * @param pdfjs ไลบรารี pdf.js (ใช้วาดหน้าต้นฉบับเพื่อทำภาพเบลอ)
 * @param createCanvas สร้าง canvas (ค่าเริ่มต้นใช้ของเบราว์เซอร์)
 */
export async function blurSensitiveData(
  input: Uint8Array,
  pdfjs: any,
  createCanvas: (w: number, h: number) => any = (w, h) => Object.assign(document.createElement('canvas'), { width: w, height: h }),
): Promise<BlurResult> {
  const ed = await loadEditDocument(input.slice().buffer);
  const regions = findSensitiveRegions(ed);
  if (!regions.length) return { bytes: input, regions, removedChars: 0, unremovedChars: 0 };

  // 1) ภาพเบลอของแต่ละบริเวณ จากไฟล์ต้นฉบับ (ก่อนลบตัวอักษร)
  const SCALE = 3;
  const pngs: { region: SensitiveRegion; png: Uint8Array }[] = [];
  const src = await pdfjs.getDocument({ data: input.slice() }).promise;
  try {
    for (const pageIndex of [...new Set(regions.map(r => r.pageIndex))]) {
      const page = await src.getPage(pageIndex + 1);
      // rotation 0: ภาพอยู่ในแนวเดียวกับ user space ของหน้า (วางกลับด้วย pdf-lib ได้ตรง)
      const vp = page.getViewport({ scale: SCALE, rotation: 0 });
      const canvas = createCanvas(Math.ceil(vp.width), Math.ceil(vp.height));
      await page.render({ canvasContext: canvas.getContext('2d'), viewport: vp, canvas } as any).promise;
      for (const region of regions.filter(r => r.pageIndex === pageIndex)) {
        const [x1, y1, x2, y2] = toViewportRect(vp, region.rect);
        const sx = Math.max(0, Math.floor(Math.min(x1, x2))), sy = Math.max(0, Math.floor(Math.min(y1, y2)));
        const sw = Math.max(1, Math.min(canvas.width - sx, Math.ceil(Math.abs(x2 - x1))));
        const sh = Math.max(1, Math.min(canvas.height - sy, Math.ceil(Math.abs(y2 - y1))));
        // ย่อลงมาก ๆ แล้วขยายกลับ (ทำ 2 รอบ) = เบลอหนาจนอ่านตัวเลขไม่ออก — ไม่พึ่ง ctx.filter ที่บางเบราว์เซอร์ไม่รองรับ
        const factor = 10;
        const small = createCanvas(Math.max(1, Math.round(sw / factor)), Math.max(1, Math.round(sh / factor)));
        const sctx = small.getContext('2d');
        sctx.imageSmoothingEnabled = true;
        sctx.drawImage(canvas, sx, sy, sw, sh, 0, 0, small.width, small.height);
        const tiny = createCanvas(Math.max(1, Math.round(small.width / 2)), Math.max(1, Math.round(small.height / 2)));
        const tctx = tiny.getContext('2d');
        tctx.imageSmoothingEnabled = true;
        tctx.drawImage(small, 0, 0, tiny.width, tiny.height);
        const out = createCanvas(sw, sh);
        const octx = out.getContext('2d');
        octx.imageSmoothingEnabled = true;
        (octx as any).imageSmoothingQuality = 'high';
        octx.drawImage(tiny, 0, 0, sw, sh);
        const png = await canvasToPng(out);
        pngs.push({ region, png });
      }
    }
  } finally {
    src.destroy?.();
  }

  // 2) ลบตัวอักษรจริงในบริเวณเหล่านั้น
  let cur = input;
  let removedChars = 0, unremovedChars = 0;
  for (const pageIndex of [...new Set(regions.map(r => r.pageIndex))]) {
    const res = await removeCharsInRects(cur, pageIndex, regions.filter(r => r.pageIndex === pageIndex).map(r => r.rect));
    cur = res.bytes;
    removedChars += res.chars;
    unremovedChars += res.failed;
  }

  // 3) วางภาพเบลอทับตำแหน่งเดิม
  const doc = await PDFDocument.load(cur, { updateMetadata: false });
  for (const { region, png } of pngs) {
    const img = await doc.embedPng(png);
    const [x1, y1, x2, y2] = region.rect;
    doc.getPage(region.pageIndex).drawImage(img, { x: x1, y: y1, width: x2 - x1, height: y2 - y1 });
  }
  return { bytes: await doc.save({ useObjectStreams: false }), regions, removedChars, unremovedChars };
}

/** กรอบใน user space → พิกัดบน canvas (ใช้ transform ของ viewport — ใช้ได้ทุกเวอร์ชันของ pdf.js) */
function toViewportRect(vp: any, r: Rect): Rect {
  const [a, b, c, d, e, f] = vp.transform as number[];
  const pt = (x: number, y: number) => [a * x + c * y + e, b * x + d * y + f];
  const [px1, py1] = pt(r[0], r[1]);
  const [px2, py2] = pt(r[2], r[3]);
  return [px1, py1, px2, py2];
}

async function canvasToPng(canvas: any): Promise<Uint8Array> {
  if (typeof canvas.toBlob === 'function') {
    const blob: Blob = await new Promise((resolve, reject) => canvas.toBlob((b: Blob | null) => (b ? resolve(b) : reject(new Error('toBlob failed'))), 'image/png'));
    return new Uint8Array(await blob.arrayBuffer());
  }
  return new Uint8Array(canvas.toBuffer('image/png')); // node (@napi-rs/canvas) สำหรับทดสอบ
}
