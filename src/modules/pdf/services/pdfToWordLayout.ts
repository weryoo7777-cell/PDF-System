/**
 * PDF → Word (.docx) แบบ "คงรูปแบบเดิม + แก้ไขข้อความได้จริง"
 *
 * 3 ชั้นของการสกัดข้อความเพื่อรับประกันว่า "ทุก PDF แก้ไขข้อความใน Word ได้จริง":
 * 1) ชั้นที่ 1 (Content Stream Strip): แยกข้อความด้วย pdfTextEditEngine และลบออกจากสตรีม PDF ตรงๆ
 *    → เส้นตาราง กรอบ สีพื้น โลโก้ คงเดิม 100% (ปลดล็อกฟอนต์ไทย CID/Subset ที่เดิมถูกข้าม)
 * 2) ชั้นที่ 2 (pdf.js Text-Layer Fallback): หากมีข้อความที่ชั้นที่ 1 ถอดไม่ได้ (เช่น shared Form XObject
 *    หรือฟอนต์พิเศษ) สกัดจาก pdf.js textContent แล้วเกลี่ยสีพื้นหลังใต้กล่องข้อความนั้นบนภาพพื้นหลัง
 * 3) ชั้นที่ 3 (Auto OCR สำหรับหน้าสแกน): หากหน้านั้นเป็นภาพสแกนล้วน (ไม่มี Text Layer)
 *    รัน OCR อัตโนมัติ (tha+eng) พร้อมเกลี่ยสีพื้นหลังใต้ข้อความแล้ววางเป็นกล่องข้อความที่แก้ไขได้
 *
 * รูปแบบไฟล์ Word (.docx):
 * - ใช้ DrawingML TextBox มาตรฐาน (<mc:AlternateContent> → <wps:wsp><wps:txbx> + VML <v:textbox> fallback)
 *   วางอยู่ด้านหน้าภาพพื้นหลังอย่างชัดเจน (behindDoc="0", relativeHeight สูงกว่า bg ที่ behindDoc="1")
 * - เปิด <a:spAutoFit/> และ lineRule="atLeast" ทำให้คลิกแก้พิมพ์เพิ่มภาษาไทยได้ทันที สระ/วรรณยุกต์ไม่โดนตัด
 */
import JSZip from 'jszip';
import {
  loadEditDocument, planLineEdit, writePageContent, writeFormContent,
  type ContentEdit, type GlyphRef,
} from './pdfTextEditEngine';
import { splitRuns, glyphBold, inkInBox, invisibleByAlpha, type PageRaster } from './pdfTranslateLayout';

/** เรนเดอร์หน้า PDF เป็นภาพ (เบราว์เซอร์ใช้ canvas / ทดสอบใช้ node-canvas) */
export type Rasterize = (pdf: Uint8Array, pageIndex: number, scale: number) => Promise<{ raster: PageRaster; png: Uint8Array } | null>;

export interface FallbackTextRun {
  x: number;
  top: number;
  w: number;
  h: number;
  text: string;
  font?: string;
  size: number;
  bold?: boolean;
  italic?: boolean;
  color?: string;
  /** สัดส่วนขยาย/บีบความกว้างตัวอักษรใน Word (เปอร์เซ็นต์ เช่น 88–100) เพื่อให้ความกว้างบรรทัดตรงต้นฉบับ */
  scaleX?: number;
  /** กล่องพิกัดหมึกจริงแบบแน่น (เช่น ระดับคำ) สำหรับเกลี่ยลบเฉพาะจุดบนภาพพื้นหลังโดยไม่กินเส้นหรือบรรทัดข้างเคียง */
  maskBoxes?: MaskBox[];
}

export interface MaskBox {
  x: number;
  top: number;
  w: number;
  h: number;
}

export interface FallbackExtractContext {
  pageIndex: number;
  pageW: number;
  pageH: number;
  /** true เมื่อหน้านี้เป็น PDF สแกนที่มีเลเยอร์ OCR ซ่อนอยู่ (renderMode === 3) */
  isInvisibleOcrPage: boolean;
  /** ภาพเรนเดอร์ของหน้าต้นฉบับ (สำหรับวัดพิกัดหมึกจริงและแยกคอลัมน์จากช่องว่างสีขาว) */
  raster: PageRaster | null;
  mbX: number;
  mbY: number;
}

export interface PdfToWordOptions {
  rasterize: Rasterize;
  /** สกัดข้อความจาก pdf.js textContent สำหรับบรรทัดที่ชั้น content stream ถอดไม่ได้ หรือเลเยอร์ OCR ที่ฝังมากับไฟล์สแกน */
  extractFallbackText?: (ctx: FallbackExtractContext) => Promise<FallbackTextRun[]>;
  /** สกัดข้อความด้วย OCR (tha+eng) อัตโนมัติสำหรับหน้าภาพสแกนที่ไม่มี Text Layer */
  ocrPage?: (pageIndex: number, pageW: number, pageH: number) => Promise<FallbackTextRun[]>;
  /** เกลี่ย/ปิดข้อความเก่าเฉพาะจุดบนภาพพื้นหลัง PNG ด้วยสีพื้นรอบกล่อง สำหรับข้อความที่มาจาก Fallback/OCR */
  maskBoxesOnPng?: (png: Uint8Array, pageW: number, pageH: number, boxes: MaskBox[]) => Promise<Uint8Array>;
  onProgress?: (msg: string) => void;
}

// ตัดอักขระควบคุมที่ XML ไม่อนุญาต
// eslint-disable-next-line no-control-regex
const esc = (s: string) => s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const tw = (pt: number) => Math.max(0, Math.round(pt * 20));
const emu = (pt: number) => Math.max(0, Math.round(pt * 12700));

/** ชื่อฟอนต์ใน PDF → ชื่อฟอนต์ที่ Word รู้จัก (กรองชื่อ CSS generic และรหัสภายในของ pdf.js / GlyphLessFont ออก) */
export function wordFontName(pdfName: string, sampleText = ''): string {
  const hasThai = /[\u0E00-\u0E7F]/.test(sampleText);
  const fallbackFont = (generic?: string) => {
    if (hasThai) return 'TH Sarabun New';
    if (generic === 'serif') return 'Times New Roman';
    if (generic === 'monospace') return 'Courier New';
    return 'Arial';
  };

  let n = (pdfName || '').trim().replace(/^\/?/, '').replace(/^[A-Z]{6}\+/, '').replace(/#20/g, ' ');
  const lower = n.toLowerCase();
  if (!n || lower === 'sans-serif' || lower === 'system-ui' || lower === 'cursive' || lower === 'fantasy') {
    return fallbackFont('sans-serif');
  }
  if (lower === 'serif' || lower === 'monospace') {
    return fallbackFont(lower);
  }
  // ชื่อฟอนต์ภายในของ pdf.js / OCR scanner (เช่น g_d0_f1, GlyphLessFont, F1, TT0, C0_0)
  if (/^(g_d\d+_f\d+|glyphless|f\d+|tt\d+|c\d+_\d+|t\d+_\d+|identity|unknown)/i.test(n)) {
    return fallbackFont('sans-serif');
  }

  // ชื่อที่ตัวสร้าง PDF ต่อท้ายด้วยเลข (เช่น pdf-lib: Sarabun-Regular-5883)
  n = n.replace(/-\d+$/, '');
  n = n.replace(/[-,](Bold|Italic|Oblique|BoldItalic|BoldOblique|Regular|Roman|Medium|Light|SemiBold|Black|Heavy|Book)+$/i, '');
  n = n.replace(/(PSMT|PS|MT)$/, '');
  const map: Record<string, string> = {
    THSarabunPSK: 'TH SarabunPSK', THSarabunNew: 'TH Sarabun New', THSarabun: 'TH Sarabun New', Sarabun: 'Sarabun',
    AngsanaNew: 'Angsana New', AngsanaUPC: 'AngsanaUPC', CordiaNew: 'Cordia New', CordiaUPC: 'CordiaUPC', BrowalliaNew: 'Browallia New', BrowalliaUPC: 'BrowalliaUPC',
    TimesNewRoman: 'Times New Roman', Times: 'Times New Roman', Arial: 'Arial', Helvetica: 'Arial', Courier: 'Courier New', CourierNew: 'Courier New',
    Tahoma: 'Tahoma', Calibri: 'Calibri', Cambria: 'Cambria', Verdana: 'Verdana', Garamond: 'Garamond', Georgia: 'Georgia', Symbol: 'Symbol',
    ArialNarrow: 'Arial Narrow', LeelawadeeUI: 'Leelawadee UI', Leelawadee: 'Leelawadee', THNiramitAS: 'TH Niramit AS', THChakraPetch: 'TH Chakra Petch',
  };
  const key = n.replace(/\s+/g, '');
  if (map[key]) return map[key];
  // CamelCase → แยกคำ (เช่น SegoeUI → Segoe UI)
  const cleaned = n.replace(/([a-z])([A-Z])/g, '$1 $2').trim();
  return cleaned || fallbackFont('sans-serif');
}

const italicName = (n: string) => /italic|oblique/i.test(n);
const hex2 = (v: number) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0').toUpperCase();

interface Frame {
  x: number;
  top: number;
  w: number;
  h: number;
  text: string;
  font: string;
  size: number;
  bold: boolean;
  italic: boolean;
  color: string;
  lineH: number;
  scaleX?: number;
}

interface PageOut {
  w: number;
  h: number;
  frames: Frame[];
  bg: Uint8Array | null;
}

function boxesOverlapSignificantly(a: { x: number; top: number; w: number; h: number }, b: { x: number; top: number; w: number; h: number }): boolean {
  const x0 = Math.max(a.x, b.x);
  const y0 = Math.max(a.top, b.top);
  const x1 = Math.min(a.x + a.w, b.x + b.w);
  const y1 = Math.min(a.top + a.h, b.top + b.h);
  if (x1 <= x0 || y1 <= y0) return false;
  const inter = (x1 - x0) * (y1 - y0);
  const areaA = Math.max(1, a.w * a.h);
  const areaB = Math.max(1, b.w * b.h);
  return inter / Math.min(areaA, areaB) >= 0.4;
}

function sampleColorFromRaster(raster: PageRaster | null, pageH: number, mbX: number, mbY: number, x: number, top: number, w: number, h: number): string {
  if (!raster) return '000000';
  const bx0 = x + mbX;
  const bx1 = x + w + mbX;
  const by1 = pageH + mbY - top;
  const by0 = by1 - h;
  const ink = inkInBox(raster, pageH + mbY, [bx0, by0, bx1, by1]);
  const c = ink as unknown as { red?: number; green?: number; blue?: number } | null;
  if (c && typeof c.red === 'number') {
    const r = c.red, g = c.green ?? 0, b = c.blue ?? 0;
    // ข้อความสแกนสีเทาเข้ม/ดำ ให้ปัดเป็นสีดำคมชัดเพื่อความสวยงาม
    if (Math.max(r, g, b) < 0.36 && Math.max(r, g, b) - Math.min(r, g, b) < 0.1) {
      return '000000';
    }
    return `${hex2(r)}${hex2(g)}${hex2(b)}`;
  }
  return '000000';
}

export async function pdfToDocxKeepLayout(input: Uint8Array, o: PdfToWordOptions): Promise<Blob> {
  o.onProgress?.('กำลังอ่านเอกสาร…');
  const ed = await loadEditDocument(input.slice().buffer);
  const pages: PageOut[] = [];
  const unitEdits = new Map<string, ContentEdit[]>();
  const framesByPage: Frame[][] = ed.pages.map(() => []);
  const maskBoxesByPage: MaskBox[][] = ed.pages.map(() => []);

  for (const pg of ed.pages) {
    const p = pg.pageIndex;
    const page = ed.doc.getPage(p);
    const mb = page.getMediaBox();
    const W = mb.width, H = mb.height;
    o.onProgress?.(`กำลังวิเคราะห์ข้อความหน้า ${p + 1}/${ed.pages.length}…`);
    const orig = await o.rasterize(input, p, 1.5).catch(() => null);
    const raster = orig?.raster ?? null;

    // ------------------------------------------------------------------------
    // ชั้นที่ 1: สกัดและลบข้อความตรงจาก PDF content stream (รองรับฟอนต์ไทย CID/Subset)
    // ------------------------------------------------------------------------
    let invisibleOcrLines = 0;
    let visibleLinesCount = 0;
    for (const line of pg.lines) {
      if (!line.glyphs.length || !line.text.trim()) continue;
      if (line.text.includes('\uFFFD')) continue;
      if (line.glyphs.every(g => g.gs?.renderMode === 3 || g.gs?.renderMode === 7) || invisibleByAlpha(ed, line)) {
        invisibleOcrLines++;
        continue;
      }
      visibleLinesCount++;
      // ข้อความแนวตั้ง/หมุน: คงไว้ในภาพ
      const g0 = line.glyphs.find(g => !g.virtual) ?? line.glyphs[0];
      if (Math.abs(line.bbox[3] - line.bbox[1]) > (g0.height || 10) * 3) continue;
      if (raster && !inkInBox(raster, H + mb.y, line.bbox)) continue;

      // หากเป็น Form XObject ที่ใช้ร่วมหลายหน้า ข้ามชั้นที่ 1 ไปให้ชั้นที่ 2 (pdf.js + mask) จัดการแทนอย่างปลอดภัย
      if (/ใช้ร่วมหลายหน้า/.test(line.reason ?? '')) continue;

      // หมายเหตุสำคัญ: เราต้องการแค่ "ลบ" (newText = '') ไม่ได้เขียนกลับด้วยฟอนต์ PDF เดิม
      // จึงไม่ควรบล็อกฟอนต์ไทยแบบฝัง subset (AngsanaNew / THSarabunNew / Sarabun)
      const plan = planLineEdit(ed, { ...line, editable: true }, '');
      if (!plan.ok || !plan.edits) continue;
      const key = `${p}:${line.unit}`;
      const list = unitEdits.get(key) ?? [];
      if (plan.edits.some(e => list.some(x => e.start < x.end && x.start < e.end))) continue;
      list.push(...plan.edits);
      unitEdits.set(key, list);

      // กรอบข้อความทีละชิ้น
      const runs = splitRuns(line);
      runs.forEach((r, i) => {
        const text = r.text.replace(/\s+$/, '');
        if (!text.trim()) return;
        const gr: GlyphRef = r.glyphs.find(g => !g.virtual) ?? r.glyphs[0];
        const size = Math.max(5, Math.min(200, gr.height || line.fontSize || 10));
        const baseline = gr.origin[1] - mb.y;
        const ink = raster ? inkInBox(raster, H + mb.y, [r.x0, line.bbox[1], r.x1, line.bbox[3]]) : null;
        const c = ink as unknown as { red?: number; green?: number; blue?: number } | null;
        const color = c && typeof c.red === 'number' ? `${hex2(c.red)}${hex2(c.green ?? 0)}${hex2(c.blue ?? 0)}` : '000000';
        const next = runs[i + 1];
        const x = Math.max(0, r.x0 - mb.x);
        const natural = Math.max(size, r.x1 - r.x0);
        const room = Math.max(natural, (next ? next.x0 - mb.x : W - 4) - x);
        const w = Math.min(Math.max(natural * 1.15 + size * 0.6, Math.min(room, natural * 1.6 + size)), Math.max(20, W - x));
        const lineH = size * 1.25;
        const top = Math.max(0, H - baseline - size * 0.92);
        framesByPage[p].push({
          x,
          top,
          w,
          h: lineH,
          text,
          font: wordFontName(gr.font.displayName || gr.font.baseFont, text),
          size,
          bold: glyphBold(gr),
          italic: italicName(gr.font.displayName ?? ''),
          color,
          lineH,
        });
      });
    }

    // ------------------------------------------------------------------------
    // ชั้นที่ 2: pdf.js Text-Layer Fallback — เก็บตกข้อความที่ชั้นที่ 1 ถอดไม่ได้
    // และจัดการเลเยอร์ OCR ซ่อนตัว (renderMode === 3) ที่ฝังมากับไฟล์สแกนอย่างชาญฉลาด
    // ------------------------------------------------------------------------
    const isInvisibleOcrPage = visibleLinesCount === 0 && invisibleOcrLines > 0;
    if (o.extractFallbackText) {
      try {
        const fbRuns = await o.extractFallbackText({
          pageIndex: p,
          pageW: W,
          pageH: H,
          isInvisibleOcrPage,
          raster,
          mbX: mb.x,
          mbY: mb.y,
        });
        for (const r of fbRuns) {
          const text = r.text.trim();
          if (!text) continue;
          const candBox = { x: Math.max(0, r.x), top: Math.max(0, r.top), w: Math.max(8, r.w), h: Math.max(6, r.h) };
          if (!isInvisibleOcrPage && framesByPage[p].some(existing => boxesOverlapSignificantly(existing, candBox))) {
            continue;
          }
          const size = Math.max(6, Math.min(200, r.size || 14));
          const sampleBox = r.maskBoxes && r.maskBoxes.length > 0
            ? {
                x: Math.min(...r.maskBoxes.map(b => b.x)),
                top: Math.min(...r.maskBoxes.map(b => b.top)),
                w: Math.max(...r.maskBoxes.map(b => b.x + b.w)) - Math.min(...r.maskBoxes.map(b => b.x)),
                h: Math.max(...r.maskBoxes.map(b => b.top + b.h)) - Math.min(...r.maskBoxes.map(b => b.top)),
              }
            : candBox;
          const color = r.color || sampleColorFromRaster(raster, H, mb.x, mb.y, sampleBox.x, sampleBox.top, sampleBox.w, sampleBox.h);
          const w = Math.min(Math.max(candBox.w * 1.15 + size * 0.8, size * 2), Math.max(20, W - candBox.x - 2));
          const lineH = Math.max(candBox.h, size * 1.15);
          framesByPage[p].push({
            x: candBox.x,
            top: candBox.top,
            w,
            h: lineH,
            text,
            font: wordFontName(r.font || '', text),
            size,
            bold: Boolean(r.bold),
            italic: Boolean(r.italic),
            color,
            lineH,
            scaleX: r.scaleX,
          });
          if (r.maskBoxes && r.maskBoxes.length > 0) {
            maskBoxesByPage[p].push(...r.maskBoxes);
          } else {
            maskBoxesByPage[p].push(candBox);
          }
        }
      } catch {
        // ข้ามหากสกัด fallback ไม่ได้
      }
    }

    // ------------------------------------------------------------------------
    // ชั้นที่ 3: Auto OCR (tha+eng) — หากเป็นหน้าภาพสแกน (ไม่มี Text Layer เลย)
    // ------------------------------------------------------------------------
    if (framesByPage[p].length === 0 && o.ocrPage) {
      o.onProgress?.(`กำลังอ่านอักษร OCR หน้าสแกน ${p + 1}/${ed.pages.length}…`);
      try {
        const ocrRuns = await o.ocrPage(p, W, H);
        for (const r of ocrRuns) {
          const text = r.text.trim();
          if (!text) continue;
          const x = Math.max(0, r.x);
          const top = Math.max(0, r.top);
          const size = Math.max(7, Math.min(72, r.size || 15));
          const sampleBox = r.maskBoxes && r.maskBoxes.length > 0
            ? {
                x: Math.min(...r.maskBoxes.map(b => b.x)),
                top: Math.min(...r.maskBoxes.map(b => b.top)),
                w: Math.max(...r.maskBoxes.map(b => b.x + b.w)) - Math.min(...r.maskBoxes.map(b => b.x)),
                h: Math.max(...r.maskBoxes.map(b => b.top + b.h)) - Math.min(...r.maskBoxes.map(b => b.top)),
              }
            : { x, top, w: r.w, h: r.h };
          const color = r.color || sampleColorFromRaster(raster, H, mb.x, mb.y, sampleBox.x, sampleBox.top, sampleBox.w, sampleBox.h);
          const w = Math.min(Math.max(r.w * 1.08 + size * 0.4, size * 2), Math.max(20, W - x));
          const lineH = Math.max(r.h, size * 1.15);
          framesByPage[p].push({
            x,
            top,
            w,
            h: lineH,
            text,
            font: r.font || 'TH Sarabun New',
            size,
            bold: Boolean(r.bold),
            italic: Boolean(r.italic),
            color,
            lineH,
            scaleX: r.scaleX,
          });
          if (r.maskBoxes && r.maskBoxes.length > 0) {
            maskBoxesByPage[p].push(...r.maskBoxes);
          } else {
            maskBoxesByPage[p].push({ x, top, w: r.w, h: r.h });
          }
        }
      } catch {
        // ข้ามหาก OCR ไม่พร้อมใช้งาน
      }
    }

    // ขยายความกว้างกล่องข้อความ (cx) ให้พอดีกับพื้นที่ว่างด้านขวาถึงคอลัมน์ถัดไป/ขอบกระดาษ
    // เพื่อให้ Microsoft Word ไม่ตัดคำท้ายบรรทัดลงมาซ้อนทับบรรทัดล่างโดยไม่ตั้งใจ
    const pageFrames = framesByPage[p];
    for (let i = 0; i < pageFrames.length; i++) {
      const f = pageFrames[i];
      let nextLeft = W - 12;
      for (let j = 0; j < pageFrames.length; j++) {
        if (i === j) continue;
        const oF = pageFrames[j];
        const vertOverlap = Math.min(f.top + f.h, oF.top + oF.h) - Math.max(f.top, oF.top);
        if (vertOverlap > Math.min(f.h, oF.h) * 0.35 && oF.x > f.x + 4 && oF.x < nextLeft) {
          nextLeft = oF.x - 2;
        }
      }
      const maxRoom = Math.max(20, nextLeft - f.x);
      f.w = Math.min(maxRoom, Math.max(f.w, f.w * 1.15 + f.size));
    }

    pages.push({ w: W, h: H, frames: pageFrames, bg: null });
  }

  // ลบข้อความที่แยกออกมาในชั้นที่ 1 ออกจากต้นทาง → ภาพพื้นหลัง (เส้น กรอบ สี รูป คงเดิม)
  for (const [key, edits] of unitEdits) {
    const [p, u] = key.split(':').map(Number);
    if (u >= 0) writeFormContent(ed, ed.pages[p].forms[u], edits);
    else await writePageContent(ed, p, edits);
  }
  const stripped = await ed.doc.save({ useObjectStreams: false });

  for (let p = 0; p < pages.length; p++) {
    o.onProgress?.(`กำลังสร้างภาพพื้นหลังหน้า ${p + 1}/${pages.length}…`);
    const bg = await o.rasterize(stripped, p, 2).catch(() => null);
    if (!bg) continue;

    let bgPng = bg.png;
    // หากหน้านี้มีข้อความจาก Fallback (pdf.js) หรือ OCR ให้เกลี่ยลบข้อความเก่าเฉพาะจุดบนภาพพื้นหลังเพื่อไม่ให้ซ้อน
    if (maskBoxesByPage[p].length > 0 && o.maskBoxesOnPng) {
      try {
        bgPng = await o.maskBoxesOnPng(bgPng, pages[p].w, pages[p].h, maskBoxesByPage[p]);
      } catch {
        // คงภาพเดิมไว้
      }
    }

    // หน้าที่ไม่มีอะไรนอกจากข้อความ (พื้นขาวล้วน) ไม่ต้องใส่ภาพ — ไฟล์เล็กและแก้ไขสะอาด
    const d = bg.raster.data;
    let ink = false;
    for (let i = 0; i < d.length; i += 4 * 7) {
      if (d[i] < 245 || d[i + 1] < 245 || d[i + 2] < 245) {
        ink = true;
        break;
      }
    }
    if (ink) pages[p].bg = bgPng;
  }

  o.onProgress?.('กำลังสร้างไฟล์ Word (.docx)…');
  return buildDocx(pages);
}

function runProps(f: Frame): string {
  const sz = Math.max(10, Math.round(f.size * 2));
  const wScale = typeof f.scaleX === 'number' && f.scaleX >= 60 && f.scaleX <= 125 && Math.round(f.scaleX) !== 100
    ? `<w:w w:val="${Math.round(f.scaleX)}"/>`
    : '';
  return `<w:rPr><w:rFonts w:ascii="${esc(f.font)}" w:hAnsi="${esc(f.font)}" w:cs="${esc(f.font)}" w:eastAsia="${esc(f.font)}"/>`
    + `${f.bold ? '<w:b/><w:bCs/>' : ''}${f.italic ? '<w:i/><w:iCs/>' : ''}`
    + `<w:color w:val="${f.color}"/>${wScale}<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:lang w:val="th-TH" w:bidi="th-TH"/></w:rPr>`;
}

/**
 * สร้างกล่องข้อความ DrawingML มาตรฐาน (<wps:wsp><wps:txbx>) พร้อม VML fallback (<v:textbox>)
 * - behindDoc="0" และ relativeHeight สูงกว่าภาพพื้นหลัง → คลิกแก้ข้อความใน Word / WPS / LibreOffice ได้ทันที
 * - เปิด <a:spAutoFit/> และ lineRule="atLeast" → พิมพ์เพิ่มภาษาไทยได้ไม่ถูกตัดสระ/วรรณยุกต์
 */
function textBoxXml(f: Frame, docPrId: number, zOrder: number): string {
  const text = esc(f.text).replace(/\t/g, ' ');
  const cx = Math.max(emu(12), emu(f.w));
  const cy = Math.max(emu(10), emu(f.h));
  const posX = emu(f.x);
  const posY = emu(Math.max(0, f.top));
  const lineTw = Math.max(120, tw(f.lineH));
  const relHeight = 251659264 + zOrder;
  const txbxParagraph =
    `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${lineTw}" w:lineRule="atLeast"/><w:ind w:left="0" w:right="0"/><w:jc w:val="left"/></w:pPr>`
    + `<w:r>${runProps(f)}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

  return `<w:r><mc:AlternateContent>`
    + `<mc:Choice Requires="wps"><w:drawing>`
    + `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${relHeight}" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/>`
    + `<wp:positionH relativeFrom="page"><wp:posOffset>${posX}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="page"><wp:posOffset>${posY}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`
    + `<wp:wrapNone/>`
    + `<wp:docPr id="${docPrId}" name="Text Box ${docPrId}"/>`
    + `<wp:cNvGraphicFramePr/>`
    + `<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">`
    + `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>`
    + `<a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
    + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>`
    + `<a:noFill/><a:ln><a:noFill/></a:ln>`
    + `</wps:spPr>`
    + `<wps:txbx><w:txbxContent>${txbxParagraph}</w:txbxContent></wps:txbx>`
    + `<wps:bodyPr rot="0" vert="horz" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" anchorCtr="0"><a:spAutoFit/></wps:bodyPr>`
    + `</wps:wsp></a:graphicData></a:graphic>`
    + `</wp:anchor></w:drawing></mc:Choice>`
    + `<mc:Fallback><w:pict>`
    + `<v:rect id="TextBox_${docPrId}" style="position:absolute;margin-left:${f.x.toFixed(1)}pt;margin-top:${Math.max(0, f.top).toFixed(1)}pt;width:${f.w.toFixed(1)}pt;height:${f.h.toFixed(1)}pt;z-index:${100 + zOrder};mso-position-horizontal-relative:page;mso-position-vertical-relative:page;mso-wrap-style:none" filled="f" stroked="f">`
    + `<v:textbox inset="0,0,0,0" style="mso-fit-shape-to-text:t"><w:txbxContent>${txbxParagraph}</w:txbxContent></v:textbox>`
    + `</v:rect></w:pict></mc:Fallback>`
    + `</mc:AlternateContent></w:r>`;
}

function bgXml(rId: string, docPrId: number, picId: number, w: number, h: number): string {
  return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${docPrId}" name="Page background ${picId}"/>`
    + `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:pic><pic:nvPicPr><pic:cNvPr id="${picId}" name="bg${picId}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

const sectPr = (pg: PageOut, nextPage: boolean) =>
  `<w:sectPr>${nextPage ? '<w:type w:val="nextPage"/>' : ''}<w:pgSz w:w="${tw(pg.w)}" w:h="${tw(pg.h)}"${pg.w > pg.h ? ' w:orient="landscape"' : ''}/>`
  + `<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;

async function buildDocx(pages: PageOut[]): Promise<Blob> {
  const zip = new JSZip();
  const rels: string[] = [
    '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
    '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
  ];
  const body: string[] = [];
  let nextDocPrId = 1;

  pages.forEach((pg, i) => {
    const last = i === pages.length - 1;
    const runs: string[] = [];

    if (pg.bg) {
      const rId = `rIdBg${i + 1}`;
      zip.file(`word/media/bg${i + 1}.png`, pg.bg);
      rels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/bg${i + 1}.png"/>`);
      const bgDocPrId = nextDocPrId++;
      runs.push(bgXml(rId, bgDocPrId, i + 1, pg.w, pg.h));
    }

    // วางกล่องข้อความทั้งหมดของหน้านี้ไว้ด้านหน้าภาพพื้นหลัง (behindDoc="0")
    pg.frames.forEach((f, idx) => {
      const boxId = nextDocPrId++;
      runs.push(textBoxXml(f, boxId, idx + 1));
    });

    const tiny = '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr>';
    if (last) {
      body.push(`<w:p><w:pPr>${tiny}</w:pPr>${runs.join('')}</w:p>`);
    } else {
      body.push(`<w:p><w:pPr>${tiny}${sectPr(pg, true)}</w:pPr>${runs.join('')}</w:p>`);
    }
  });

  const lastPg = pages[pages.length - 1] ?? { w: 595.28, h: 841.89, frames: [], bg: null };

  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="TH Sarabun New" w:hAnsi="TH Sarabun New" w:cs="TH Sarabun New" w:eastAsia="TH Sarabun New"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:bidi="th-TH"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`);
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><w:body>${body.join('')}${sectPr(lastPg, false)}</w:body></w:document>`);
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
