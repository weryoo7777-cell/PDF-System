/**
 * PDF → Word (.docx) แบบ "คงรูปแบบเดิม + แก้ไขข้อความได้"
 * - หน้า Word ขนาดเท่าหน้า PDF ระยะขอบ 0
 * - พื้นหลัง: ภาพหน้า PDF ที่ "ลบข้อความออกแล้ว" (เส้นตาราง กรอบ สีพื้น โลโก้ รูป ตรา คงเดิม) วางหลังข้อความ
 * - ข้อความ: กรอบข้อความ (Word frame) ทีละชิ้นที่ตำแหน่งเดิม ฟอนต์ตระกูลเดิม ขนาดเดิม ตัวหนา/เอียง/สีเดิม
 *   แยกชิ้นตามช่องห่างกว้าง (คอลัมน์ตาราง) และเส้นนำจุด → คอลัมน์ตรงตามต้นฉบับ
 * - ข้อความที่มองไม่เห็นในต้นฉบับ (ชั้น OCR โปร่งใส ฯลฯ) หรือถอดจากต้นทางไม่ได้ ไม่แยกออกมา (คงอยู่ในภาพพื้นหลัง)
 */
import JSZip from 'jszip';
import {
  loadEditDocument, planLineEdit, writePageContent, writeFormContent,
  type ContentEdit, type GlyphRef,
} from './pdfTextEditEngine';
import { splitRuns, glyphBold, inkInBox, invisibleByAlpha, removableLine, type PageRaster } from './pdfTranslateLayout';

/** เรนเดอร์หน้า PDF เป็นภาพ (เบราว์เซอร์ใช้ canvas / ทดสอบใช้ node-canvas) */
export type Rasterize = (pdf: Uint8Array, pageIndex: number, scale: number) => Promise<{ raster: PageRaster; png: Uint8Array } | null>;

export interface PdfToWordOptions {
  rasterize: Rasterize;
  onProgress?: (msg: string) => void;
}

// ตัดอักขระควบคุมที่ XML ไม่อนุญาต (ตั้งใจจับอักขระควบคุม)
// eslint-disable-next-line no-control-regex
const esc = (s: string) => s.replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const tw = (pt: number) => Math.round(pt * 20);
const emu = (pt: number) => Math.round(pt * 12700);

/** ชื่อฟอนต์ใน PDF → ชื่อฟอนต์ที่ Word รู้จัก */
export function wordFontName(pdfName: string): string {
  let n = pdfName.replace(/^\/?/, '').replace(/^[A-Z]{6}\+/, '').replace(/#20/g, ' ');
  // ชื่อที่ตัวสร้าง PDF ต่อท้ายด้วยเลข (เช่น pdf-lib: Sarabun-Regular-5883)
  n = n.replace(/-\d+$/, '');
  n = n.replace(/[-,](Bold|Italic|Oblique|BoldItalic|BoldOblique|Regular|Roman|Medium|Light|SemiBold|Black|Heavy|Book)+$/i, '');
  n = n.replace(/(PSMT|PS|MT)$/, '');
  const map: Record<string, string> = {
    THSarabunPSK: 'TH SarabunPSK', THSarabunNew: 'TH Sarabun New', THSarabun: 'TH Sarabun New', 'Sarabun': 'Sarabun',
    AngsanaNew: 'Angsana New', AngsanaUPC: 'AngsanaUPC', CordiaNew: 'Cordia New', CordiaUPC: 'CordiaUPC', BrowalliaNew: 'Browallia New', BrowalliaUPC: 'BrowalliaUPC',
    TimesNewRoman: 'Times New Roman', Times: 'Times New Roman', Arial: 'Arial', Helvetica: 'Arial', Courier: 'Courier New', CourierNew: 'Courier New',
    Tahoma: 'Tahoma', Calibri: 'Calibri', Cambria: 'Cambria', Verdana: 'Verdana', Garamond: 'Garamond', Georgia: 'Georgia', Symbol: 'Symbol',
    ArialNarrow: 'Arial Narrow', LeelawadeeUI: 'Leelawadee UI', Leelawadee: 'Leelawadee', THNiramitAS: 'TH Niramit AS', THChakraPetch: 'TH Chakra Petch',
  };
  const key = n.replace(/\s+/g, '');
  if (map[key]) return map[key];
  // CamelCase → แยกคำ (เช่น SegoeUI → Segoe UI)
  return n.replace(/([a-z])([A-Z])/g, '$1 $2').trim() || 'Tahoma';
}

const italicName = (n: string) => /italic|oblique/i.test(n);
const hex2 = (v: number) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0').toUpperCase();

interface Frame { x: number; top: number; w: number; h: number; text: string; font: string; size: number; bold: boolean; italic: boolean; color: string; lineH: number }
interface PageOut { w: number; h: number; frames: Frame[]; bg: Uint8Array | null }

export async function pdfToDocxKeepLayout(input: Uint8Array, o: PdfToWordOptions): Promise<Blob> {
  o.onProgress?.('กำลังอ่านเอกสาร…');
  const ed = await loadEditDocument(input.slice().buffer);
  const pages: PageOut[] = [];
  const unitEdits = new Map<string, ContentEdit[]>();
  const framesByPage: Frame[][] = ed.pages.map(() => []);

  for (const pg of ed.pages) {
    const p = pg.pageIndex;
    const page = ed.doc.getPage(p);
    const mb = page.getMediaBox();
    const W = mb.width, H = mb.height;
    o.onProgress?.(`กำลังวิเคราะห์หน้า ${p + 1}/${ed.pages.length}…`);
    const orig = pg.isScanned ? null : await o.rasterize(input, p, 1.5).catch(() => null);
    const raster = orig?.raster ?? null;
    for (const line of pg.lines) {
      if (!line.glyphs.length || !line.text.trim()) continue;
      if (line.glyphs.every(g => g.gs?.renderMode === 3 || g.gs?.renderMode === 7) || invisibleByAlpha(ed, line)) continue;
      // ข้อความแนวตั้ง/หมุน: คงไว้ในภาพ
      const g0 = line.glyphs.find(g => !g.virtual) ?? line.glyphs[0];
      if (Math.abs(line.bbox[3] - line.bbox[1]) > (g0.height || 10) * 3) continue;
      if (raster && !inkInBox(raster, H + mb.y, line.bbox)) continue;
      if (!removableLine(line)) continue;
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
        const size = Math.max(3, Math.min(200, gr.height || line.fontSize || 10));
        const baseline = gr.origin[1] - mb.y;
        const ink = raster ? inkInBox(raster, H + mb.y, [r.x0, line.bbox[1], r.x1, line.bbox[3]]) : null;
        const c = ink as unknown as { red?: number; green?: number; blue?: number } | null;
        const color = c && typeof c.red === 'number' ? `${hex2(c.red)}${hex2(c.green ?? 0)}${hex2(c.blue ?? 0)}` : '000000';
        const next = runs[i + 1];
        const x = r.x0 - mb.x;
        // ความกว้าง: ถึงชิ้นถัดไป (หรือขอบหน้า) แต่อย่างน้อยกว้างกว่าข้อความเดิมเล็กน้อย กันตัดบรรทัดเมื่อฟอนต์ใน Word กว้างกว่า
        const natural = r.x1 - r.x0;
        const room = (next ? next.x0 - mb.x : W - 4) - x;
        const w = Math.max(natural * 1.12 + size * 0.6, Math.min(room, natural * 1.6 + size));
        const lineH = size * 1.2;
        framesByPage[p].push({
          x, top: H - baseline - size * 0.92, w: Math.min(w, W - x), h: lineH, text, font: wordFontName(gr.font.displayName || gr.font.baseFont),
          size, bold: glyphBold(gr), italic: italicName(gr.font.displayName ?? ''), color, lineH,
        });
      });
    }
    pages.push({ w: W, h: H, frames: framesByPage[p], bg: null });
  }

  // ลบข้อความที่แยกออกมาแล้วจากต้นทาง → ภาพพื้นหลัง (เส้น กรอบ สี รูป คงเดิม)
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
    // หน้าที่ไม่มีอะไรนอกจากข้อความ (พื้นขาวล้วน) ไม่ต้องใส่ภาพ — ไฟล์เล็กและแก้ไขสะอาด
    const d = bg.raster.data;
    let ink = false;
    for (let i = 0; i < d.length; i += 4 * 7) { if (d[i] < 245 || d[i + 1] < 245 || d[i + 2] < 245) { ink = true; break; } }
    if (ink) pages[p].bg = bg.png;
  }
  o.onProgress?.('กำลังสร้างไฟล์ Word…');
  return buildDocx(pages);
}

function runProps(f: Frame): string {
  const sz = Math.max(2, Math.round(f.size * 2));
  return `<w:rPr><w:rFonts w:ascii="${esc(f.font)}" w:hAnsi="${esc(f.font)}" w:cs="${esc(f.font)}" w:eastAsia="${esc(f.font)}"/>`
    + `${f.bold ? '<w:b/><w:bCs/>' : ''}${f.italic ? '<w:i/><w:iCs/>' : ''}`
    + `<w:color w:val="${f.color}"/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/><w:lang w:bidi="th-TH"/></w:rPr>`;
}

function frameXml(f: Frame): string {
  // กรอบยึดกับหน้า ตำแหน่ง/ขนาดแน่นอน ระยะบรรทัดแบบตายตัว (ข้อความไม่ไหล)
  const text = esc(f.text).replace(/\t/g, ' ');
  return `<w:p><w:pPr><w:framePr w:w="${tw(f.w)}" w:h="${tw(f.h)}" w:hRule="exact" w:wrap="around" w:hAnchor="page" w:vAnchor="page" w:x="${tw(f.x)}" w:y="${tw(Math.max(0, f.top))}"/>`
    + `<w:spacing w:before="0" w:after="0" w:line="${tw(f.lineH)}" w:lineRule="exact"/><w:ind w:left="0" w:right="0"/><w:jc w:val="left"/></w:pPr>`
    + `<w:r>${runProps(f)}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
}

function bgXml(rId: string, id: number, w: number, h: number): string {
  return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="0" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">`
    + `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${emu(w)}" cy="${emu(h)}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Page background ${id}"/>`
    + `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">`
    + `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="bg${id}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>`
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
}

const sectPr = (pg: PageOut, nextPage: boolean) =>
  `<w:sectPr>${nextPage ? '<w:type w:val="nextPage"/>' : ''}<w:pgSz w:w="${tw(pg.w)}" w:h="${tw(pg.h)}"${pg.w > pg.h ? ' w:orient="landscape"' : ''}/>`
  + `<w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>`;

async function buildDocx(pages: PageOut[]): Promise<Blob> {
  const zip = new JSZip();
  const rels: string[] = ['<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'];
  const body: string[] = [];
  pages.forEach((pg, i) => {
    const last = i === pages.length - 1;
    // ย่อหน้าแรกของหน้า: ภาพพื้นหลัง (อยู่หลังข้อความ) — ย่อหน้าจริงในหน้านี้มีแค่ย่อหน้านี้ ที่เหลือเป็นกรอบ
    let anchor = '';
    if (pg.bg) {
      const rId = `rIdBg${i + 1}`;
      zip.file(`word/media/bg${i + 1}.png`, pg.bg);
      rels.push(`<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/bg${i + 1}.png"/>`);
      anchor = bgXml(rId, i + 1, pg.w, pg.h);
    }
    const tiny = '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr>';
    body.push(`<w:p><w:pPr>${tiny}</w:pPr>${anchor}</w:p>`);
    for (const f of pg.frames) body.push(frameXml(f));
    // จบหน้า: ตัวแบ่งส่วน (หน้าใหม่ ขนาดหน้าของหน้านี้)
    if (!last) body.push(`<w:p><w:pPr>${tiny.replace('<w:rPr><w:sz w:val="2"/></w:rPr>', '')}${sectPr(pg, true)}</w:pPr></w:p>`);
  });
  const lastPg = pages[pages.length - 1] ?? { w: 595.28, h: 841.89, frames: [], bg: null };

  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Tahoma" w:hAnsi="Tahoma" w:cs="Tahoma" w:eastAsia="Tahoma"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="en-US" w:bidi="th-TH"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>`);
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:body>${body.join('')}${sectPr(lastPg, false)}</w:body></w:document>`);
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}
