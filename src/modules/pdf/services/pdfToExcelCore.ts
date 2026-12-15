/**
 * PDF → Excel (.xlsx) Smart Table Extractor & Styled OpenXML Builder
 *
 * รองรับทั้ง:
 * 1) PDF ดิจิทัลที่มี Text Layer (สกัดพิกัด X/Y จาก pdf.js แยกหัวเอกสารและคอลัมน์อัตโนมัติ)
 * 2) PDF สแกน/ภาพถ่าย (ปรับตรงหน้าสแกนอัตโนมัติ Auto-Deskew + ตรวจเส้นกริดตาราง + ตัดเส้นตารางออกแล้วอ่าน OCR แยกคอลัมน์/เซลล์)
 *
 * ผลลัพธ์เป็นไฟล์ .xlsx มาตรฐานพร้อมใช้งานทันที:
 * - ฟอนต์ TH Sarabun New, ผสานเซลล์หัวเอกสาร/หัวตาราง 2 ชั้น, เส้นกรอบครบ, ตรึงแถวหัวตาราง (Freeze Panes)
 * - แปลงตัวเลขเงินเป็นค่า Number จริงพร้อมฟอร์แมต #,##0.00 (ไม่ตัดเลข 0 นำหน้าของรหัสเอกสาร/เลขผู้เสียภาษี)
 * - ใส่สูตรคำนวณ =SUM(...) อัตโนมัติในแถวรวม พร้อมสรุปยอดรวมให้ตรวจสอบได้ทันที
 */
import JSZip from 'jszip';

export interface PdfToExcelOptions {
  /** 'merge' = รวมตารางทุกหน้าเป็นชีตเดียว (ตัดหัวซ้ำหน้า 2+ อัตโนมัติ), 'per_page' = แยก 1 หน้าต่อ 1 ชีต */
  sheetMode?: 'merge' | 'per_page';
  /** ใส่สูตร =SUM(...) ในแถวรวมอัตโนมัติ */
  autoSum?: boolean;
  onProgress?: (msg: string) => void;
}

export interface PdfToExcelColumnTotal {
  colIndex: number;
  header: string;
  sum: number;
}

export interface PdfToExcelResult {
  blob: Blob;
  summary: {
    pageCount: number;
    sheetCount: number;
    dataRowCount: number;
    colCount: number;
    engineUsed: 'digital' | 'ocr' | 'hybrid';
    gridDetectedPages: number;
    columnTotals: PdfToExcelColumnTotal[];
  };
}

export interface ExtractedSheetData {
  name: string;
  docHeaders: string[];
  tableHeaders: string[][];
  dataRows: string[][];
  /** ถ้าพบแถวรวมจากต้นฉบับ จะเก็บข้อความป้ายแถวรวม (เช่น 'รวม') และใช้สูตร SUM แทนตัวเลขคงที่ */
  hasExplicitTotalRow: boolean;
  totalLabel: string;
  /** คอลัมน์ที่ผสานในหัวตารางระดับบน (เช่น ใบกำกับภาษี ครอบคลุม ว.ด.ป + เล่มที่/เลขที่) */
  headerMerges?: Array<{ r0: number; c0: number; r1: number; c1: number }>;
}

interface TextToken {
  text: string;
  x0: number;
  y0: number;
  x1: number;
  y1: number;
  size: number;
}

export interface DetectedGrid {
  /** พิกัดเส้นแนวนอนในหน่วย px ของ canvas ที่ปรับตรงแล้ว (เรียงจากบนลงล่าง) */
  hLinesPx: number[];
  /** พิกัดเส้นแนวตั้งในหน่วย px ของ canvas ที่ปรับตรงแล้ว (เรียงจากซ้ายไปขวา) */
  vLinesPx: number[];
  /** พิกัดเส้นแนวนอนในหน่วย PDF pt */
  hLines: number[];
  /** พิกัดเส้นแนวตั้งในหน่วย PDF pt */
  vLines: number[];
  /** ดัชนีเส้นแนวตั้งที่ขาดในครึ่งบนของแถวหัวตาราง (เช่น เส้นแบ่ง ว.ด.ป | เล่มที่/เลขที่ ใต้ "ใบกำกับภาษี") */
  subHeaderDividers: number[];
  /** พิกัด Y (px) ของเส้นแบ่งแนวนอนย่อยภายในแถวหัวตาราง 2 ชั้น (ถ้ามี) */
  subHeaderYPx: number | null;
  /** พิกัด Y (pt) ของเส้นแบ่งแนวนอนย่อยภายในแถวหัวตาราง 2 ชั้น (ถ้ามี) */
  subHeaderY: number | null;
}

// ---------------------------------------------------------------------------
// 1. Numeric & Text Helpers
// ---------------------------------------------------------------------------

// eslint-disable-next-line no-control-regex
const escXml = (s: string) =>
  String(s ?? '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

export function colIndexToLetter(idx: number): string {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

/**
 * ตรวจสอบว่าค่าในเซลล์เป็นตัวเลขที่ควรเก็บเป็น Number ใน Excel หรือไม่
 * - คงรหัสที่มีเลข 0 นำหน้า (เช่น 050645, 0105554089657), วันที่ (04/07/62), เลขใบกำกับ (2801-093474) ไว้เป็นข้อความ
 * - แปลงจำนวนเงินที่มีทศนิยม/คอมม่า (เช่น 216,642.86, 15,165.00, 0.00) และลำดับจำนวนเต็มเป็น Number
 */
export function parseExcelNumber(raw: string): { isNumber: boolean; value: number; isDecimal: boolean } {
  const s = String(raw ?? '').trim();
  if (!s) return { isNumber: false, value: 0, isDecimal: false };
  if (/[\/\\A-Za-zก-๛:]/.test(s)) return { isNumber: false, value: 0, isDecimal: false };
  const moneyMatch = /^-?\d{1,3}(,\d{3})*(\.\d{1,4})?$/.test(s) || /^-?\d+\.\d{1,4}$/.test(s);
  if (moneyMatch) {
    const cleaned = s.replace(/,/g, '');
    if (!cleaned.includes('.') && /^0\d+$/.test(cleaned)) {
      return { isNumber: false, value: 0, isDecimal: false };
    }
    const val = Number(cleaned);
    if (Number.isFinite(val)) {
      return { isNumber: true, value: val, isDecimal: cleaned.includes('.') };
    }
  }
  if (/^[1-9]\d{0,5}$/.test(s)) {
    return { isNumber: true, value: Number(s), isDecimal: false };
  }
  return { isNumber: false, value: 0, isDecimal: false };
}

const isTotalRowText = (cells: string[]): boolean => {
  const joined = cells.slice(0, Math.min(4, cells.length)).join(' ').trim();
  return /^(รวม|รวมทั้งสิ้น|รวมทั้งหมด|ยอดรวม|รวมสุทธิ|total|grand\s*total|subtotal)\b/i.test(joined)
    || cells.some(c => /^(รวม|รวมทั้งสิ้น|ยอดรวม|total)$/i.test(c.trim()));
};

const isIntegerIndexCol = (rows: string[][], colIdx: number): boolean => {
  if (colIdx !== 0 || rows.length < 2) return false;
  let intCount = 0;
  for (const r of rows) {
    const v = (r[colIdx] || '').trim();
    if (/^[1-9]\d{0,4}$/.test(v)) intCount++;
  }
  return intCount / rows.length >= 0.7;
};

const isMoneySumColumn = (rows: string[][], colIdx: number, headerText: string): boolean => {
  if (isIntegerIndexCol(rows, colIdx)) return false;
  if (/เลขที่|รหัส|ว\.ด\.ป|วันที่|ลำดับ|no\.?|date|code|id|tax/i.test(headerText)) return false;
  let numCount = 0;
  let decCount = 0;
  let nonEmpty = 0;
  for (const r of rows) {
    const raw = (r[colIdx] || '').trim();
    if (!raw) continue;
    nonEmpty++;
    const p = parseExcelNumber(raw);
    if (p.isNumber) {
      numCount++;
      if (p.isDecimal) decCount++;
    }
  }
  if (nonEmpty === 0) return false;
  const headerHint = /มูลค่า|จำนวนเงิน|ภาษี|ยอด|ราคา|บาท|เดบิต|เครดิต|รวม|amount|price|vat|tax|total|debit|credit|balance/i.test(headerText);
  return numCount / nonEmpty >= 0.6 && (decCount > 0 || headerHint);
};

// ---------------------------------------------------------------------------
// 2. Auto-Deskew + Adaptive Paper Whitening + Visual Table Grid Detector
// ---------------------------------------------------------------------------

function computePaperAndDarkThreshold(data: Uint8ClampedArray): { paperLum: number; darkThresh: number } {
  const lums: number[] = [];
  for (let i = 0; i < data.length; i += 4 * 37) {
    lums.push(0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2]);
  }
  lums.sort((a, b) => a - b);
  const paperLum = Math.max(170, lums[Math.floor(lums.length * 0.85)] || 242);
  const darkThresh = Math.max(95, Math.min(190, paperLum - 48));
  return { paperLum, darkThresh };
}

/**
 * คำนวณมุมเอียงของภาพสแกน (-3.2° ถึง +3.2°) ด้วย Horizontal Projection Variance
 * เพื่อให้เส้นตารางแนวนอน/แนวตั้งตั้งฉาก 0° ก่อนตรวจจับกริดและรัน OCR
 */
export function estimateSkewAngle(data: Uint8ClampedArray, cw: number, ch: number): number {
  if (cw < 120 || ch < 120) return 0;
  const { darkThresh } = computePaperAndDarkThreshold(data);

  // สุ่มจุดหมึกบนภาพย่อ ~360px กว้าง (เร็วมาก < 15ms)
  const stride = Math.max(2, Math.round(cw / 360));
  const xs: number[] = [];
  const ys: number[] = [];
  const cx = cw / 2;
  const cy = ch / 2;
  const xMin = Math.round(cw * 0.04);
  const xMax = Math.round(cw * 0.96);
  const yMin = Math.round(ch * 0.05);
  const yMax = Math.round(ch * 0.95);

  for (let py = yMin; py < yMax; py += stride) {
    const off = py * cw;
    for (let px = xMin; px < xMax; px += stride) {
      const idx = (off + px) * 4;
      if (0.299 * data[idx] + 0.587 * data[idx + 1] + 0.114 * data[idx + 2] < darkThresh) {
        xs.push((px - cx) / stride);
        ys.push((py - cy) / stride);
      }
    }
  }
  if (xs.length < 80) return 0;

  const hBins = Math.ceil(ch / stride) + 60;
  const halfBins = Math.floor(hBins / 2);
  const counts = new Int32Array(hBins);

  const scoreAngle = (deg: number): number => {
    counts.fill(0);
    const rad = (deg * Math.PI) / 180;
    const sinA = Math.sin(rad);
    const cosA = Math.cos(rad);
    for (let i = 0; i < xs.length; i++) {
      const ry = Math.round(xs[i] * sinA + ys[i] * cosA) + halfBins;
      if (ry >= 0 && ry < hBins) counts[ry]++;
    }
    let sumSq = 0;
    for (let i = 0; i < hBins; i++) {
      const c = counts[i];
      if (c > 0) sumSq += c * c;
    }
    return sumSq;
  };

  let bestDeg = 0;
  let bestScore = scoreAngle(0);
  for (let deg = -3.2; deg <= 3.201; deg += 0.2) {
    const s = scoreAngle(deg);
    if (s > bestScore) {
      bestScore = s;
      bestDeg = deg;
    }
  }
  // ปรับละเอียดช่วง ±0.25° ทีละ 0.05°
  const coarse = bestDeg;
  for (let deg = coarse - 0.25; deg <= coarse + 0.251; deg += 0.05) {
    const s = scoreAngle(deg);
    if (s > bestScore) {
      bestScore = s;
      bestDeg = deg;
    }
  }
  return Math.abs(bestDeg) >= 0.08 ? bestDeg : 0;
}

function deskewCanvasIfNeeded(src: HTMLCanvasElement, angleDeg: number): HTMLCanvasElement {
  if (Math.abs(angleDeg) < 0.08) return src;
  const out = document.createElement('canvas');
  out.width = src.width;
  out.height = src.height;
  const ctx = out.getContext('2d', { willReadFrequently: true });
  if (!ctx) return src;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, out.width, out.height);
  ctx.translate(out.width / 2, out.height / 2);
  // estimateSkewAngle ใช้ y' = x*sin(a) + y*cos(a) ซึ่งตรงกับการหมุน canvas ด้วย +angleDeg
  ctx.rotate((angleDeg * Math.PI) / 180);
  ctx.drawImage(src, -src.width / 2, -src.height / 2);
  return out;
}

/** ปรับสีกระดาษ (เช่น กระดาษสีเหลือง/เทาอ่อน) ให้เป็นสีขาวสะอาดโดยคงเส้นหมึกและจุด/ขีดบางๆ ให้คมชัด */
function whitenPaperInPlace(frame: ImageData): void {
  const d = frame.data;
  const { paperLum } = computePaperAndDarkThreshold(d);
  const whiteCut = Math.max(175, paperLum - 10);
  for (let i = 0; i < d.length; i += 4) {
    const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    const v = lum >= whiteCut ? 255 : Math.max(0, Math.min(255, Math.round(255 * Math.pow(lum / whiteCut, 1.45))));
    d[i] = v;
    d[i + 1] = v;
    d[i + 2] = v;
  }
}

function clusterCoords(coords: number[], maxGap: number): number[] {
  if (coords.length === 0) return [];
  const sorted = [...coords].sort((a, b) => a - b);
  const groups: number[][] = [[sorted[0]]];
  for (let i = 1; i < sorted.length; i++) {
    const g = groups[groups.length - 1];
    if (sorted[i] - g[g.length - 1] <= maxGap) g.push(sorted[i]);
    else groups.push([sorted[i]]);
  }
  return groups.map(g => g.reduce((s, v) => s + v, 0) / g.length);
}

export function detectTableGrid(
  data: Uint8ClampedArray,
  cw: number,
  ch: number,
  pageW: number,
  pageH: number
): DetectedGrid | null {
  if (cw < 100 || ch < 100) return null;

  const { darkThresh } = computePaperAndDarkThreshold(data);
  const isDark = (px: number, py: number) => {
    const idx = (py * cw + px) * 4;
    return 0.299 * data[idx] + 0.587 * data[idx + 1] + 0.114 * data[idx + 2] < darkThresh;
  };

  // 1) หาเส้นแนวนอนยาว (>= 42% ของความกว้างหน้า) พร้อมเผื่อความเอียงตกค้าง ±2px
  const minRunH = Math.round(cw * 0.42);
  const marginX = Math.round(cw * 0.02);
  const hLineCandidates: Array<{ y: number; x0: number; x1: number }> = [];

  for (let py = Math.round(ch * 0.04); py < Math.round(ch * 0.97); py++) {
    let run = 0;
    let bestRun = 0;
    let runStart = marginX;
    let bestStart = marginX;
    let bestEnd = marginX;
    let gap = 0;
    for (let px = marginX; px < cw - marginX; px++) {
      let dark = isDark(px, py);
      if (!dark && py > 0) dark = isDark(px, py - 1);
      if (!dark && py + 1 < ch) dark = isDark(px, py + 1);
      if (!dark && py > 1) dark = isDark(px, py - 2);
      if (!dark && py + 2 < ch) dark = isDark(px, py + 2);
      if (dark) {
        if (run === 0) runStart = px;
        run += 1 + gap;
        gap = 0;
        if (run > bestRun) {
          bestRun = run;
          bestStart = runStart;
          bestEnd = px;
        }
      } else {
        gap++;
        if (gap > 6) {
          run = 0;
          gap = 0;
        }
      }
    }
    if (bestRun >= minRunH) {
      hLineCandidates.push({ y: py, x0: bestStart, x1: bestEnd });
    }
  }

  if (hLineCandidates.length < 3) return null;

  const hLinesPx = clusterCoords(hLineCandidates.map(h => h.y), Math.max(6, Math.round(ch * 0.007)));
  if (hLinesPx.length < 3) return null;

  const tableTopPx = Math.round(hLinesPx[0]);
  const tableBotPx = Math.round(hLinesPx[hLinesPx.length - 1]);
  const tableHeightPx = tableBotPx - tableTopPx;
  if (tableHeightPx < ch * 0.08) return null;

  const x0s = hLineCandidates.map(h => h.x0).sort((a, b) => a - b);
  const x1s = hLineCandidates.map(h => h.x1).sort((a, b) => a - b);
  const tableLeftPx = x0s[Math.floor(x0s.length * 0.25)];
  const tableRightPx = x1s[Math.floor(x1s.length * 0.75)];
  if (tableRightPx - tableLeftPx < cw * 0.35) return null;

  // 2) หาเส้นแนวตั้งภายในช่วง [tableTopPx .. tableBotPx]
  const vCandidates: number[] = [];
  for (let px = Math.max(0, tableLeftPx - 8); px <= Math.min(cw - 1, tableRightPx + 8); px++) {
    let darkFull = 0;
    let totalFull = 0;
    for (let py = tableTopPx; py <= tableBotPx; py += 2) {
      let dark = isDark(px, py);
      if (!dark && px > 0) dark = isDark(px - 1, py);
      if (!dark && px + 1 < cw) dark = isDark(px + 1, py);
      if (!dark && px > 1) dark = isDark(px - 2, py);
      if (!dark && px + 2 < cw) dark = isDark(px + 2, py);
      totalFull++;
      if (dark) darkFull++;
    }
    if (totalFull > 0 && darkFull / totalFull >= 0.45) {
      vCandidates.push(px);
    }
  }

  const vLinesPx = clusterCoords(vCandidates, Math.max(7, Math.round(cw * 0.009)));
  if (vLinesPx.length === 0 || vLinesPx[0] - tableLeftPx > cw * 0.025) vLinesPx.unshift(tableLeftPx);
  if (tableRightPx - vLinesPx[vLinesPx.length - 1] > cw * 0.025) vLinesPx.push(tableRightPx);
  if (vLinesPx.length < 3) return null;

  // 3) ตรวจหาหัวตาราง 2 ชั้น (เช่น "ใบกำกับภาษี" ผสานคอลัมน์ "ว.ด.ป" + "เล่มที่/เลขที่")
  // โดยเช็กว่าเส้นแนวตั้ง vLinesPx[i] หายไปในช่วงครึ่งบนของแถวที่ 0 (hLinesPx[0]..hLinesPx[1]) หรือไม่
  const subHeaderDividers: number[] = [];
  let subHeaderYPx: number | null = null;
  const row0Top = Math.round(hLinesPx[0]);
  const row0Bot = Math.round(hLinesPx[1]);
  const row0H = row0Bot - row0Top;
  const medDataRowH = hLinesPx.length >= 3
    ? hLinesPx.slice(2).map((y, i) => y - hLinesPx[i + 1]).sort((a, b) => a - b)[Math.floor((hLinesPx.length - 2) / 2)] || row0H
    : row0H;

  if (row0H >= medDataRowH * 1.25 && row0H >= 20) {
    const topEnd = row0Top + Math.round(row0H * 0.42);
    const botStart = row0Top + Math.round(row0H * 0.58);
    for (let i = 1; i < vLinesPx.length - 1; i++) {
      const vx = Math.round(vLinesPx[i]);
      let topDark = 0, topTot = 0, botDark = 0, botTot = 0;
      for (let py = row0Top + 3; py <= topEnd; py++) {
        topTot++;
        if (isDark(vx, py) || (vx > 0 && isDark(vx - 1, py)) || (vx + 1 < cw && isDark(vx + 1, py))) topDark++;
      }
      for (let py = botStart; py <= row0Bot - 3; py++) {
        botTot++;
        if (isDark(vx, py) || (vx > 0 && isDark(vx - 1, py)) || (vx + 1 < cw && isDark(vx + 1, py))) botDark++;
      }
      const topR = topTot > 0 ? topDark / topTot : 0;
      const botR = botTot > 0 ? botDark / botTot : 0;
      if (topR < 0.28 && botR >= 0.5) {
        subHeaderDividers.push(i);
      }
    }

    // หาเส้นแบ่งแนวนอนย่อยภายในแถวที่ 0 เฉพาะช่วงคอลัมน์ที่ผสาน (เช่น ใต้คำว่า "ใบกำกับภาษี")
    if (subHeaderDividers.length > 0) {
      const divIdx = subHeaderDividers[0];
      const spanX0 = Math.round(vLinesPx[divIdx - 1]) + 4;
      const spanX1 = Math.round(vLinesPx[divIdx + 1]) - 4;
      const spanW = spanX1 - spanX0;
      if (spanW > 20) {
        let bestY = -1;
        let bestRatio = 0;
        for (let py = row0Top + Math.round(row0H * 0.28); py <= row0Bot - Math.round(row0H * 0.25); py++) {
          let dark = 0;
          for (let px = spanX0; px <= spanX1; px++) {
            if (isDark(px, py) || isDark(px, py - 1) || isDark(px, py + 1)) dark++;
          }
          const r = dark / spanW;
          if (r > bestRatio) {
            bestRatio = r;
            bestY = py;
          }
        }
        if (bestRatio >= 0.65 && bestY > 0) {
          subHeaderYPx = bestY;
        } else {
          subHeaderYPx = Math.round((row0Top + row0Bot) / 2);
        }
      }
    }
  }

  const pxToPtX = pageW / cw;
  const pxToPtY = pageH / ch;

  return {
    hLinesPx,
    vLinesPx,
    hLines: hLinesPx.map(y => y * pxToPtY),
    vLines: vLinesPx.map(x => x * pxToPtX),
    subHeaderDividers,
    subHeaderYPx,
    subHeaderY: subHeaderYPx !== null ? subHeaderYPx * pxToPtY : null,
  };
}

// ---------------------------------------------------------------------------
// 3. Token Extraction + Ruling-Line-Free Column-Strip OCR
// ---------------------------------------------------------------------------

function joinTokensClean(tokens: TextToken[]): string {
  if (tokens.length === 0) return '';
  const sorted = [...tokens].sort((a, b) => {
    const dy = (a.y0 + a.y1) / 2 - (b.y0 + b.y1) / 2;
    const minH = Math.min(a.y1 - a.y0, b.y1 - b.y0);
    if (Math.abs(dy) > Math.max(4, minH * 0.55)) return dy;
    return a.x0 - b.x0;
  });

  let out = sorted[0].text;
  for (let i = 1; i < sorted.length; i++) {
    const prev = sorted[i - 1];
    const cur = sorted[i];
    const dy = Math.abs((cur.y0 + cur.y1) / 2 - (prev.y0 + prev.y1) / 2);
    const medH = Math.max(6, (prev.size + cur.size) / 2);
    if (dy > medH * 0.6) {
      out += ' ' + cur.text;
      continue;
    }
    const gap = cur.x0 - prev.x1;
    const prevThai = /[\u0E00-\u0E7F]$/.test(prev.text);
    const curThai = /^[\u0E00-\u0E7F]/.test(cur.text);
    const needSpace = prevThai && curThai ? gap >= Math.max(3.2, medH * 0.34) : gap >= Math.max(1.0, medH * 0.12);
    out += (needSpace ? ' ' : '') + cur.text;
  }
  return out.replace(/\s+/g, ' ').trim();
}

function groupTokensIntoTextLines(tokens: TextToken[]): string[] {
  if (tokens.length === 0) return [];
  const sorted = [...tokens].sort((a, b) => (a.y0 + a.y1) / 2 - (b.y0 + b.y1) / 2 || a.x0 - b.x0);
  const rows: TextToken[][] = [];
  for (const tk of sorted) {
    const cy = (tk.y0 + tk.y1) / 2;
    let matched: TextToken[] | null = null;
    for (let i = rows.length - 1; i >= Math.max(0, rows.length - 4); i--) {
      const r = rows[i];
      const ry = r.reduce((s, k) => s + (k.y0 + k.y1) / 2, 0) / r.length;
      const rh = Math.max(6, r.reduce((s, k) => s + (k.y1 - k.y0), 0) / r.length);
      if (Math.abs(cy - ry) <= Math.max(4.5, rh * 0.55)) {
        matched = r;
        break;
      }
    }
    if (matched) matched.push(tk);
    else rows.push([tk]);
  }
  return rows.map(r => joinTokensClean(r)).filter(Boolean);
}

function normalizeCellText(raw: string): string {
  let s = raw.replace(/\s+/g, ' ').trim();
  // ลบเส้นขอบที่อาจหลุดติดขอบซ้าย/ขวา
  s = s.replace(/^[|_[\]]+\s*/, '').replace(/\s*[|_[\]]+$/, '').trim();
  s = s.replace(/(\d)\s*,\s*(\d{3})/g, '$1,$2');
  s = s.replace(/(\d)\s*\.\s*(\d{2})$/g, '$1.$2');
  return s;
}

/** ซ่อมแซมข้อผิดพลาด OCR เล็กน้อยเฉพาะคอลัมน์ตัวเลขเงิน / วันที่ / ลำดับ */
function polishExtractedColumns(tableHeaders: string[][], dataRows: string[][]): void {
  if (dataRows.length === 0) return;
  const numCols = Math.max(...dataRows.map(r => r.length), ...tableHeaders.map(r => r.length));
  const headers = Array.from({ length: numCols }, (_, c) =>
    tableHeaders.map(hr => hr[c] || '').join(' ').trim()
  );

  for (let c = 0; c < numCols; c++) {
    const hdr = headers[c];
    const isDateHint = /ว\.ด\.ป|วันที่|date/i.test(hdr);
    const isMoneyHint = /มูลค่า|จำนวนเงิน|ภาษี|ยอด|ราคา|บาท|เดบิต|เครดิต|amount|vat|tax|total|balance/i.test(hdr);
    const isIndexHint = c === 0 && /ลำดับ|ที่|no\.?/i.test(hdr);

    // นับเซลล์ที่มีลักษณะตัวเลข/วันที่
    let digitLike = 0;
    let dateLike = 0;
    let nonEmpty = 0;
    for (const r of dataRows) {
      const v = (r[c] || '').trim();
      if (!v) continue;
      nonEmpty++;
      if (/\d{1,2}\s*[\/\-]\s*\d{1,2}\s*[\/\-]\s*\d{2,4}/.test(v)) dateLike++;
      if (/^[\d,.\-\sOoIl|]+$/.test(v) && /\d/.test(v)) digitLike++;
    }

    if (isDateHint || (nonEmpty > 0 && dateLike / nonEmpty >= 0.6)) {
      for (const r of dataRows) {
        if (!r[c]) continue;
        r[c] = r[c].replace(/\s*\/\s*/g, '/').replace(/[Oo]/g, '0').replace(/[lI|]/g, '1').trim();
      }
    } else if (isIndexHint) {
      for (const r of dataRows) {
        if (!r[c]) continue;
        const fixed = r[c].replace(/[Oo]/g, '0').replace(/[lI|]/g, '1').replace(/[^\d]/g, '');
        if (fixed) r[c] = fixed;
      }
    } else if (isMoneyHint || (nonEmpty >= 3 && digitLike / nonEmpty >= 0.65 && !/เลขที่|รหัส|code|id/i.test(hdr))) {
      for (const r of dataRows) {
        if (!r[c]) continue;
        let v = r[c].trim();
        if (!/\d/.test(v)) continue;
        v = v.replace(/[Oo]/g, '0').replace(/[lI|]/g, '1').replace(/\s+/g, '');
        // แก้จุดหลักพันที่ OCR อ่านเป็นจุดแทนคอมม่า เช่น 216.642.86 → 216,642.86
        const parts = v.split('.');
        if (parts.length > 2) {
          v = parts.slice(0, -1).join(',') + '.' + parts[parts.length - 1];
        }
        // ลบอักขระขยะรอบตัวเลข
        v = v.replace(/^[^-\d]+/, '').replace(/[^\d]+$/, '');
        if (v) r[c] = v;
      }
    }
  }
}

function extractWordsFromTesseract(res: any): TextToken[] {
  const tokens: TextToken[] = [];
  if (!res?.data) return tokens;
  const pushWord = (wd: any) => {
    const txt = String(wd?.text || '').replace(/\s+/g, ' ').trim();
    const b = wd?.bbox;
    if (!txt || !b || b.x1 <= b.x0 || b.y1 <= b.y0) return;
    const h = b.y1 - b.y0;
    if (h < 4) return;
    if (typeof wd.confidence === 'number' && wd.confidence < 25 && txt.length <= 2 && /^[|_~`'".,;:\-\\/+*=]+$/.test(txt)) return;
    tokens.push({ text: txt, x0: b.x0, y0: b.y0, x1: b.x1, y1: b.y1, size: h });
  };
  if (Array.isArray(res.data.blocks)) {
    for (const block of res.data.blocks) {
      for (const para of block?.paragraphs || []) {
        for (const line of para?.lines || []) {
          if (Array.isArray(line?.words) && line.words.length > 0) {
            for (const wd of line.words) pushWord(wd);
          } else {
            pushWord(line);
          }
        }
      }
    }
  } else if (Array.isArray(res.data.words)) {
    for (const wd of res.data.words) pushWord(wd);
  }
  return tokens;
}

function cropCleanCanvas(
  src: HTMLCanvasElement,
  x0: number,
  y0: number,
  x1: number,
  y1: number,
  pad = 20,
  scaleUp = 1
): { canvas: HTMLCanvasElement; hasInk: boolean } {
  const sx0 = Math.max(0, Math.floor(x0));
  const sy0 = Math.max(0, Math.floor(y0));
  const sx1 = Math.min(src.width, Math.ceil(x1));
  const sy1 = Math.min(src.height, Math.ceil(y1));
  const sw = Math.max(1, sx1 - sx0);
  const sh = Math.max(1, sy1 - sy0);

  const dw = Math.max(1, Math.round(sw * scaleUp));
  const dh = Math.max(1, Math.round(sh * scaleUp));
  const out = document.createElement('canvas');
  out.width = dw + pad * 2;
  out.height = dh + pad * 2;
  const ctx = out.getContext('2d', { willReadFrequently: true })!;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, out.width, out.height);
  ctx.drawImage(src, sx0, sy0, sw, sh, pad, pad, dw, dh);

  // เช็กว่ามีหมึกจริงในบริเวณภาพหรือไม่
  const d = ctx.getImageData(pad, pad, dw, dh).data;
  let dark = 0;
  let total = 0;
  for (let i = 0; i < d.length; i += 4 * 4) {
    total++;
    if (d[i] < 190) dark++;
  }
  return { canvas: out, hasInk: total > 0 && dark / total >= 0.004 };
}

/**
 * ตรวจสอบว่าหน้า PDF นี้มีเฉพาะข้อความล่องหน (renderMode === 3 / 7) จากเลเยอร์ OCR เก่าของเครื่องสแกนหรือไม่
 * เพราะไฟล์สแกนจากเครื่องถ่ายเอกสารมักฝังเลเยอร์ 3 Tr ที่อ่านตารางเพี้ยน (เช่น "แพทรแทร", "IE Ee Te")
 * ซึ่งถ้าข้ามเลเยอร์เสียนี้แล้วไปรัน Deskew + Column-Strip OCR ของเราจะได้ข้อมูลที่ถูกต้องกว่ามาก
 */
async function detectPageTextVisibility(
  page: any,
  pdfjsInstance: any,
  tc: any
): Promise<{ visibleOps: number; invisibleOps: number; isInvisibleOcrLayer: boolean }> {
  let visibleOps = 0;
  let invisibleOps = 0;
  try {
    const OPS = pdfjsInstance?.OPS;
    const opList = await page.getOperatorList();
    if (OPS && opList?.fnArray && opList?.argsArray) {
      let renderMode = 0;
      const modeStack: number[] = [];
      const showOps = new Set([
        OPS.showText,
        OPS.showSpacedText,
        OPS.nextLineShowText,
        OPS.nextLineSetSpacingShowText,
      ].filter(v => typeof v === 'number'));

      const imgOps = new Set([
        OPS.paintImageXObject,
        OPS.paintJpegXObject,
        OPS.paintInlineImageXObject,
        OPS.paintImageMaskXObject,
      ].filter(v => typeof v === 'number'));
      let lastTextOpIdx = -1;
      let lastImgOpIdx = -1;
      let imgOpCount = 0;

      for (let i = 0; i < opList.fnArray.length; i++) {
        const fn = opList.fnArray[i];
        if (fn === OPS.save) {
          modeStack.push(renderMode);
        } else if (fn === OPS.restore) {
          renderMode = modeStack.length > 0 ? modeStack.pop()! : 0;
        } else if (fn === OPS.setTextRenderingMode) {
          const arg = opList.argsArray[i];
          renderMode = Array.isArray(arg) ? Number(arg[0] ?? 0) : Number(arg ?? 0);
        } else if (showOps.has(fn)) {
          lastTextOpIdx = i;
          if (renderMode === 3 || renderMode === 7) invisibleOps++;
          else visibleOps++;
        } else if (imgOps.has(fn)) {
          lastImgOpIdx = i;
          imgOpCount++;
        }
      }
      // หากข้อความทั้งหมดถูกวาดไว้ "ใต้ภาพสแกน" (ไม่มีข้อความใดวาดทับบนภาพเลย และมีภาพใหญ่ทับอยู่ด้านบน)
      if (visibleOps > 0 && imgOpCount === 1 && lastTextOpIdx >= 0 && lastTextOpIdx < lastImgOpIdx) {
        invisibleOps += visibleOps;
        visibleOps = 0;
      }
    }
  } catch {
    // fallback to font style heuristic below
  }

  // เช็กเสริม: ฟอนต์ GlyphLessFont ที่เครื่องสแกนใช้สร้างเลเยอร์ OCR ซ่อนตัว
  const styles = (tc?.styles || {}) as Record<string, { fontFamily?: string }>;
  const items = (tc?.items || []) as any[];
  let glyphLessCount = 0;
  let nonEmptyItems = 0;
  for (const it of items) {
    if (!it || typeof it.str !== 'string' || !it.str.trim()) continue;
    nonEmptyItems++;
    const fk = String(it.fontName || '');
    const ff = String(styles[fk]?.fontFamily || '');
    if (/glyphless/i.test(fk) || /glyphless/i.test(ff)) glyphLessCount++;
  }

  const isInvisibleOcrLayer =
    (invisibleOps > 0 && visibleOps === 0) ||
    (invisibleOps > 10 && invisibleOps >= visibleOps * 4) ||
    (nonEmptyItems > 0 && glyphLessCount / nonEmptyItems >= 0.7);

  return { visibleOps, invisibleOps, isInvisibleOcrLayer };
}

/**
 * อ่านตารางแบบมีเส้นกริดด้วย OCR โดย "ตัดเส้นตารางสีดำออกทั้งหมด" และส่ง OCR แยกทีละคอลัมน์ (Column-Strip PSM 6)
 * พร้อมเลือกเอนจินให้เหมาะกับประเภทคอลัมน์ (eng+ตัวเลข สำหรับลำดับ/วันที่/เลขที่/จำนวนเงิน และ tha+eng สำหรับชื่อรายการ)
 */
async function ocrBorderedTable(
  cleanPageCanvas: HTMLCanvasElement,
  grid: DetectedGrid,
  thaEngWorker: any,
  engWorker: any | null,
  onProgress?: (msg: string) => void,
  pageLabel = ''
): Promise<{
  docHeaders: string[];
  tableHeaders: string[][];
  dataRows: string[][];
  hasExplicitTotalRow: boolean;
  totalLabel: string;
  headerMerges: Array<{ r0: number; c0: number; r1: number; c1: number }>;
}> {
  const cw = cleanPageCanvas.width;
  const numRows = grid.hLinesPx.length - 1;
  const numCols = grid.vLinesPx.length - 1;
  const insetX = Math.max(4, Math.round(cw * 0.0028));
  const insetY = Math.max(4, Math.round(cleanPageCanvas.height * 0.0022));

  const runOcrWith = async (
    worker: any,
    canvas: HTMLCanvasElement,
    psm: '6' | '7',
    whitelist = ''
  ): Promise<TextToken[]> => {
    try {
      await worker.setParameters({
        tessedit_pageseg_mode: psm,
        tessedit_char_whitelist: whitelist,
      });
    } catch { /* ignore */ }
    const res: any = await Promise.race([
      worker.recognize(canvas, {}, { blocks: true }),
      new Promise<null>(resolve => setTimeout(() => resolve(null), 35000)),
    ]);
    return extractWordsFromTesseract(res);
  };

  /** ลบเส้นกรอบตกค้าง 1-3px ที่อาจติดอยู่ชิดขอบภาพที่ครอป */
  const scrubBorderArtifacts = (ctx: CanvasRenderingContext2D, x: number, y: number, w: number, h: number) => {
    if (w < 8 || h < 8) return;
    const img = ctx.getImageData(x, y, w, h);
    const d = img.data;
    // แนวนอนบน/ล่าง 3px
    for (const py of [0, 1, 2, h - 3, h - 2, h - 1]) {
      if (py < 0 || py >= h) continue;
      let dark = 0;
      for (let px = 0; px < w; px++) if (d[(py * w + px) * 4] < 160) dark++;
      if (dark / w >= 0.72) {
        for (let px = 0; px < w; px++) {
          const i = (py * w + px) * 4;
          d[i] = 255; d[i + 1] = 255; d[i + 2] = 255;
        }
      }
    }
    // แนวตั้งซ้าย/ขวา 3px
    for (const px of [0, 1, 2, w - 3, w - 2, w - 1]) {
      if (px < 0 || px >= w) continue;
      let dark = 0;
      for (let py = 0; py < h; py++) if (d[(py * w + px) * 4] < 160) dark++;
      if (dark / h >= 0.72) {
        for (let py = 0; py < h; py++) {
          const i = (py * w + px) * 4;
          d[i] = 255; d[i + 1] = 255; d[i + 2] = 255;
        }
      }
    }
    ctx.putImageData(img, x, y);
  };

  // 1) อ่านหัวเอกสารเหนือเส้นขอบบนของตาราง (ตัดขอบซ้าย/ขวา 2.5% กันเงารูเจาะกระดาษ)
  const docHeaders: string[] = [];
  if (grid.hLinesPx[0] > 30) {
    const edgeTrim = Math.round(cw * 0.025);
    const hdrCrop = cropCleanCanvas(cleanPageCanvas, edgeTrim, 4, cw - edgeTrim, grid.hLinesPx[0] - 4, 24, 1);
    if (hdrCrop.hasInk) {
      const hdrTokens = await runOcrWith(thaEngWorker, hdrCrop.canvas, '6', '');
      for (const ln of groupTokensIntoTextLines(hdrTokens)) {
        const cleaned = normalizeCellText(ln);
        if (cleaned) docHeaders.push(cleaned);
      }
    }
  }

  // 2) อ่านหัวตาราง (1 ชั้น หรือ 2 ชั้นแบบผสานเซลล์ เช่น ใบกำกับภาษี → ว.ด.ป / เล่มที่/เลขที่) ด้วย tha+eng เสมอ
  const hasTwoRowHeader = grid.subHeaderDividers.length > 0 && grid.subHeaderYPx !== null;
  const tableHeaders: string[][] = hasTwoRowHeader
    ? [new Array<string>(numCols).fill(''), new Array<string>(numCols).fill('')]
    : [new Array<string>(numCols).fill('')];
  const headerMerges: Array<{ r0: number; c0: number; r1: number; c1: number }> = [];

  if (hasTwoRowHeader && grid.subHeaderYPx !== null) {
    const mergedTopCols = new Set<number>();
    for (const divIdx of grid.subHeaderDividers) {
      const cLeft = divIdx - 1;
      const cRight = divIdx;
      if (cLeft >= 0 && cRight < numCols) {
        const topCrop = cropCleanCanvas(
          cleanPageCanvas,
          grid.vLinesPx[cLeft] + insetX,
          grid.hLinesPx[0] + insetY,
          grid.vLinesPx[cRight + 1] - insetX,
          grid.subHeaderYPx - insetY,
          18,
          1.2
        );
        if (topCrop.hasInk) {
          const tks = await runOcrWith(thaEngWorker, topCrop.canvas, '7', '');
          tableHeaders[0][cLeft] = normalizeCellText(joinTokensClean(tks));
        }
        for (const subC of [cLeft, cRight]) {
          const subCrop = cropCleanCanvas(
            cleanPageCanvas,
            grid.vLinesPx[subC] + insetX,
            grid.subHeaderYPx + insetY,
            grid.vLinesPx[subC + 1] - insetX,
            grid.hLinesPx[1] - insetY,
            18,
            1.2
          );
          if (subCrop.hasInk) {
            const tks = await runOcrWith(thaEngWorker, subCrop.canvas, '7', '');
            tableHeaders[1][subC] = normalizeCellText(joinTokensClean(tks));
          }
        }
        headerMerges.push({ r0: 0, c0: cLeft, r1: 0, c1: cRight });
        mergedTopCols.add(cLeft);
        mergedTopCols.add(cRight);
      }
    }
    for (let c = 0; c < numCols; c++) {
      if (mergedTopCols.has(c)) continue;
      const colHdrCrop = cropCleanCanvas(
        cleanPageCanvas,
        grid.vLinesPx[c] + insetX,
        grid.hLinesPx[0] + insetY,
        grid.vLinesPx[c + 1] - insetX,
        grid.hLinesPx[1] - insetY,
        18,
        1.15
      );
      if (colHdrCrop.hasInk) {
        const tks = await runOcrWith(thaEngWorker, colHdrCrop.canvas, '6', '');
        const lines = groupTokensIntoTextLines(tks).map(normalizeCellText).filter(Boolean);
        tableHeaders[0][c] = lines.join('\n');
      }
      headerMerges.push({ r0: 0, c0: c, r1: 1, c1: c });
    }
  } else {
    // หัวตาราง 1 ชั้น: อ่านแถวที่ 0 ก่อนเพื่อให้รู้ประเภทของแต่ละคอลัมน์
    for (let c = 0; c < numCols; c++) {
      const colHdrCrop = cropCleanCanvas(
        cleanPageCanvas,
        grid.vLinesPx[c] + insetX,
        grid.hLinesPx[0] + insetY,
        grid.vLinesPx[c + 1] - insetX,
        grid.hLinesPx[1] - insetY,
        18,
        1.15
      );
      if (colHdrCrop.hasInk) {
        const tks = await runOcrWith(thaEngWorker, colHdrCrop.canvas, '6', '');
        const lines = groupTokensIntoTextLines(tks).map(normalizeCellText).filter(Boolean);
        tableHeaders[0][c] = lines.join('\n');
      }
    }
  }

  // วิเคราะห์ประเภทแต่ละคอลัมน์จากชื่อหัวตารางเพื่อเลือก OCR worker + whitelist ที่แม่นยำที่สุด
  const colHeadersJoined = Array.from({ length: numCols }, (_, c) =>
    tableHeaders.map(hr => hr[c] || '').join(' ').trim()
  );

  const pickColumnOcrSpec = (c: number): { worker: any; whitelist: string } => {
    if (!engWorker) return { worker: thaEngWorker, whitelist: '' };
    const hdr = colHeadersJoined[c];
    if (c === 0 && /ลำดับ|ที่|no\.?/i.test(hdr)) {
      return { worker: engWorker, whitelist: '0123456789' };
    }
    if (/ว\.ด\.ป|date/i.test(hdr)) {
      return { worker: engWorker, whitelist: '0123456789/-.' };
    }
    if (/มูลค่า|จำนวนเงิน|ภาษี|ยอด|ราคา|บาท|เดบิต|เครดิต|amount|vat|tax|total|balance/i.test(hdr)) {
      return { worker: engWorker, whitelist: '0123456789,.-' };
    }
    if (/เล่มที่|เลขที่|invoice|doc\s*no|ref/i.test(hdr)) {
      return { worker: engWorker, whitelist: 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-/.()' };
    }
    return { worker: thaEngWorker, whitelist: '' };
  };

  // 3) อ่านข้อมูลตารางทุกแถว (เริ่มจากแถวที่ 1 เป็นต้นไป เพราะแถว 0 คือหัวตาราง) แบบแยกทีละคอลัมน์ (Column-Strip OCR)
  const startGridRow = 1;
  const gridBodyCount = Math.max(0, numRows - startGridRow);
  const cellTexts: string[][] = Array.from({ length: gridBodyCount }, () => new Array<string>(numCols).fill(''));
  const padX = 24;
  const padY = 20;
  const rowGap = 20;

  for (let c = 0; c < numCols; c++) {
    onProgress?.(`กำลังอ่านคอลัมน์ ${c + 1}/${numCols} ${pageLabel}…`);
    const colX0 = Math.floor(grid.vLinesPx[c] + insetX);
    const colX1 = Math.ceil(grid.vLinesPx[c + 1] - insetX);
    const colW = Math.max(8, colX1 - colX0);
    const { worker: colWorker, whitelist } = pickColumnOcrSpec(c);

    const slots: Array<{ gridRow: number; sy0: number; sy1: number; dstY0: number; dstY1: number; hasInk: boolean }> = [];
    let totalH = padY;
    for (let r = startGridRow; r < numRows; r++) {
      const sy0 = Math.floor(grid.hLinesPx[r] + insetY);
      const sy1 = Math.ceil(grid.hLinesPx[r + 1] - insetY);
      const sh = Math.max(6, sy1 - sy0);
      slots.push({ gridRow: r, sy0, sy1, dstY0: totalH, dstY1: totalH + sh, hasInk: false });
      totalH += sh + rowGap;
    }
    totalH += padY;

    const strip = document.createElement('canvas');
    strip.width = colW + padX * 2;
    strip.height = Math.max(40, totalH);
    const sCtx = strip.getContext('2d', { willReadFrequently: true })!;
    sCtx.fillStyle = '#FFFFFF';
    sCtx.fillRect(0, 0, strip.width, strip.height);

    for (const sl of slots) {
      const sh = sl.sy1 - sl.sy0;
      sCtx.drawImage(cleanPageCanvas, colX0, sl.sy0, colW, sh, padX, sl.dstY0, colW, sh);
      scrubBorderArtifacts(sCtx, padX, sl.dstY0, colW, sh);
      const d = sCtx.getImageData(padX, sl.dstY0, colW, sh).data;
      let dark = 0, tot = 0;
      for (let i = 0; i < d.length; i += 4 * 4) {
        tot++;
        if (d[i] < 190) dark++;
      }
      sl.hasInk = tot > 0 && dark / tot >= 0.004;
    }

    const colTokens = await runOcrWith(colWorker, strip, '6', whitelist);

    const buckets: TextToken[][] = Array.from({ length: gridBodyCount }, () => []);
    for (const tk of colTokens) {
      const cy = (tk.y0 + tk.y1) / 2;
      for (let si = 0; si < slots.length; si++) {
        const sl = slots[si];
        if (cy >= sl.dstY0 - rowGap * 0.45 && cy <= sl.dstY1 + rowGap * 0.45) {
          buckets[si].push(tk);
          break;
        }
      }
    }

    for (let si = 0; si < slots.length; si++) {
      let text = normalizeCellText(joinTokensClean(buckets[si]));
      if (!text && slots[si].hasInk) {
        const sl = slots[si];
        const cellCrop = cropCleanCanvas(cleanPageCanvas, colX0, sl.sy0, colX1, sl.sy1, 20, colW < 100 ? 1.5 : 1.15);
        const retryTokens = await runOcrWith(colWorker, cellCrop.canvas, '7', whitelist);
        text = normalizeCellText(joinTokensClean(retryTokens));
      }
      cellTexts[si][c] = text;
    }
  }

  // ตรวจแถวสุดท้ายกรณีเป็นแถว "รวม" ที่ผสานเซลล์ด้านซ้าย (เช่น ช่องลำดับว่างแต่มีตัวเลขในคอลัมน์เงิน)
  let bodyRows = cellTexts.filter(r => r.some(c => c.length > 0));
  let hasExplicitTotalRow = false;
  let totalLabel = 'รวม';

  if (bodyRows.length > 0) {
    const lastRow = bodyRows[bodyRows.length - 1];
    const lastGridRowIdx = numRows - 1;
    const looksLikeMergedTotal =
      isTotalRowText(lastRow) ||
      (!lastRow[0] && lastRow.slice(-2).some(v => parseExcelNumber(v).isDecimal));

    if (looksLikeMergedTotal && !isTotalRowText(lastRow) && numCols >= 4) {
      // ลองอ่านช่วงซ้ายของแถวสุดท้ายด้วย tha+eng เพื่อยืนยันคำว่า "รวม"
      const leftSpanCrop = cropCleanCanvas(
        cleanPageCanvas,
        grid.vLinesPx[0] + insetX,
        grid.hLinesPx[lastGridRowIdx] + insetY,
        grid.vLinesPx[numCols - 2] - insetX,
        grid.hLinesPx[lastGridRowIdx + 1] - insetY,
        18,
        1.15
      );
      if (leftSpanCrop.hasInk) {
        const tks = await runOcrWith(thaEngWorker, leftSpanCrop.canvas, '7', '');
        const labelTxt = normalizeCellText(joinTokensClean(tks));
        if (/รวม|total/i.test(labelTxt)) {
          hasExplicitTotalRow = true;
          totalLabel = labelTxt;
          bodyRows = bodyRows.slice(0, -1);
        }
      }
    } else if (isTotalRowText(lastRow)) {
      hasExplicitTotalRow = true;
      const foundLabel = lastRow.find(c => /รวม|total/i.test(c));
      if (foundLabel) totalLabel = foundLabel.trim();
      bodyRows = bodyRows.slice(0, -1);
    }
  }

  polishExtractedColumns(tableHeaders, bodyRows);

  return { docHeaders, tableHeaders, dataRows: bodyRows, hasExplicitTotalRow, totalLabel, headerMerges };
}

function reconstructTableFromGrid(
  tokens: TextToken[],
  grid: DetectedGrid
): {
  docHeaders: string[];
  tableHeaders: string[][];
  dataRows: string[][];
  hasExplicitTotalRow: boolean;
  totalLabel: string;
  headerMerges: Array<{ r0: number; c0: number; r1: number; c1: number }>;
} {
  const tableTop = grid.hLines[0];
  const tableBot = grid.hLines[grid.hLines.length - 1];
  const numRows = grid.hLines.length - 1;
  const numCols = grid.vLines.length - 1;

  const aboveTokens = tokens.filter(t => (t.y0 + t.y1) / 2 < tableTop - 2);
  const docHeaders = groupTokensIntoTextLines(aboveTokens);

  const hasTwoRowHeader = grid.subHeaderDividers.length > 0 && grid.subHeaderY !== null;
  const headerMerges: Array<{ r0: number; c0: number; r1: number; c1: number }> = [];
  const tableHeaders: string[][] = hasTwoRowHeader
    ? [new Array<string>(numCols).fill(''), new Array<string>(numCols).fill('')]
    : [new Array<string>(numCols).fill('')];

  const cellBuckets: TextToken[][][] = Array.from({ length: numRows }, () =>
    Array.from({ length: numCols }, () => [])
  );
  const topHeaderBuckets: TextToken[][] = Array.from({ length: numCols }, () => []);
  const subHeaderBuckets: TextToken[][] = Array.from({ length: numCols }, () => []);

  for (const tk of tokens) {
    const cx = (tk.x0 + tk.x1) / 2;
    const cy = (tk.y0 + tk.y1) / 2;
    if (cy < tableTop - 2 || cy > tableBot + 4) continue;

    let cIdx = -1;
    for (let c = 0; c < numCols; c++) {
      if (cx >= grid.vLines[c] - 3 && cx <= grid.vLines[c + 1] + 3) {
        cIdx = c;
        break;
      }
    }
    if (cIdx < 0) cIdx = cx < grid.vLines[0] ? 0 : numCols - 1;

    if (hasTwoRowHeader && grid.subHeaderY !== null && cy <= grid.hLines[1] + 2) {
      if (cy < grid.subHeaderY) topHeaderBuckets[cIdx].push(tk);
      else subHeaderBuckets[cIdx].push(tk);
      continue;
    }

    let rIdx = -1;
    for (let r = 0; r < numRows; r++) {
      if (cy >= grid.hLines[r] - 2 && cy <= grid.hLines[r + 1] + 2) {
        rIdx = r;
        break;
      }
    }
    if (rIdx >= 0) cellBuckets[rIdx][cIdx].push(tk);
  }

  let bodyRows: string[][];
  if (hasTwoRowHeader) {
    const mergedTopCols = new Set<number>();
    for (const divIdx of grid.subHeaderDividers) {
      const cLeft = divIdx - 1;
      const cRight = divIdx;
      if (cLeft >= 0 && cRight < numCols) {
        tableHeaders[0][cLeft] = normalizeCellText(joinTokensClean([...topHeaderBuckets[cLeft], ...topHeaderBuckets[cRight]]));
        tableHeaders[1][cLeft] = normalizeCellText(joinTokensClean(subHeaderBuckets[cLeft]));
        tableHeaders[1][cRight] = normalizeCellText(joinTokensClean(subHeaderBuckets[cRight]));
        headerMerges.push({ r0: 0, c0: cLeft, r1: 0, c1: cRight });
        mergedTopCols.add(cLeft);
        mergedTopCols.add(cRight);
      }
    }
    for (let c = 0; c < numCols; c++) {
      if (mergedTopCols.has(c)) continue;
      const t1 = normalizeCellText(joinTokensClean(topHeaderBuckets[c]));
      const t2 = normalizeCellText(joinTokensClean(subHeaderBuckets[c]));
      tableHeaders[0][c] = t1 && t2 ? `${t1}\n${t2}` : (t1 || t2);
      headerMerges.push({ r0: 0, c0: c, r1: 1, c1: c });
    }
    bodyRows = cellBuckets
      .slice(1)
      .map(row => row.map(cell => normalizeCellText(joinTokensClean(cell))))
      .filter(row => row.some(c => c.length > 0));
  } else {
    const rawRows = cellBuckets
      .map(row => row.map(cell => normalizeCellText(joinTokensClean(cell))))
      .filter(row => row.some(c => c.length > 0));
    if (rawRows.length > 0) tableHeaders[0] = rawRows[0];
    bodyRows = rawRows.slice(1);
  }

  let hasExplicitTotalRow = false;
  let totalLabel = 'รวม';
  if (bodyRows.length > 0 && isTotalRowText(bodyRows[bodyRows.length - 1])) {
    hasExplicitTotalRow = true;
    const foundLabel = bodyRows[bodyRows.length - 1].find(c => /รวม|total/i.test(c));
    if (foundLabel) totalLabel = foundLabel.trim();
    bodyRows = bodyRows.slice(0, -1);
  }

  polishExtractedColumns(tableHeaders, bodyRows);
  return { docHeaders, tableHeaders, dataRows: bodyRows, hasExplicitTotalRow, totalLabel, headerMerges };
}

function reconstructBorderlessTable(
  tokens: TextToken[],
  pageW: number
): {
  docHeaders: string[];
  tableHeaders: string[][];
  dataRows: string[][];
  hasExplicitTotalRow: boolean;
  totalLabel: string;
} {
  if (tokens.length === 0) {
    return { docHeaders: [], tableHeaders: [], dataRows: [], hasExplicitTotalRow: false, totalLabel: 'รวม' };
  }

  const sorted = [...tokens].sort((a, b) => (a.y0 + a.y1) / 2 - (b.y0 + b.y1) / 2 || a.x0 - b.x0);
  const rows: TextToken[][] = [];
  for (const tk of sorted) {
    const cy = (tk.y0 + tk.y1) / 2;
    let matched: TextToken[] | null = null;
    for (let i = rows.length - 1; i >= Math.max(0, rows.length - 4); i--) {
      const r = rows[i];
      const ry = r.reduce((s, k) => s + (k.y0 + k.y1) / 2, 0) / r.length;
      const rh = Math.max(6, r.reduce((s, k) => s + (k.y1 - k.y0), 0) / r.length);
      if (Math.abs(cy - ry) <= Math.max(4.5, rh * 0.55)) {
        matched = r;
        break;
      }
    }
    if (matched) matched.push(tk);
    else rows.push([tk]);
  }

  const splitRowChunks = (row: TextToken[]): Array<{ x0: number; x1: number; text: string }> => {
    const r = [...row].sort((a, b) => a.x0 - b.x0);
    const medH = Math.max(8, r.reduce((s, k) => s + k.size, 0) / r.length);
    const colGap = Math.max(12, medH * 1.35);
    const groups: TextToken[][] = [[r[0]]];
    for (let i = 1; i < r.length; i++) {
      const prev = groups[groups.length - 1][groups[groups.length - 1].length - 1];
      if (r[i].x0 - prev.x1 > colGap) groups.push([r[i]]);
      else groups[groups.length - 1].push(r[i]);
    }
    return groups.map(g => ({
      x0: Math.min(...g.map(k => k.x0)),
      x1: Math.max(...g.map(k => k.x1)),
      text: normalizeCellText(joinTokensClean(g)),
    })).filter(c => c.text.length > 0);
  };

  const rowChunks = rows.map(splitRowChunks).filter(r => r.length > 0);
  const firstTableIdx = rowChunks.findIndex(r => r.length >= 2);
  if (firstTableIdx < 0) {
    return {
      docHeaders: [],
      tableHeaders: [['รายการ']],
      dataRows: rowChunks.map(r => [r.map(c => c.text).join(' ')]),
      hasExplicitTotalRow: false,
      totalLabel: 'รวม',
    };
  }

  const docHeaders = rowChunks.slice(0, firstTableIdx).map(r => r.map(c => c.text).join(' '));
  const tableChunks = rowChunks.slice(firstTableIdx);

  const binSize = 4;
  const numBins = Math.ceil(pageW / binSize) + 1;
  const occ = new Uint16Array(numBins);
  for (const r of tableChunks) {
    if (r.length < 2) continue;
    for (const c of r) {
      const b0 = Math.max(0, Math.floor(c.x0 / binSize));
      const b1 = Math.min(numBins - 1, Math.floor(c.x1 / binSize));
      for (let b = b0; b <= b1; b++) occ[b]++;
    }
  }

  const colBands: Array<{ x0: number; x1: number }> = [];
  let inBand = false;
  let bStart = 0;
  for (let b = 0; b < numBins; b++) {
    if (occ[b] > 0 && !inBand) {
      inBand = true;
      bStart = b;
    } else if (occ[b] === 0 && inBand) {
      inBand = false;
      colBands.push({ x0: bStart * binSize, x1: b * binSize });
    }
  }
  if (inBand) colBands.push({ x0: bStart * binSize, x1: numBins * binSize });

  const numCols = Math.max(2, colBands.length);
  const mappedRows: string[][] = tableChunks.map(r => {
    const out = new Array<string>(numCols).fill('');
    for (const c of r) {
      const cx = (c.x0 + c.x1) / 2;
      let bestCol = 0;
      let bestDist = Infinity;
      for (let ci = 0; ci < colBands.length; ci++) {
        const band = colBands[ci];
        if (cx >= band.x0 && cx <= band.x1) {
          bestCol = ci;
          bestDist = 0;
          break;
        }
        const dist = cx < band.x0 ? band.x0 - cx : cx - band.x1;
        if (dist < bestDist) {
          bestDist = dist;
          bestCol = ci;
        }
      }
      out[bestCol] = out[bestCol] ? `${out[bestCol]} ${c.text}` : c.text;
    }
    return out;
  });

  const tableHeaders = mappedRows.length > 1 ? [mappedRows[0]] : [];
  let dataRows = mappedRows.length > 1 ? mappedRows.slice(1) : mappedRows;
  let hasExplicitTotalRow = false;
  let totalLabel = 'รวม';
  if (dataRows.length > 0 && isTotalRowText(dataRows[dataRows.length - 1])) {
    hasExplicitTotalRow = true;
    const found = dataRows[dataRows.length - 1].find(c => /รวม|total/i.test(c));
    if (found) totalLabel = found.trim();
    dataRows = dataRows.slice(0, -1);
  }

  polishExtractedColumns(tableHeaders, dataRows);
  return { docHeaders, tableHeaders, dataRows, hasExplicitTotalRow, totalLabel };
}

// ---------------------------------------------------------------------------
// 4. Styled OpenXML (.xlsx) Workbook Builder (Pure, Unit-Testable)
// ---------------------------------------------------------------------------

export async function buildStyledExcelWorkbook(
  sheets: ExtractedSheetData[],
  options: { autoSum?: boolean } = {}
): Promise<{ blob: Blob; columnTotals: PdfToExcelColumnTotal[] }> {
  const autoSum = options.autoSum !== false;
  const zip = new JSZip();

  const strings: string[] = [];
  const strMap = new Map<string, number>();
  const sId = (val: string): number => {
    const clean = String(val ?? '');
    const hit = strMap.get(clean);
    if (hit !== undefined) return hit;
    const idx = strings.length;
    strMap.set(clean, idx);
    strings.push(clean);
    return idx;
  };

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1">
    <numFmt numFmtId="164" formatCode="#,##0.00"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="14"/><name val="TH Sarabun New"/></font>
    <font><b/><sz val="16"/><name val="TH Sarabun New"/></font>
    <font><b/><sz val="14"/><name val="TH Sarabun New"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF3F0FF"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEDE9FE"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="3">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FF334155"/></left>
      <right style="thin"><color rgb="FF334155"/></right>
      <top style="thin"><color rgb="FF334155"/></top>
      <bottom style="thin"><color rgb="FF334155"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FF334155"/></left>
      <right style="thin"><color rgb="FF334155"/></right>
      <top style="thin"><color rgb="FF334155"/></top>
      <bottom style="double"><color rgb="FF334155"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="9">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

  const sheetMeta: Array<{ name: string; relId: string; path: string }> = [];
  const allTotals: PdfToExcelColumnTotal[] = [];

  sheets.forEach((sh, sIdx) => {
    const safeName = (sh.name || `Sheet${sIdx + 1}`)
      .replace(/[\\/?*[\]:]/g, ' ')
      .trim()
      .slice(0, 31) || `Sheet${sIdx + 1}`;
    const numCols = Math.max(
      1,
      ...sh.tableHeaders.map(r => r.length),
      ...sh.dataRows.map(r => r.length)
    );
    const lastColLetter = colIndexToLetter(numCols - 1);

    const rowsXml: string[] = [];
    const merges: string[] = [];
    let rowCursor = 1;

    const strCell = (r: number, c: number, text: string, style: number) =>
      `<c r="${colIndexToLetter(c)}${r}" t="s" s="${style}"><v>${sId(text)}</v></c>`;
    const numCell = (r: number, c: number, val: number, style: number) =>
      `<c r="${colIndexToLetter(c)}${r}" s="${style}"><v>${Number.isInteger(val) ? val : val.toFixed(2)}</v></c>`;
    const blankCell = (r: number, c: number, style: number) =>
      `<c r="${colIndexToLetter(c)}${r}" s="${style}"/>`;
    const formulaCell = (r: number, c: number, formula: string, cached: number, style: number) =>
      `<c r="${colIndexToLetter(c)}${r}" s="${style}"><f>${escXml(formula)}</f><v>${cached.toFixed(2)}</v></c>`;

    // 1) หัวเอกสาร (ถ้ามี)
    sh.docHeaders.forEach((line, idx) => {
      const style = idx < 2 ? 1 : 2;
      const ht = idx === 0 ? 26 : 22;
      rowsXml.push(`<row r="${rowCursor}" ht="${ht}" customHeight="1">${strCell(rowCursor, 0, line, style)}</row>`);
      if (numCols > 1) merges.push(`A${rowCursor}:${lastColLetter}${rowCursor}`);
      rowCursor++;
    });
    if (sh.docHeaders.length > 0) {
      rowsXml.push(`<row r="${rowCursor}" ht="10" customHeight="1"/>`);
      rowCursor++;
    }

    // 2) แถวหัวตาราง
    const headerStartRow = rowCursor;
    sh.tableHeaders.forEach((hdrRow, hIdx) => {
      const cells: string[] = [];
      for (let c = 0; c < numCols; c++) {
        const val = (hdrRow[c] || '').trim();
        if (val) cells.push(strCell(rowCursor, c, val, 3));
        else cells.push(blankCell(rowCursor, c, 3));
      }
      const hasMultiLine = hdrRow.some(v => v.includes('\n'));
      rowsXml.push(`<row r="${rowCursor}" ht="${hasMultiLine ? 34 : 24}" customHeight="1">${cells.join('')}</row>`);
      rowCursor++;
      if (hIdx === sh.tableHeaders.length - 1 && sh.headerMerges) {
        for (const m of sh.headerMerges) {
          merges.push(
            `${colIndexToLetter(m.c0)}${headerStartRow + m.r0}:${colIndexToLetter(m.c1)}${headerStartRow + m.r1}`
          );
        }
      }
    });
    const freezeAfterRow = rowCursor - 1;

    // 3) ตรวจจับคอลัมน์ตัวเลขเงินและคอลัมน์จัดกึ่งกลาง
    const colHeaderLabels = Array.from({ length: numCols }, (_, c) =>
      sh.tableHeaders.map(hr => hr[c] || '').join(' ').trim()
    );
    const sumCols = new Set<number>();
    const centerCols = new Set<number>();
    for (let c = 0; c < numCols; c++) {
      if (isMoneySumColumn(sh.dataRows, c, colHeaderLabels[c])) {
        sumCols.add(c);
      } else if (
        isIntegerIndexCol(sh.dataRows, c) ||
        /ลำดับ|ว\.ด\.ป|วันที่|เลขที่|เล่มที่|รหัส|no\.?|date|code/i.test(colHeaderLabels[c])
      ) {
        centerCols.add(c);
      }
    }

    // 4) แถวข้อมูล
    const dataStartRow = rowCursor;
    const colSums = new Map<number, number>();
    const colMaxLen = Array.from({ length: numCols }, (_, c) => {
      const hdrLen = Math.max(...(colHeaderLabels[c] || '').split('\n').map(l => l.length), 6);
      return hdrLen;
    });

    for (const row of sh.dataRows) {
      const cells: string[] = [];
      for (let c = 0; c < numCols; c++) {
        const raw = (row[c] || '').trim();
        if (raw.length > colMaxLen[c]) colMaxLen[c] = raw.length;
        const parsed = parseExcelNumber(raw);
        if (sumCols.has(c) && parsed.isNumber) {
          cells.push(numCell(rowCursor, c, parsed.value, 6));
          colSums.set(c, (colSums.get(c) || 0) + parsed.value);
        } else if (c === 0 && parsed.isNumber && !parsed.isDecimal) {
          cells.push(numCell(rowCursor, c, parsed.value, 4));
        } else if (raw) {
          cells.push(strCell(rowCursor, c, raw, centerCols.has(c) ? 4 : 5));
        } else {
          cells.push(blankCell(rowCursor, c, centerCols.has(c) ? 4 : 5));
        }
      }
      rowsXml.push(`<row r="${rowCursor}" ht="21" customHeight="1">${cells.join('')}</row>`);
      rowCursor++;
    }
    const dataEndRow = rowCursor - 1;

    // 5) แถวรวมพร้อมสูตร =SUM(...) อัตโนมัติ
    if ((autoSum || sh.hasExplicitTotalRow) && sumCols.size > 0 && sh.dataRows.length > 0) {
      const firstSumCol = Math.min(...Array.from(sumCols));
      const cells: string[] = [];
      for (let c = 0; c < numCols; c++) {
        if (c === 0) {
          cells.push(strCell(rowCursor, c, sh.totalLabel || 'รวม', 7));
        } else if (sumCols.has(c)) {
          const colL = colIndexToLetter(c);
          const totalVal = Math.round((colSums.get(c) || 0) * 100) / 100;
          cells.push(formulaCell(rowCursor, c, `SUM(${colL}${dataStartRow}:${colL}${dataEndRow})`, totalVal, 8));
          if (sIdx === 0) {
            allTotals.push({
              colIndex: c,
              header: colHeaderLabels[c] || `คอลัมน์ ${colL}`,
              sum: totalVal,
            });
          }
        } else {
          cells.push(blankCell(rowCursor, c, 7));
        }
      }
      if (firstSumCol > 1) {
        merges.push(`A${rowCursor}:${colIndexToLetter(firstSumCol - 1)}${rowCursor}`);
      }
      rowsXml.push(`<row r="${rowCursor}" ht="25" customHeight="1">${cells.join('')}</row>`);
      rowCursor++;
    }

    const lastRow = Math.max(1, rowCursor - 1);
    const colsXml = colMaxLen
      .map((len, idx) => {
        const w = sumCols.has(idx)
          ? Math.max(16, Math.min(24, len + 5))
          : idx === 0 && centerCols.has(0)
          ? Math.max(8, Math.min(12, len + 4))
          : Math.max(12, Math.min(54, Math.round(len * 1.15) + 4));
        return `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`;
      })
      .join('');

    const freezePaneXml = freezeAfterRow > 0
      ? `<pane ySplit="${freezeAfterRow}" topLeftCell="A${freezeAfterRow + 1}" activePane="bottomLeft" state="frozen"/>`
      : '';

    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:${lastColLetter}${lastRow}"/>
  <sheetViews>
    <sheetView${sIdx === 0 ? ' tabSelected="1"' : ''} workbookViewId="0">${freezePaneXml}</sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>${colsXml}</cols>
  <sheetData>${rowsXml.join('')}</sheetData>
  ${merges.length > 0 ? `<mergeCells count="${merges.length}">${merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>` : ''}
  <pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>
  <pageSetup paperSize="9" orientation="${numCols > 7 ? 'landscape' : 'portrait'}" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

    const path = `worksheets/sheet${sIdx + 1}.xml`;
    zip.file(`xl/${path}`, sheetXml);
    sheetMeta.push({ name: safeName, relId: `rIdSheet${sIdx + 1}`, path });
  });

  const sharedStringsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${strings
    .map(s => `<si><t xml:space="preserve">${escXml(s)}</t></si>`)
    .join('')}</sst>`;

  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  ${sheetMeta
    .map(s => `<Override PartName="/xl/${s.path}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
    .join('')}
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`
  );

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`
  );

  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${sheetMeta
    .map(s => `<Relationship Id="${s.relId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${s.path}"/>`)
    .join('')}
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdStrings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`
  );

  zip.file(
    'xl/workbook.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetMeta.map((s, i) => `<sheet name="${escXml(s.name)}" sheetId="${i + 1}" r:id="${s.relId}"/>`).join('')}
  </sheets>
</workbook>`
  );

  zip.file('xl/styles.xml', stylesXml);
  zip.file('xl/sharedStrings.xml', sharedStringsXml);

  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });

  return { blob, columnTotals: allTotals };
}

// ---------------------------------------------------------------------------
// 5. Main Entry Point: convertPdfToExcel
// ---------------------------------------------------------------------------

export async function convertPdfToExcel(
  file: File,
  pdfjsInstance: any,
  options: PdfToExcelOptions = {}
): Promise<PdfToExcelResult> {
  const sheetMode = options.sheetMode || 'merge';
  const autoSum = options.autoSum !== false;
  const onProgress = options.onProgress;

  onProgress?.('กำลังเปิดไฟล์ PDF…');
  const bytes = new Uint8Array(await file.arrayBuffer());
  const doc = await pdfjsInstance.getDocument({ data: bytes.slice() }).promise;
  const pageCount = doc.numPages as number;

  let ocrWorker: any = null;
  let engWorker: any = null;
  let ocrFailed = false;
  let usedDigital = false;
  let usedOcr = false;
  let gridDetectedPages = 0;

  const ensureOcrWorkers = async () => {
    if ((ocrWorker && engWorker) || ocrFailed) return { thaEng: ocrWorker, eng: engWorker };
    try {
      const tesseractMod: any = await import('tesseract.js');
      const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
      if (!createWorker) {
        ocrFailed = true;
        return { thaEng: null, eng: null };
      }
      if (!ocrWorker) {
        ocrWorker = await createWorker('tha+eng', 1, {
          workerPath: '/tesseract/worker.min.js',
          corePath: '/tesseract/',
          errorHandler: () => { /* suppress */ },
        });
      }
      if (!engWorker) {
        try {
          engWorker = await createWorker('eng', 1, {
            workerPath: '/tesseract/worker.min.js',
            corePath: '/tesseract/',
            errorHandler: () => { /* suppress */ },
          });
        } catch {
          engWorker = null;
        }
      }
      return { thaEng: ocrWorker, eng: engWorker };
    } catch {
      ocrFailed = true;
      return { thaEng: null, eng: null };
    }
  };

  const mulTransform = (m1: number[], m2: number[]): number[] => [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];

  const pageSheets: ExtractedSheetData[] = [];

  try {
    for (let p = 1; p <= pageCount; p++) {
      onProgress?.(`กำลังวิเคราะห์ตารางหน้า ${p}/${pageCount}…`);
      const page = await doc.getPage(p);
      const vp1 = page.getViewport({ scale: 1 });
      const pageW = vp1.width;
      const pageH = vp1.height;

      // 1) ตรวจข้อความดิจิทัลจริง (แยกเลเยอร์ OCR ซ่อนตัว renderMode === 3 ที่เครื่องสแกนฝังมาเพี้ยนๆ ออก!)
      const tc = await page.getTextContent();
      const visibility = await detectPageTextVisibility(page, pdfjsInstance, tc);
      const digitalTokens: TextToken[] = [];
      if (!visibility.isInvisibleOcrLayer) {
        for (const it of (tc.items || []) as any[]) {
          if (!it || typeof it.str !== 'string' || !it.str.trim()) continue;
          const m = Array.isArray(it.transform) && it.transform.length === 6 ? it.transform : [1, 0, 0, 1, 0, 0];
          const tx = pdfjsInstance?.Util?.transform ? pdfjsInstance.Util.transform(vp1.transform, m) : mulTransform(vp1.transform, m);
          const size = Math.max(5, Math.min(72, Math.hypot(tx[2], tx[3]) || Math.hypot(tx[0], tx[1]) || it.height || 10));
          const x0 = Math.max(0, tx[4]);
          const y1 = tx[5];
          const y0 = Math.max(0, y1 - size * 0.9);
          const w = Math.max(size * 0.4, typeof it.width === 'number' && it.width > 0 ? it.width : it.str.length * size * 0.45);
          digitalTokens.push({ text: it.str.trim(), x0, y0, x1: x0 + w, y1, size });
        }
      }

      const isDigitalPage = !visibility.isInvisibleOcrLayer && digitalTokens.length >= 6;

      // 2) เรนเดอร์หน้าเป็นภาพความละเอียดสูง + ปรับตรง (Auto-Deskew สำหรับหน้าสแกน) + หาเส้นกริดตาราง
      const renderScale = isDigitalPage
        ? Math.min(2.2, Math.max(1.5, 1600 / Math.max(1, pageW, pageH)))
        : Math.min(3.2, Math.max(2.4, 2500 / Math.max(1, pageW, pageH)));
      const vp = page.getViewport({ scale: renderScale });
      const rawCanvas = document.createElement('canvas');
      rawCanvas.width = Math.max(1, Math.ceil(vp.width));
      rawCanvas.height = Math.max(1, Math.ceil(vp.height));
      const rawCtx = rawCanvas.getContext('2d', { willReadFrequently: true });

      let workCanvas = rawCanvas;
      let grid: DetectedGrid | null = null;

      if (rawCtx) {
        rawCtx.fillStyle = '#FFFFFF';
        rawCtx.fillRect(0, 0, rawCanvas.width, rawCanvas.height);
        await page.render({ canvasContext: rawCtx, viewport: vp }).promise;

        if (!isDigitalPage) {
          // หน้าสแกน: ปรับภาพให้ตรง 0° ก่อน เพื่อจับเส้นตารางได้ครบทุกเส้นแม้ภาพเอียงเล็กน้อย
          const rawImg = rawCtx.getImageData(0, 0, rawCanvas.width, rawCanvas.height);
          const skewDeg = estimateSkewAngle(rawImg.data, rawCanvas.width, rawCanvas.height);
          workCanvas = deskewCanvasIfNeeded(rawCanvas, skewDeg);
          const wCtx = workCanvas.getContext('2d', { willReadFrequently: true })!;
          const wImg = wCtx.getImageData(0, 0, workCanvas.width, workCanvas.height);
          // ปรับกระดาษสี (เช่น สีเหลือง) ให้เป็นพื้นขาวสะอาดก่อนตรวจกริดและรัน OCR
          whitenPaperInPlace(wImg);
          wCtx.putImageData(wImg, 0, 0);
          grid = detectTableGrid(wImg.data, workCanvas.width, workCanvas.height, pageW, pageH);
        } else {
          const rawImg = rawCtx.getImageData(0, 0, rawCanvas.width, rawCanvas.height);
          grid = detectTableGrid(rawImg.data, rawCanvas.width, rawCanvas.height, pageW, pageH);
        }
        if (grid) gridDetectedPages++;
      }

      // ตรวจเพิ่มกรณีไฟล์สแกนที่ฝังเลเยอร์ OCR ซ่อนไว้ใต้ภาพ (renderMode 0 แต่ข้อความในตารางหายเกือบหมด/มีแต่ขยะ)
      let useDigitalPath = isDigitalPage;
      if (useDigitalPath && grid && grid.hLines.length >= 5 && grid.vLines.length >= 4) {
        const probe = reconstructTableFromGrid(digitalTokens, grid);
        const totalDataCells = Math.max(1, (grid.hLines.length - 2) * (grid.vLines.length - 1));
        const filledCells = probe.dataRows.reduce((s, r) => s + r.filter(c => c.trim().length > 0).length, 0);
        if (filledCells / totalDataCells < 0.35) {
          // เลเยอร์ข้อความเดิมใน PDF อ่านตารางไม่ครบ (มักเป็น OCR เก่าจากเครื่องสแกนที่ซ่อนไว้ใต้ภาพ) → ปรับตรง + รัน OCR ตารางใหม่
          useDigitalPath = false;
          if (rawCtx) {
            const rawImg = rawCtx.getImageData(0, 0, rawCanvas.width, rawCanvas.height);
            const skewDeg = estimateSkewAngle(rawImg.data, rawCanvas.width, rawCanvas.height);
            workCanvas = deskewCanvasIfNeeded(rawCanvas, skewDeg);
            const wCtx = workCanvas.getContext('2d', { willReadFrequently: true })!;
            const wImg = wCtx.getImageData(0, 0, workCanvas.width, workCanvas.height);
            whitenPaperInPlace(wImg);
            wCtx.putImageData(wImg, 0, 0);
            grid = detectTableGrid(wImg.data, workCanvas.width, workCanvas.height, pageW, pageH) || grid;
          }
        }
      }

      if (useDigitalPath) {
        usedDigital = true;
        const extracted = grid
          ? reconstructTableFromGrid(digitalTokens, grid)
          : { ...reconstructBorderlessTable(digitalTokens, pageW), headerMerges: [] };
        pageSheets.push({ name: `หน้า ${p}`, ...extracted });
      } else {
        // หน้าสแกน (หรือไฟล์สแกนที่มีเลเยอร์ OCR ซ่อนตัว renderMode === 3 ที่เพี้ยน) → รัน OCR ตารางใหม่
        const { thaEng, eng } = await ensureOcrWorkers();
        if (thaEng && grid) {
          // เส้นกริดครบ: อ่านแบบตัดเส้นตารางออก + แยกทีละคอลัมน์ (Column-Strip OCR) → แม่นยำและไม่มีอักษรขยะจากเส้นตาราง!
          usedOcr = true;
          const extracted = await ocrBorderedTable(
            workCanvas,
            grid,
            thaEng,
            eng,
            onProgress,
            `(หน้า ${p}/${pageCount})`
          );
          pageSheets.push({ name: `หน้า ${p}`, ...extracted });
        } else if (thaEng) {
          // หน้าสแกนแบบไม่มีเส้นตาราง
          onProgress?.(`กำลังอ่านข้อความ OCR หน้า ${p}/${pageCount}…`);
          try {
            await thaEng.setParameters({ tessedit_pageseg_mode: '6', tessedit_char_whitelist: '' });
          } catch { /* ignore */ }
          const res: any = await Promise.race([
            thaEng.recognize(workCanvas, {}, { blocks: true }),
            new Promise<null>(resolve => setTimeout(() => resolve(null), 45000)),
          ]);
          const sx = pageW / workCanvas.width;
          const sy = pageH / workCanvas.height;
          const ocrTokens = extractWordsFromTesseract(res).map(t => ({
            text: t.text,
            x0: t.x0 * sx,
            y0: t.y0 * sy,
            x1: t.x1 * sx,
            y1: t.y1 * sy,
            size: Math.max(7, Math.min(28, t.size * sy)),
          }));
          if (ocrTokens.length > 0) usedOcr = true;
          pageSheets.push({
            name: `หน้า ${p}`,
            ...reconstructBorderlessTable(ocrTokens, pageW),
            headerMerges: [],
          });
        } else {
          pageSheets.push({
            name: `หน้า ${p}`,
            docHeaders: [],
            tableHeaders: [['ไม่พบข้อความในหน้านี้']],
            dataRows: [],
            hasExplicitTotalRow: false,
            totalLabel: 'รวม',
            headerMerges: [],
          });
        }
      }
    }
  } finally {
    if (ocrWorker) {
      try { await ocrWorker.terminate(); } catch { /* ignore */ }
    }
    if (engWorker) {
      try { await engWorker.terminate(); } catch { /* ignore */ }
    }
    try { doc.destroy(); } catch { /* ignore */ }
  }

  // รวมตารางทุกหน้าเป็นชีตเดียว หรือแยกชีตทีละหน้า
  let finalSheets: ExtractedSheetData[];
  if (sheetMode === 'merge' && pageSheets.length > 0) {
    const first = pageSheets[0];
    const baseCols = Math.max(
      1,
      ...first.tableHeaders.map(r => r.length),
      ...first.dataRows.map(r => r.length)
    );
    const mergedRows: string[][] = [...first.dataRows];
    let hasTotal = first.hasExplicitTotalRow;
    let totalLabel = first.totalLabel;

    for (let i = 1; i < pageSheets.length; i++) {
      const sh = pageSheets[i];
      for (const r of sh.dataRows) {
        const padded = r.length >= baseCols ? r.slice(0, baseCols) : [...r, ...new Array(baseCols - r.length).fill('')];
        mergedRows.push(padded);
      }
      if (sh.hasExplicitTotalRow) {
        hasTotal = true;
        totalLabel = sh.totalLabel || totalLabel;
      }
    }

    const baseTitle = (first.docHeaders[0] || file.name.replace(/\.[^/.]+$/, '') || 'ข้อมูลตาราง').slice(0, 31);
    finalSheets = [{
      name: baseTitle,
      docHeaders: first.docHeaders,
      tableHeaders: first.tableHeaders,
      dataRows: mergedRows,
      hasExplicitTotalRow: hasTotal,
      totalLabel,
      headerMerges: first.headerMerges,
    }];
  } else {
    finalSheets = pageSheets.length > 0
      ? pageSheets
      : [{ name: 'Sheet1', docHeaders: [], tableHeaders: [['ไม่พบข้อความในเอกสาร']], dataRows: [], hasExplicitTotalRow: false, totalLabel: 'รวม' }];
  }

  onProgress?.('กำลังสร้างไฟล์ Excel (.xlsx) พร้อมจัดรูปแบบและสูตรคำนวณ…');
  const { blob, columnTotals } = await buildStyledExcelWorkbook(finalSheets, { autoSum });
  const totalDataRows = finalSheets.reduce((s, sh) => s + sh.dataRows.length, 0);
  const maxCols = Math.max(1, ...finalSheets.flatMap(sh => [...sh.tableHeaders, ...sh.dataRows].map(r => r.length)));

  return {
    blob,
    summary: {
      pageCount,
      sheetCount: finalSheets.length,
      dataRowCount: totalDataRows,
      colCount: maxCols,
      engineUsed: usedDigital && usedOcr ? 'hybrid' : usedOcr ? 'ocr' : 'digital',
      gridDetectedPages,
      columnTotals,
    },
  };
}
