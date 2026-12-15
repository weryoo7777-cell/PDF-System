/**
 * PDF → Excel (.xlsx) Smart Table Extractor & Styled OpenXML Builder
 *
 * รองรับทั้ง:
 * 1) PDF ดิจิทัลที่มี Text Layer (สกัดพิกัด X/Y จาก pdf.js แยกหัวเอกสารและคอลัมน์อัตโนมัติ)
 * 2) PDF สแกน/ภาพถ่าย (ตรวจจับเส้นกริดตารางบนภาพ + อ่านอักษร OCR ไทย+อังกฤษ อัตโนมัติ)
 *
 * ผลลัพธ์เป็นไฟล์ .xlsx มาตรฐานพร้อมใช้งานทันที:
 * - ฟอนต์ TH Sarabun New, ผสานเซลล์หัวเอกสาร/หัวตาราง, เส้นกรอบครบ, ตรึงแถวหัวตาราง (Freeze Panes)
 * - แยกตัวเลขเงินเป็นค่า Number จริงพร้อมฟอร์แมต #,##0.00 (ไม่ตัดเลข 0 นำหน้าของรหัสเอกสาร/เลขผู้เสียภาษี)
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

interface DetectedGrid {
  hLines: number[]; // พิกัด Y ในหน่วย PDF pt (เรียงจากบนลงล่าง)
  vLines: number[]; // พิกัด X ในหน่วย PDF pt (เรียงจากซ้ายไปขวา)
  /** สำหรับหัวตาราง 2 ชั้น: คอลัมน์ที่เส้นแนวตั้งเริ่มที่แถว 1 แทนแถว 0 (แสดงว่าแถว 0 ผสานคอลัมน์ติดกัน) */
  subHeaderDividers: number[];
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
  // ข้ามรหัสที่มีขีดกลาง ทับ หรือตัวอักษร
  if (/[\/\\A-Za-zก-๛:]/.test(s)) return { isNumber: false, value: 0, isDecimal: false };
  // รูปแบบตัวเลขเงิน/ทศนิยม เช่น 1,234.56 หรือ -450.00 หรือ 0.00
  const moneyMatch = /^-?\d{1,3}(,\d{3})*(\.\d{1,4})?$/.test(s) || /^-?\d+\.\d{1,4}$/.test(s);
  if (moneyMatch) {
    const cleaned = s.replace(/,/g, '');
    // ถ้าเป็นจำนวนเต็มไม่มีทศนิยมและขึ้นต้นด้วย 0 (เช่น "050645") ให้เก็บเป็น Text
    if (!cleaned.includes('.') && /^0\d+$/.test(cleaned)) {
      return { isNumber: false, value: 0, isDecimal: false };
    }
    const val = Number(cleaned);
    if (Number.isFinite(val)) {
      return { isNumber: true, value: val, isDecimal: cleaned.includes('.') };
    }
  }
  // จำนวนเต็มล้วน เช่น ลำดับ 1, 2, 58 (ไม่เกิน 6 หลักและไม่ขึ้นต้นด้วย 0)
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
  // คอลัมน์ตัวเลขเงิน: อย่างน้อย 65% เป็นตัวเลข และมีทศนิยมหรือชื่อหัวคอลัมน์เกี่ยวกับเงิน/จำนวน/ภาษี
  const headerHint = /มูลค่า|จำนวนเงิน|ภาษี|ยอด|ราคา|บาท|เดบิต|เครดิต|รวม|amount|price|vat|tax|total|debit|credit|balance/i.test(headerText);
  return numCount / nonEmpty >= 0.65 && (decCount > 0 || headerHint);
};

// ---------------------------------------------------------------------------
// 2. Visual Table Ruling-Line Detector (รองรับกระดาษขาวและกระดาษสี เช่น สีเหลือง)
// ---------------------------------------------------------------------------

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

function detectTableGrid(
  data: Uint8ClampedArray,
  cw: number,
  ch: number,
  pageW: number,
  pageH: number
): DetectedGrid | null {
  if (cw < 100 || ch < 100) return null;

  // คำนวณระดับความสว่างพื้นกระดาษ (เปอร์เซ็นไทล์ที่ 85) เพื่อให้รองรับทั้งกระดาษขาวและกระดาษสีเหลือง/เทา
  const lums: number[] = [];
  for (let i = 0; i < data.length; i += 4 * 37) {
    lums.push(0.299 * data[i] + 0.587 * data[i + 1] + 0.114 * data[i + 2]);
  }
  lums.sort((a, b) => a - b);
  const paperLum = lums[Math.floor(lums.length * 0.85)] || 245;
  const darkThresh = Math.max(95, Math.min(185, paperLum - 52));

  const isDark = (px: number, py: number) => {
    const idx = (py * cw + px) * 4;
    return 0.299 * data[idx] + 0.587 * data[idx + 1] + 0.114 * data[idx + 2] < darkThresh;
  };

  // 1) หาเส้นแนวนอนยาว (>= 42% ของความกว้างหน้า) โดยตรวจหาแถบหมึกต่อเนื่อง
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
      // ตรวจ +/-1px แนวตั้งเผื่อภาพสแกนเอียงเล็กน้อย
      const dark = isDark(px, py) || (py > 0 && isDark(px, py - 1)) || (py + 1 < ch && isDark(px, py + 1));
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
        if (gap > 4) {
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

  // รวมพิกเซลเส้นแนวนอนที่ติดกัน (ความหนาเส้น 1-6px)
  const hLinesPx = clusterCoords(hLineCandidates.map(h => h.y), Math.max(5, Math.round(ch * 0.006)));
  if (hLinesPx.length < 3) return null;

  // กรองเส้นแนวนอนหลักของตาราง (ต้องมีความกว้างและระยะห่างสม่ำเสมอ)
  const tableTopPx = Math.round(hLinesPx[0]);
  const tableBotPx = Math.round(hLinesPx[hLinesPx.length - 1]);
  const tableHeightPx = tableBotPx - tableTopPx;
  if (tableHeightPx < ch * 0.08) return null;

  // ขอบซ้าย/ขวาเฉลี่ยของตารางจากเส้นแนวนอน
  const x0s = hLineCandidates.map(h => h.x0).sort((a, b) => a - b);
  const x1s = hLineCandidates.map(h => h.x1).sort((a, b) => a - b);
  const tableLeftPx = x0s[Math.floor(x0s.length * 0.25)];
  const tableRightPx = x1s[Math.floor(x1s.length * 0.75)];
  if (tableRightPx - tableLeftPx < cw * 0.35) return null;

  // 2) หาเส้นแนวตั้งภายในช่วง [tableTopPx .. tableBotPx]
  const vFullCandidates: number[] = [];
  const vSubCandidates: number[] = [];
  const row1TopPx = hLinesPx.length >= 2 ? Math.round(hLinesPx[1]) : tableTopPx;

  for (let px = Math.max(0, tableLeftPx - 6); px <= Math.min(cw - 1, tableRightPx + 6); px++) {
    let darkFull = 0;
    let totalFull = 0;
    let darkTopBand = 0;
    let totalTopBand = 0;
    let darkBelowRow0 = 0;
    let totalBelowRow0 = 0;

    for (let py = tableTopPx; py <= tableBotPx; py += 2) {
      const dark = isDark(px, py) || (px > 0 && isDark(px - 1, py)) || (px + 1 < cw && isDark(px + 1, py));
      totalFull++;
      if (dark) darkFull++;
      if (py < row1TopPx) {
        totalTopBand++;
        if (dark) darkTopBand++;
      } else {
        totalBelowRow0++;
        if (dark) darkBelowRow0++;
      }
    }

    const fullRatio = totalFull > 0 ? darkFull / totalFull : 0;
    const belowRatio = totalBelowRow0 > 0 ? darkBelowRow0 / totalBelowRow0 : 0;
    const topRatio = totalTopBand > 0 ? darkTopBand / totalTopBand : 0;

    if (fullRatio >= 0.48) {
      vFullCandidates.push(px);
    } else if (totalBelowRow0 > 20 && belowRatio >= 0.55 && topRatio < 0.25) {
      // เส้นแนวตั้งที่เริ่มหลังแถวหัวตารางแถวแรก (เช่น เส้นแบ่ง ว.ด.ป | เล่มที่/เลขที่ ใต้หัว "ใบกำกับภาษี")
      vSubCandidates.push(px);
    }
  }

  const allVCands = [...vFullCandidates, ...vSubCandidates];
  const vLinesPx = clusterCoords(allVCands, Math.max(6, Math.round(cw * 0.008)));

  // เพิ่มขอบซ้าย/ขวาของตารางหากเส้นขอบนอกจางเกินไป
  if (vLinesPx.length === 0 || vLinesPx[0] - tableLeftPx > cw * 0.03) vLinesPx.unshift(tableLeftPx);
  if (tableRightPx - vLinesPx[vLinesPx.length - 1] > cw * 0.03) vLinesPx.push(tableRightPx);

  if (vLinesPx.length < 3) return null; // ต้องมีอย่างน้อย 2 คอลัมน์

  const subClusterPx = clusterCoords(vSubCandidates, Math.max(6, Math.round(cw * 0.008)));
  const subHeaderDividers: number[] = [];
  for (const sxPx of subClusterPx) {
    // หา index ของเส้นแนวตั้งใน vLinesPx ที่ตรงกับ subHeaderDivider
    let bestIdx = -1;
    let bestD = Infinity;
    for (let i = 1; i < vLinesPx.length - 1; i++) {
      const d = Math.abs(vLinesPx[i] - sxPx);
      if (d < bestD) {
        bestD = d;
        bestIdx = i;
      }
    }
    if (bestIdx > 0 && bestD <= Math.max(8, cw * 0.01)) {
      subHeaderDividers.push(bestIdx);
    }
  }

  const pxToPtX = pageW / cw;
  const pxToPtY = pageH / ch;

  return {
    hLines: hLinesPx.map(y => y * pxToPtY),
    vLines: vLinesPx.map(x => x * pxToPtX),
    subHeaderDividers: Array.from(new Set(subHeaderDividers)).sort((a, b) => a - b),
  };
}

// ---------------------------------------------------------------------------
// 3. Token Extraction (Digital pdf.js + Auto OCR Fallback) & Table Reconstruction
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

/** แปลงข้อความตัวเลขที่ OCR อาจอ่านผิดเล็กน้อย (เช่น "216,642. 86" → "216,642.86") */
function normalizeCellText(raw: string): string {
  let s = raw.replace(/\s+/g, ' ').trim();
  // ลบช่องว่างหลงเหลือรอบจุดทศนิยมหรือคอมม่าในตัวเลขเงิน
  s = s.replace(/(\d)\s*,\s*(\d{3})/g, '$1,$2');
  s = s.replace(/(\d)\s*\.\s*(\d{2})$/g, '$1.$2');
  return s;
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

  // แยกหัวเอกสารที่อยู่เหนือเส้นขอบบนของตาราง
  const aboveTokens = tokens.filter(t => (t.y0 + t.y1) / 2 < tableTop - 2);
  const docHeaders = groupTokensIntoTextLines(aboveTokens);

  // จัดกลุ่ม token เข้าแต่ละเซลล์ (r, c) ของตาราง
  const cellBuckets: TextToken[][][] = Array.from({ length: numRows }, () =>
    Array.from({ length: numCols }, () => [])
  );

  for (const tk of tokens) {
    const cx = (tk.x0 + tk.x1) / 2;
    const cy = (tk.y0 + tk.y1) / 2;
    if (cy < tableTop - 2 || cy > tableBot + 4) continue;

    // หาแถวที่ cy ตกลงไป
    let rIdx = -1;
    for (let r = 0; r < numRows; r++) {
      if (cy >= grid.hLines[r] - 2 && cy <= grid.hLines[r + 1] + 2) {
        rIdx = r;
        break;
      }
    }
    if (rIdx < 0) continue;

    // หาคอลัมน์ที่ cx ตกลงไป
    let cIdx = -1;
    for (let c = 0; c < numCols; c++) {
      if (cx >= grid.vLines[c] - 3 && cx <= grid.vLines[c + 1] + 3) {
        cIdx = c;
        break;
      }
    }
    if (cIdx < 0) {
      if (cx < grid.vLines[0]) cIdx = 0;
      else if (cx > grid.vLines[numCols]) cIdx = numCols - 1;
    }
    if (cIdx >= 0) cellBuckets[rIdx][cIdx].push(tk);
  }

  const rawRows: string[][] = cellBuckets
    .map(row => row.map(cell => normalizeCellText(joinTokensClean(cell))))
    .filter(row => row.some(c => c.length > 0));

  if (rawRows.length === 0) {
    return { docHeaders, tableHeaders: [], dataRows: [], hasExplicitTotalRow: false, totalLabel: 'รวม', headerMerges: [] };
  }

  // ตรวจว่าหัวตารางมี 2 ชั้นหรือไม่ (เช่น มี subHeaderDividers หรือแถวที่ 2 ไม่มีข้อมูลตัวเลข/วันที่)
  const hasTwoRowHeader =
    rawRows.length >= 3 &&
    (grid.subHeaderDividers.length > 0 ||
      (!rawRows[1].some(c => parseExcelNumber(c).isNumber) && rawRows[1].some(c => c.length > 0) && rawRows[1].filter(c => !c).length >= 1));

  const headerCount = hasTwoRowHeader ? 2 : 1;
  const tableHeaders = rawRows.slice(0, headerCount);
  let bodyRows = rawRows.slice(headerCount);

  // สร้าง merge ของหัวตาราง 2 ชั้น (เช่น ใบกำกับภาษี ผสาน B:C และคอลัมน์อื่นผสานแนวตั้ง)
  const headerMerges: Array<{ r0: number; c0: number; r1: number; c1: number }> = [];
  if (headerCount === 2) {
    const mergedTopCols = new Set<number>();
    for (const divIdx of grid.subHeaderDividers) {
      // เส้น divIdx อยู่ระหว่างคอลัมน์ divIdx-1 กับ divIdx → ผสานแถว 0 แนวนอน
      const cLeft = divIdx - 1;
      const cRight = divIdx;
      if (cLeft >= 0 && cRight < numCols) {
        // รวมข้อความหัวแถว 0 ไปไว้เซลล์ซ้าย
        const combined = `${tableHeaders[0][cLeft]} ${tableHeaders[0][cRight]}`.trim();
        tableHeaders[0][cLeft] = combined;
        tableHeaders[0][cRight] = '';
        headerMerges.push({ r0: 0, c0: cLeft, r1: 0, c1: cRight });
        mergedTopCols.add(cLeft);
        mergedTopCols.add(cRight);
      }
    }
    // คอลัมน์ที่ไม่ได้ถูกแบ่งย่อยในแถว 1 → ผสานแนวตั้ง (r0=0..r1=1) และรวมข้อความขึ้นแถว 0
    for (let c = 0; c < numCols; c++) {
      if (mergedTopCols.has(c)) continue;
      const topTxt = tableHeaders[0][c];
      const botTxt = tableHeaders[1][c];
      if (botTxt) {
        tableHeaders[0][c] = topTxt ? `${topTxt}\n${botTxt}` : botTxt;
        tableHeaders[1][c] = '';
      }
      headerMerges.push({ r0: 0, c0: c, r1: 1, c1: c });
    }
  }

  // ตรวจแถวรวมที่บรรทัดสุดท้าย
  let hasExplicitTotalRow = false;
  let totalLabel = 'รวม';
  if (bodyRows.length > 0 && isTotalRowText(bodyRows[bodyRows.length - 1])) {
    hasExplicitTotalRow = true;
    const foundLabel = bodyRows[bodyRows.length - 1].find(c => /รวม|total/i.test(c));
    if (foundLabel) totalLabel = foundLabel.trim();
    bodyRows = bodyRows.slice(0, -1);
  }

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

  // จัดกลุ่มตามบรรทัดแนวนอน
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

  // แยกแต่ละบรรทัดออกเป็นกลุ่มคอลัมน์ตามช่องว่างแนวนอน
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
  // หาบรรทัดแรกที่เป็นตาราง (มี >= 2 คอลัมน์)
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

  // หาขอบคอลัมน์จากการซ้อนทับช่วง X ของแถวในตาราง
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

  // แยกช่วงคอลัมน์ที่ต่อเนื่อง (occ > 0)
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
  let ocrFailed = false;
  let usedDigital = false;
  let usedOcr = false;
  let gridDetectedPages = 0;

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
      onProgress?.(`กำลังวิเคราะห์โครงสร้างตารางหน้า ${p}/${pageCount}…`);
      const page = await doc.getPage(p);
      const vp1 = page.getViewport({ scale: 1 });
      const pageW = vp1.width;
      const pageH = vp1.height;

      // เรนเดอร์หน้าเพื่อหาเส้นกริดตาราง (และใช้ต่อหากต้องทำ OCR หน้าสแกน)
      const renderScale = Math.min(2.8, Math.max(2.0, 2200 / Math.max(1, pageW, pageH)));
      const vp = page.getViewport({ scale: renderScale });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.ceil(vp.width));
      canvas.height = Math.max(1, Math.ceil(vp.height));
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      let grid: DetectedGrid | null = null;
      let frameData: ImageData | null = null;

      if (ctx) {
        ctx.fillStyle = '#FFFFFF';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        frameData = ctx.getImageData(0, 0, canvas.width, canvas.height);
        grid = detectTableGrid(frameData.data, canvas.width, canvas.height, pageW, pageH);
        if (grid) gridDetectedPages++;
      }

      // ชั้นที่ 1: สกัดข้อความดิจิทัลจาก pdf.js textContent
      const tc = await page.getTextContent();
      const tokens: TextToken[] = [];
      for (const it of (tc.items || []) as any[]) {
        if (!it || typeof it.str !== 'string' || !it.str.trim()) continue;
        const m = Array.isArray(it.transform) && it.transform.length === 6 ? it.transform : [1, 0, 0, 1, 0, 0];
        const tx = pdfjsInstance?.Util?.transform ? pdfjsInstance.Util.transform(vp1.transform, m) : mulTransform(vp1.transform, m);
        const size = Math.max(5, Math.min(72, Math.hypot(tx[2], tx[3]) || Math.hypot(tx[0], tx[1]) || it.height || 10));
        const x0 = Math.max(0, tx[4]);
        const y1 = tx[5];
        const y0 = Math.max(0, y1 - size * 0.9);
        const w = Math.max(size * 0.4, typeof it.width === 'number' && it.width > 0 ? it.width : it.str.length * size * 0.45);
        tokens.push({ text: it.str.trim(), x0, y0, x1: x0 + w, y1, size });
      }

      if (tokens.length >= 4) {
        usedDigital = true;
      } else if (ctx && frameData && !ocrFailed) {
        // ชั้นที่ 2: หน้าสแกน (ไม่มี Text Layer) → ปรับคอนทราสต์รองรับกระดาษสี แล้วรัน OCR ไทย+อังกฤษ
        onProgress?.(`กำลังอ่านตารางด้วย OCR (ไทย+อังกฤษ) หน้า ${p}/${pageCount}…`);
        const img = frameData.data;
        const sampleLums: number[] = [];
        for (let i = 0; i < img.length; i += 4 * 37) {
          sampleLums.push(0.299 * img[i] + 0.587 * img[i + 1] + 0.114 * img[i + 2]);
        }
        sampleLums.sort((a, b) => a - b);
        const paperLum = Math.max(190, sampleLums[Math.floor(sampleLums.length * 0.85)] || 240);
        for (let i = 0; i < img.length; i += 4) {
          const lum = 0.299 * img[i] + 0.587 * img[i + 1] + 0.114 * img[i + 2];
          const v = lum >= paperLum - 6 ? 255 : Math.max(0, Math.min(255, Math.round(255 * Math.pow(lum / paperLum, 1.45))));
          img[i] = v;
          img[i + 1] = v;
          img[i + 2] = v;
        }
        ctx.putImageData(frameData, 0, 0);

        try {
          if (!ocrWorker) {
            const tesseractMod: any = await import('tesseract.js');
            const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
            if (!createWorker) {
              ocrFailed = true;
            } else {
              ocrWorker = await createWorker('tha+eng', 1, {
                workerPath: '/tesseract/worker.min.js',
                corePath: '/tesseract/',
                errorHandler: () => { /* suppress */ },
              });
            }
          }

          if (ocrWorker) {
            const res: any = await Promise.race([
              ocrWorker.recognize(canvas, {}, { blocks: true }),
              new Promise<null>(resolve => setTimeout(() => resolve(null), 45000)),
            ]);
            if (res?.data) {
              const sx = pageW / canvas.width;
              const sy = pageH / canvas.height;
              const pushWord = (wd: any) => {
                const txt = String(wd?.text || '').replace(/\s+/g, ' ').trim();
                const b = wd?.bbox;
                if (!txt || !b || b.x1 <= b.x0 || b.y1 <= b.y0) return;
                const h = (b.y1 - b.y0) * sy;
                if (h < 3 || h > 54) return;
                if (typeof wd.confidence === 'number' && wd.confidence < 30 && txt.length <= 2 && /^[|_~`'".,;:\-\\/+*=]+$/.test(txt)) return;
                tokens.push({
                  text: txt,
                  x0: b.x0 * sx,
                  y0: b.y0 * sy,
                  x1: b.x1 * sx,
                  y1: b.y1 * sy,
                  size: Math.max(7, Math.min(28, h)),
                });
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
              if (tokens.length > 0) usedOcr = true;
            }
          }
        } catch {
          ocrFailed = true;
        }
      }

      const extracted = grid
        ? reconstructTableFromGrid(tokens, grid)
        : { ...reconstructBorderlessTable(tokens, pageW), headerMerges: [] };

      pageSheets.push({
        name: `หน้า ${p}`,
        ...extracted,
      });
    }
  } finally {
    if (ocrWorker) {
      try { await ocrWorker.terminate(); } catch { /* ignore */ }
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
        // ปรับจำนวนคอลัมน์ให้ตรงกับชีตหลัก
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
