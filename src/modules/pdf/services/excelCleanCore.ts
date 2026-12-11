/**
 * Excel Clean & Unhide Engine (.xlsx / .xlsm — Client-side OOXML via JSZip)
 *
 * ทำงานตรงกับไฟล์ XML ภายใน .xlsx โดยไม่ผ่านตัวแปลงที่ทำให้สูตรหรือสไตล์ของข้อมูลจริงหาย:
 * 1) Clear Formatting: ล้างเฉพาะรูปแบบส่วนเกิน "นอกขอบเขตตารางข้อมูล" (เซลล์ว่าง/แถวว่าง/ผสานเซลล์ว่างส่วนเกิน,
 *    สไตล์แถว-คอลัมน์ที่มีสีพื้น/เส้นขอบลามไปถึงแถว 1,048,576 และช่วง Conditional Formatting/Validation ที่ลามเกินจริง)
 *    โดยคงเส้นขอบ สีพื้นหลัง การผสานเซลล์หัวตาราง และแถวเว้นวรรคภายในตารางข้อมูลไว้ครบ 100%
 * 2) Unhide Rows: ปลดซ่อนทุกแถว (ลบ hidden="1", collapsed="1", แก้แถวความสูง 0 และ sheetFormatPr zeroHeight)
 * 3) Unhide Columns: ปลดซ่อนทุกคอลัมน์ (ลบ hidden="1", collapsed="1" และแก้คอลัมน์ความกว้าง 0)
 * 4) Unhide Sheets: แสดงชีตที่ซ่อนทั้งหมด (ลบ state="hidden" และ state="veryHidden" ใน workbook.xml)
 * 5) Clear AutoFilters: ล้างเงื่อนไขตัวกรอง (<filterColumn>) ที่ซ่อนแถวค้างอยู่ โดยคงหัวปุ่มกรองไว้
 * 6) Reset Used Range: ปรับ <dimension ref="..."/> และขอบเขต AutoFilter ให้ตรงกับข้อมูลจริง ลดพื้นที่ส่วนเกิน
 * 7) Clean Broken Defined Names: ลบชื่ออ้างอิงเสีย (#REF!) ใน workbook.xml ที่ทำให้ไฟล์ช้าหรือเกิด Name Conflict
 */
import JSZip from 'jszip';

export interface ExcelCleanOptions {
  clearFormatting: boolean;
  unhideRows: boolean;
  unhideColumns: boolean;
  unhideSheets: boolean;
  clearAutoFilters: boolean;
  resetUsedRange: boolean;
  cleanBrokenDefinedNames: boolean;
}

export const DEFAULT_EXCEL_CLEAN_OPTIONS: ExcelCleanOptions = {
  clearFormatting: true,
  unhideRows: true,
  unhideColumns: true,
  unhideSheets: true,
  clearAutoFilters: true,
  resetUsedRange: true,
  cleanBrokenDefinedNames: true,
};

export interface SheetCleanSummary {
  name: string;
  wasHidden: boolean;
  hiddenState?: string;
  oldDimension: string;
  newDimension: string;
  unhiddenRows: number;
  unhiddenCols: number;
  clearedFilters: number;
  clearedCells: number;
  removedEmptyRows: number;
  removedEmptyMerges: number;
  trimmedCfRules: number;
  dataCellCount: number;
  formulaCount: number;
}

export interface ExcelCleanResult {
  bytes: Uint8Array;
  originalSize: number;
  cleanedSize: number;
  sizeSavedPct: number;
  totalSheets: number;
  unhiddenSheets: number;
  unhiddenRows: number;
  unhiddenCols: number;
  clearedFilters: number;
  clearedCells: number;
  removedEmptyRows: number;
  removedEmptyMerges: number;
  trimmedCfRules: number;
  removedBrokenNames: number;
  sheets: SheetCleanSummary[];
}

// ============================================================================
// Cell reference & XML attribute helpers
// ============================================================================

function colLettersToIndex(letters: string): number {
  let n = 0;
  const up = letters.toUpperCase();
  for (let i = 0; i < up.length; i++) {
    n = n * 26 + (up.charCodeAt(i) - 64);
  }
  return n; // 1-based (A=1, Z=26, AA=27)
}

function colIndexToLetters(idx: number): string {
  let n = Math.max(1, Math.floor(idx));
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = /^\$?([A-Z]+)\$?(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  return { col: colLettersToIndex(m[1]), row: parseInt(m[2], 10) };
}

interface RangeRect {
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

function parseRangeRef(ref: string): RangeRect | null {
  const clean = ref.replace(/^.*!/, '').trim();
  const parts = clean.split(':');
  const a = parseCellRef(parts[0]);
  const b = parseCellRef(parts[1] ?? parts[0]);
  if (!a || !b) return null;
  return {
    r0: Math.min(a.row, b.row),
    c0: Math.min(a.col, b.col),
    r1: Math.max(a.row, b.row),
    c1: Math.max(a.col, b.col),
  };
}

function getAttr(tag: string, name: string): string | null {
  const re = new RegExp(`(?:^|\\s)${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*"([^"]*)"`);
  const m = re.exec(tag);
  return m ? m[1] : null;
}

function removeAttr(tag: string, name: string): string {
  const re = new RegExp(`\\s+${name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*"[^"]*"`, 'g');
  return tag.replace(re, '');
}

function setAttr(tag: string, name: string, value: string): string {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const re = new RegExp(`(\\s+${escaped}\\s*=\\s*)"[^"]*"`);
  if (re.test(tag)) return tag.replace(re, (_, prefix: string) => `${prefix}"${value}"`);
  return tag.replace(/(\s*\/?>)$/, (_, end: string) => ` ${name}="${value}"${end}`);
}

function decodeXmlEntities(s: string): string {
  return s
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCharCode(parseInt(d, 10)))
    .replace(/&amp;/g, '&');
}

function resolveZipTarget(baseDir: string, target: string): string {
  const t = target.replace(/\\/g, '/');
  if (t.startsWith('/')) return t.slice(1);
  const parts = (baseDir ? `${baseDir}/${t}` : t).split('/');
  const stack: string[] = [];
  for (const p of parts) {
    if (!p || p === '.') continue;
    if (p === '..') stack.pop();
    else stack.push(p);
  }
  return stack.join('/');
}

/** ตรวจสอบว่าเนื้อหาภายในแท็ก <c>...</c> มีข้อมูลจริงหรือสูตรคำนวณหรือไม่ */
function inspectCellContent(inner: string): { hasData: boolean; hasFormula: boolean } {
  if (!inner) return { hasData: false, hasFormula: false };
  const hasFormula = /<(?:\w+:)?f(?:\s|>|\/)/.test(inner);
  if (hasFormula) return { hasData: true, hasFormula: true };
  // <v>...</v> ที่มีค่าอยู่ข้างใน (ไม่นับ <v/> หรือ <v></v> เปล่า)
  const vMatch = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/.exec(inner);
  if (vMatch && vMatch[1].length > 0) return { hasData: true, hasFormula: false };
  // <is>...</is> (inline string) ที่มีข้อความใน <t>
  const isMatch = /<(?:\w+:)?is(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?is>/.exec(inner);
  if (isMatch) {
    const tMatches = [...isMatch[1].matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)];
    if (tMatches.some(m => m[1].length > 0)) return { hasData: true, hasFormula: false };
  }
  return { hasData: false, hasFormula: false };
}

// ============================================================================
// styles.xml analyzer — ตรวจว่า style index ใดมีเส้นขอบ (border) หรือสีพื้นหลัง (fill)
// ============================================================================

/**
 * คืน Set ของ cellXfs index (เป็น string เช่น "421") ที่มี border หรือ fill มองเห็นได้
 * ใช้ตัดสินใจว่า <col style="..."> / <row s="..."> ใดที่ทำให้สี/เส้นลามไปถึงแถว 1,048,576 หรือคอลัมน์ XFD
 * ส่วน style ที่มีเฉพาะฟอนต์/รูปแบบตัวเลข (ไม่มี fill/border) จะยังคงไว้ได้โดยไม่ทำให้ไฟล์บวมหรือสีเพี้ยน
 */
function parseVisualXfSet(stylesXml: string | null): Set<string> {
  const visualXfs = new Set<string>();
  if (!stylesXml) return visualXfs;

  const fillsHasVisual: boolean[] = [];
  const fillsBlock = /<fills\b[^>]*>([\s\S]*?)<\/fills>/.exec(stylesXml);
  if (fillsBlock) {
    for (const fm of fillsBlock[1].matchAll(/<fill\b[^>]*>([\s\S]*?)<\/fill>|<fill\b[^>]*\/>/g)) {
      const inner = fm[1] ?? '';
      let hasVis = false;
      if (/<gradientFill\b/.test(inner)) {
        hasVis = true;
      } else {
        const pf = /<patternFill\b[^>]*>/.exec(inner);
        if (pf) {
          const pt = (getAttr(pf[0], 'patternType') || 'none').toLowerCase();
          if (pt !== 'none' && pt !== 'gray125') hasVis = true;
        }
      }
      fillsHasVisual.push(hasVis);
    }
  }

  const bordersHasVisual: boolean[] = [];
  const bordersBlock = /<borders\b[^>]*>([\s\S]*?)<\/borders>/.exec(stylesXml);
  if (bordersBlock) {
    for (const bm of bordersBlock[1].matchAll(/<border\b[^>]*>([\s\S]*?)<\/border>|<border\b[^>]*\/>/g)) {
      const inner = bm[1] ?? '';
      // มีเส้นขอบเมื่อแท็ก <left|right|top|bottom|diagonal> มี style="..." ที่ไม่ว่างและไม่ใช่ none
      let hasVis = false;
      for (const sm of inner.matchAll(/<(?:left|right|top|bottom|diagonal)\b[^>]*>/g)) {
        const st = getAttr(sm[0], 'style');
        if (st && st.toLowerCase() !== 'none') {
          hasVis = true;
          break;
        }
      }
      bordersHasVisual.push(hasVis);
    }
  }

  const xfsBlock = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(stylesXml);
  if (xfsBlock) {
    let idx = 0;
    for (const xm of xfsBlock[1].matchAll(/<xf\b[^>]*?(?:\/>|>[\s\S]*?<\/xf>)/g)) {
      const openTag = xm[0].slice(0, xm[0].indexOf('>') + 1);
      const fId = parseInt(getAttr(openTag, 'fillId') || '0', 10);
      const bId = parseInt(getAttr(openTag, 'borderId') || '0', 10);
      if ((fillsHasVisual[fId] ?? false) || (bordersHasVisual[bId] ?? false)) {
        visualXfs.add(String(idx));
      }
      idx++;
    }
  }

  return visualXfs;
}

// ============================================================================
// sqref clamping helper (สำหรับ Conditional Formatting และ Data Validation)
// ============================================================================

/**
 * ตัดช่วง sqref ที่ลามเกินขอบเขตข้อมูลจริงอย่างมาก (เช่น B$1:B$1048576 → B$1:B$96)
 * คงช่วงปกติภายในตารางหรือเผื่อเติมข้อมูลใกล้ๆ ไว้ครบถ้วน
 */
function clampSqrefString(
  sqref: string,
  maxRow: number,
  maxCol: number
): { value: string; changed: boolean } {
  const tokens = sqref.trim().split(/\s+/).filter(Boolean);
  if (tokens.length === 0) return { value: sqref, changed: false };

  // ถ้าชีตว่างสนิท ล้างช่วงทั้งหมด
  if (maxRow <= 0 || maxCol <= 0) {
    return { value: '', changed: true };
  }

  const rowExcessThreshold = Math.max(maxRow + 50, 1000);
  const colExcessThreshold = Math.max(maxCol + 20, 200);

  let changed = false;
  const kept: string[] = [];

  for (const tok of tokens) {
    // รูปแบบ whole-column เช่น B:B หรือ $B:$D
    const colOnly = /^(\$?)([A-Z]+):(\$?)([A-Z]+)$/i.exec(tok);
    if (colOnly) {
      const c0 = colLettersToIndex(colOnly[2]);
      const c1 = colLettersToIndex(colOnly[4]);
      const minC = Math.min(c0, c1);
      const maxC = Math.max(c0, c1);
      if (minC > maxCol) {
        changed = true;
        continue;
      }
      const clampedC1 = Math.min(maxC, maxCol);
      kept.push(`${colOnly[1]}${colIndexToLetters(minC)}1:${colOnly[3]}${colIndexToLetters(clampedC1)}${maxRow}`);
      changed = true;
      continue;
    }

    // รูปแบบ whole-row เช่น 1:1048576
    const rowOnly = /^(\$?)(\d+):(\$?)(\d+)$/.exec(tok);
    if (rowOnly) {
      const r0 = parseInt(rowOnly[2], 10);
      const r1 = parseInt(rowOnly[4], 10);
      const minR = Math.min(r0, r1);
      const maxR = Math.max(r0, r1);
      if (minR > maxRow) {
        changed = true;
        continue;
      }
      const clampedR1 = Math.min(maxR, maxRow);
      kept.push(`A${rowOnly[1]}${minR}:${colIndexToLetters(maxCol)}${rowOnly[3]}${clampedR1}`);
      changed = true;
      continue;
    }

    // รูปแบบ cell หรือ cell:cell พร้อม optional $
    const m = /^(\$?)([A-Z]+)(\$?)(\d+)(?::(\$?)([A-Z]+)(\$?)(\d+))?$/i.exec(tok);
    if (!m) {
      kept.push(tok);
      continue;
    }

    const c0Dollar = m[1], c0Let = m[2].toUpperCase(), r0Dollar = m[3], r0 = parseInt(m[4], 10);
    const hasEnd = Boolean(m[6]);
    const c1Dollar = m[5] ?? c0Dollar;
    const c1Let = (m[6] ?? m[2]).toUpperCase();
    const r1Dollar = m[7] ?? r0Dollar;
    const r1 = m[8] ? parseInt(m[8], 10) : r0;

    const col0 = colLettersToIndex(c0Let);
    const col1 = colLettersToIndex(c1Let);
    const minR = Math.min(r0, r1), maxR = Math.max(r0, r1);
    const minC = Math.min(col0, col1), maxC = Math.max(col0, col1);

    // ตรวจว่าช่วงนี้ลามออกไปไกลเกินจริงหรือไม่
    const rowBloated = maxR >= rowExcessThreshold && maxR > maxRow;
    const colBloated = maxC >= colExcessThreshold && maxC > maxCol;

    if (!rowBloated && !colBloated) {
      kept.push(tok);
      continue;
    }

    // ถ้าจุดเริ่มต้นอยู่นอกตารางอยู่แล้ว (เช่น B51:B1048576 เมื่อข้อมูลจบแถว 50) → ตัดทิ้ง
    if ((rowBloated && minR > maxRow) || (colBloated && minC > maxCol)) {
      changed = true;
      continue;
    }

    const newMaxR = rowBloated ? maxRow : maxR;
    const newMaxC = colBloated ? maxCol : maxC;
    const startPart = `${c0Dollar}${colIndexToLetters(minC)}${r0Dollar}${minR}`;
    const endPart = `${c1Dollar}${colIndexToLetters(newMaxC)}${r1Dollar}${newMaxR}`;
    kept.push(hasEnd && startPart !== endPart ? `${startPart}:${endPart}` : startPart);
    changed = true;
  }

  return { value: kept.join(' '), changed };
}

// ============================================================================
// Worksheet processor
// ============================================================================

interface MergeInfo {
  rawTag: string;
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

interface ColStyleRange {
  min: number;
  max: number;
  style: string;
}

interface CleanSheetResult {
  xml: string;
  summary: SheetCleanSummary;
  /** หากขอบเขต autoFilter ถูกปรับหรือลบ ส่งคืนค่าใหม่ (หรือ null ถ้าถูกลบ) เพื่ออัปเดต _xlnm._FilterDatabase */
  updatedFilterRef?: string | null;
}

function cleanWorksheetXml(
  xml: string,
  sheetName: string,
  wasHidden: boolean,
  hiddenState: string | undefined,
  opts: ExcelCleanOptions,
  visualXfSet: Set<string>,
  tableBounds: RangeRect[]
): CleanSheetResult {
  let out = xml;

  // อ่าน <dimension ref="..."/> เดิมไว้เปรียบเทียบ
  const dimMatch = /<dimension\b[^>]*?ref="([^"]*)"[^>]*?\/?>/.exec(out);
  const oldDimension = dimMatch ? dimMatch[1] : '-';

  // อ่าน <mergeCells> ทั้งหมดในชีต
  const merges: MergeInfo[] = [];
  const mergeBlockMatch = /<mergeCells\b[^>]*>([\s\S]*?)<\/mergeCells>/.exec(out);
  if (mergeBlockMatch) {
    for (const m of mergeBlockMatch[1].matchAll(/<mergeCell\b[^>]*?\/?>/g)) {
      const ref = getAttr(m[0], 'ref');
      const parsed = ref ? parseRangeRef(ref) : null;
      if (parsed) merges.push({ rawTag: m[0], ...parsed });
    }
  }

  // อ่าน <col style="..."> ที่มี visual fill/border ไว้ล่วงหน้า
  // (เฉพาะกลุ่มที่จะถูกถอด style ออกจาก <col> เพื่อป้องกันสี/เส้นลามลงไปถึงแถว 1,048,576)
  const strippedColStyleRanges: ColStyleRange[] = [];
  const colsPreviewMatch = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(out);
  if (colsPreviewMatch && opts.clearFormatting) {
    for (const cm of colsPreviewMatch[1].matchAll(/<col\b[^>]*?\/?>/g)) {
      const st = getAttr(cm[0], 'style');
      if (!st || st === '0' || !visualXfSet.has(st)) continue;
      const min = parseInt(getAttr(cm[0], 'min') || '1', 10);
      const max = Math.min(parseInt(getAttr(cm[0], 'max') || String(min), 10), 16384);
      strippedColStyleRanges.push({ min, max, style: st });
    }
  }

  const getStrippedColStyle = (colNum: number): string | null => {
    for (let i = 0; i < strippedColStyleRanges.length; i++) {
      const r = strippedColStyleRanges[i];
      if (colNum >= r.min && colNum <= r.max) return r.style;
    }
    return null;
  };

  // ปลดซ่อนระดับ sheetFormatPr (กรณีตั้ง zeroHeight="1" ซ่อนแถวเริ่มต้นทั้งชีต)
  let unhiddenRows = 0;
  if (opts.unhideRows) {
    out = out.replace(/<sheetFormatPr\b[^>]*?\/?>/, tag => {
      const zh = getAttr(tag, 'zeroHeight');
      if (zh === '1' || zh?.toLowerCase() === 'true') {
        unhiddenRows++;
        return removeAttr(tag, 'zeroHeight');
      }
      return tag;
    });
  }

  // วิเคราะห์ <sheetData>
  const sheetDataMatch = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(out);

  let minDataRow = Infinity;
  let maxDataRow = 0;
  let minDataCol = Infinity;
  let maxDataCol = 0;
  let dataCellCount = 0;
  let formulaCount = 0;
  let unhiddenCols = 0;
  let clearedFilters = 0;
  let clearedCells = 0;
  let removedEmptyRows = 0;
  let removedEmptyMerges = 0;
  let trimmedCfRules = 0;

  // ขยายขอบเขตขั้นต่ำให้ครอบคลุม Excel Tables (<tableParts>) ถ้ามี
  for (const tb of tableBounds) {
    if (tb.r0 < minDataRow) minDataRow = tb.r0;
    if (tb.r1 > maxDataRow) maxDataRow = tb.r1;
    if (tb.c0 < minDataCol) minDataCol = tb.c0;
    if (tb.c1 > maxDataCol) maxDataCol = tb.c1;
  }

  const dataCoordSet = new Set<string>();

  // Helper regex สำหรับจับ <row ...>...</row> และ <row .../>
  const ROW_RE = /(<row\b[^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
  // Helper regex สำหรับจับ <c ...>...</c> และ <c .../>
  const CELL_RE = /(<c\b[^>]*?)(\/>|>([\s\S]*?)<\/c>)/g;

  if (sheetDataMatch) {
    const sheetDataInner = sheetDataMatch[1];

    // ------------------------------------------------------------------------
    // Pass 1: หาเซลล์ที่มีข้อมูลจริง / สูตรคำนวณ เพื่อคำนวณขอบเขตข้อมูลจริง (Used Range)
    // ------------------------------------------------------------------------
    let seqRow = 0;
    for (const rm of sheetDataInner.matchAll(ROW_RE)) {
      const rowOpen = rm[1];
      const rAttr = getAttr(rowOpen, 'r');
      const rowNum = rAttr ? parseInt(rAttr, 10) : ++seqRow;
      seqRow = rowNum;
      const rowBody = rm[3] ?? '';
      if (!rowBody) continue;

      let seqCol = 0;
      for (const cm of rowBody.matchAll(CELL_RE)) {
        const cellOpen = cm[1];
        const cellBody = cm[3] ?? '';
        const ref = getAttr(cellOpen, 'r');
        const parsed = ref ? parseCellRef(ref) : null;
        const colNum = parsed ? parsed.col : ++seqCol;
        const cRow = parsed ? parsed.row : rowNum;
        seqCol = colNum;

        const { hasData, hasFormula } = inspectCellContent(cellBody);
        if (hasData) {
          dataCellCount++;
          if (hasFormula) formulaCount++;
          dataCoordSet.add(`${cRow},${colNum}`);
          if (cRow < minDataRow) minDataRow = cRow;
          if (cRow > maxDataRow) maxDataRow = cRow;
          if (colNum < minDataCol) minDataCol = colNum;
          if (colNum > maxDataCol) maxDataCol = colNum;
        }
      }
    }

    // Pass 1.5: หา mergeCell ที่มีข้อมูลอยู่ข้างในก่อน เพื่อขยายขอบเขตตารางให้ครอบคลุมหัวตาราง/ช่องผสานจริง
    const mergeHasDataFlags: boolean[] = new Array(merges.length).fill(false);
    for (let i = 0; i < merges.length; i++) {
      const mg = merges[i];
      let hasAnyData = false;
      const area = (mg.r1 - mg.r0 + 1) * (mg.c1 - mg.c0 + 1);
      if (area <= 256) {
        outer: for (let r = mg.r0; r <= mg.r1; r++) {
          for (let c = mg.c0; c <= mg.c1; c++) {
            if (dataCoordSet.has(`${r},${c}`)) {
              hasAnyData = true;
              break outer;
            }
          }
        }
      } else {
        for (const key of dataCoordSet) {
          const comma = key.indexOf(',');
          const r = parseInt(key.slice(0, comma), 10);
          const c = parseInt(key.slice(comma + 1), 10);
          if (r >= mg.r0 && r <= mg.r1 && c >= mg.c0 && c <= mg.c1) {
            hasAnyData = true;
            break;
          }
        }
      }
      mergeHasDataFlags[i] = hasAnyData;
      if (hasAnyData) {
        if (mg.r0 < minDataRow) minDataRow = mg.r0;
        if (mg.r1 > maxDataRow) maxDataRow = mg.r1;
        if (mg.c0 < minDataCol) minDataCol = mg.c0;
        if (mg.c1 > maxDataCol) maxDataCol = mg.c1;
      }
    }

    // คง mergeCell ทั้งหมดที่มีข้อมูล OR อยู่ภายในขอบเขตตารางจริง (1..maxDataRow, 1..maxDataCol)
    // ลบเฉพาะ mergeCell ว่างที่อยู่นอกขอบเขตข้อมูลจริง (เช่น G44:G45 ... G1048442:G1048443)
    const keptMerges: MergeInfo[] = [];
    for (let i = 0; i < merges.length; i++) {
      const mg = merges[i];
      const isInsideTable =
        maxDataRow > 0 &&
        maxDataCol > 0 &&
        mg.r0 >= 1 &&
        mg.r1 <= maxDataRow &&
        mg.c0 >= 1 &&
        mg.c1 <= maxDataCol;
      if (mergeHasDataFlags[i] || isInsideTable || !opts.clearFormatting) {
        keptMerges.push(mg);
      } else {
        removedEmptyMerges++;
      }
    }

    // ------------------------------------------------------------------------
    // Pass 2: สร้าง <sheetData> ใหม่
    //  - ปลดซ่อนแถว (Unhide Rows)
    //  - คงเซลล์ทั้งหมดภายในขอบเขตตาราง (1..maxDataRow, 1..maxDataCol) เพื่อไม่ให้เส้นขอบ/สี/ช่องลายเซ็นหาย!
    //  - ลบเฉพาะเซลล์ว่างและแถวว่างที่อยู่ "นอก" ขอบเขตข้อมูลจริง
    // ------------------------------------------------------------------------
    const newRows: string[] = [];
    seqRow = 0;

    for (const rm of sheetDataInner.matchAll(ROW_RE)) {
      let rowOpen = rm[1]; // ไม่มี > หรือ /> ท้าย
      const isSelfClosing = rm[2] === '/>';
      const rowBody = rm[3] ?? '';
      const rAttr = getAttr(rowOpen, 'r');
      const rowNum = rAttr ? parseInt(rAttr, 10) : ++seqRow;
      seqRow = rowNum;

      const isRowInBounds = maxDataRow > 0 && rowNum >= 1 && rowNum <= maxDataRow;

      // 1) ปลดซ่อนแถว (Unhide Rows)
      if (opts.unhideRows) {
        const hiddenVal = getAttr(rowOpen, 'hidden');
        const isHiddenAttr = hiddenVal === '1' || hiddenVal?.toLowerCase() === 'true';
        const htVal = getAttr(rowOpen, 'ht');
        const isZeroHeight = htVal !== null && parseFloat(htVal) <= 0.05;
        if (isHiddenAttr) {
          rowOpen = removeAttr(rowOpen, 'hidden');
          if (isRowInBounds || !opts.clearFormatting) unhiddenRows++;
        }
        if (isZeroHeight) {
          rowOpen = removeAttr(rowOpen, 'ht');
          rowOpen = removeAttr(rowOpen, 'customHeight');
          if (!isHiddenAttr && (isRowInBounds || !opts.clearFormatting)) unhiddenRows++;
        }
        if (getAttr(rowOpen, 'collapsed') === '1') {
          rowOpen = removeAttr(rowOpen, 'collapsed');
        }
      }

      // เก็บสไตล์ระดับแถวเดิมไว้ตรวจว่ามี visual fill/border หรือไม่
      const rowStyleAttr = getAttr(rowOpen, 's');
      const willStripRowStyle =
        opts.clearFormatting &&
        rowStyleAttr !== null &&
        (!isRowInBounds || visualXfSet.has(rowStyleAttr));

      // 2) คัดกรองเซลล์ในแถว
      const keptCells: string[] = [];
      if (!isSelfClosing && rowBody) {
        let seqCol = 0;
        for (const cm of rowBody.matchAll(CELL_RE)) {
          let cellOpen = cm[1];
          const cellClosePart = cm[2];
          const cellBody = cm[3] ?? '';
          const ref = getAttr(cellOpen, 'r');
          const parsed = ref ? parseCellRef(ref) : null;
          const colNum = parsed ? parsed.col : ++seqCol;
          const cRow = parsed ? parsed.row : rowNum;
          seqCol = colNum;

          const isCellInBounds =
            maxDataRow > 0 &&
            maxDataCol > 0 &&
            cRow >= 1 &&
            cRow <= maxDataRow &&
            colNum >= 1 &&
            colNum <= maxDataCol;

          const { hasData } = inspectCellContent(cellBody);

          if (hasData || isCellInBounds) {
            // หากกำลังถอด visual style ออกจาก <row> หรือ <col> ให้ส่งต่อ style นั้นให้เซลล์ในตารางที่ไม่มี s="..." ของตัวเอง
            if (opts.clearFormatting && !getAttr(cellOpen, 's')) {
              const inheritedStyle =
                (willStripRowStyle ? rowStyleAttr : null) ||
                getStrippedColStyle(colNum);
              if (inheritedStyle && inheritedStyle !== '0') {
                cellOpen = setAttr(cellOpen + '>', 's', inheritedStyle).slice(0, -1);
              }
            }
            keptCells.push(cellOpen + cellClosePart);
          } else if (opts.clearFormatting) {
            // เซลล์ว่างนอกขอบเขตข้อมูลจริง (cRow > maxDataRow หรือ colNum > maxDataCol) → ลบออก!
            clearedCells++;
          } else {
            keptCells.push(cellOpen + cellClosePart);
          }
        }
      }

      // 3) จัดการสไตล์และ spans ระดับแถว
      if (opts.clearFormatting) {
        if (willStripRowStyle) {
          rowOpen = removeAttr(rowOpen, 's');
          rowOpen = removeAttr(rowOpen, 'customFormat');
        }
        // ลบ spans ที่กว้างเกินขอบเขตข้อมูลจริง (เช่น 1:259 หรือ 1:16384) ให้ Excel คำนวณใหม่
        const spansAttr = getAttr(rowOpen, 'spans');
        if (spansAttr !== null) {
          const spanEnd = parseInt(spansAttr.split(':').pop() || '0', 10);
          if (!isRowInBounds || spanEnd > maxDataCol) {
            rowOpen = removeAttr(rowOpen, 'spans');
          }
        }
      }

      if (keptCells.length === 0) {
        if (isRowInBounds) {
          // แถวว่างเว้นวรรคภายในขอบเขตตาราง → คงไว้ครบถ้วนเพื่อรักษาระยะห่างและโครงสร้างเดิม!
          newRows.push(`${rowOpen}/>`);
        } else if (opts.clearFormatting || opts.resetUsedRange) {
          // แถวว่างส่วนเกินท้ายชีต (rowNum > maxDataRow) → ลบทิ้งทั้งหมด
          removedEmptyRows++;
        } else {
          newRows.push(isSelfClosing ? `${rowOpen}/>` : `${rowOpen}></row>`);
        }
      } else {
        newRows.push(`${rowOpen}>${keptCells.join('')}</row>`);
      }
    }

    const newSheetData = newRows.length > 0 ? `<sheetData>${newRows.join('')}</sheetData>` : '<sheetData/>';
    out = out.replace(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, () => newSheetData);

    // อัปเดต <mergeCells> ถ้ามี mergeCell ว่างส่วนเกินนอกตารางถูกลบออก
    if (mergeBlockMatch && removedEmptyMerges > 0) {
      if (keptMerges.length === 0) {
        out = out.replace(/<mergeCells\b[^>]*>[\s\S]*?<\/mergeCells>/, '');
      } else {
        const rebuilt = `<mergeCells count="${keptMerges.length}">${keptMerges.map(m => m.rawTag).join('')}</mergeCells>`;
        out = out.replace(/<mergeCells\b[^>]*>[\s\S]*?<\/mergeCells>/, () => rebuilt);
      }
    }
  }

  // --------------------------------------------------------------------------
  // 4) ปลดซ่อนคอลัมน์ (Unhide Columns) + ตัดคอลัมน์ส่วนเกินหลัง maxDataCol
  //    และถอดเฉพาะ style ระดับคอลัมน์ที่มีสีพื้น/เส้นขอบ (คง font/numFmt-only style ไว้)
  // --------------------------------------------------------------------------
  const colsBlockMatch = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(out);
  if (colsBlockMatch && (opts.unhideColumns || opts.clearFormatting || opts.resetUsedRange)) {
    const keptCols: string[] = [];
    for (const cm of colsBlockMatch[1].matchAll(/<col\b[^>]*?\/?>/g)) {
      let colTag = cm[0];
      const min = parseInt(getAttr(colTag, 'min') || '1', 10);
      const max = parseInt(getAttr(colTag, 'max') || String(min), 10);
      const hiddenVal = getAttr(colTag, 'hidden');
      const isHidden = hiddenVal === '1' || hiddenVal?.toLowerCase() === 'true';
      const wAttr = getAttr(colTag, 'width');
      const isZeroWidth = wAttr !== null && parseFloat(wAttr) <= 0.1;

      // คอลัมน์ที่อยู่นอกขอบเขตข้อมูลจริงทั้งหมด (min > maxDataCol) → ตัดทิ้ง
      if ((opts.clearFormatting || opts.resetUsedRange) && (maxDataCol === 0 || min > maxDataCol)) {
        if (opts.unhideColumns && isHidden) {
          unhiddenCols += Math.min(max - min + 1, 50);
        }
        continue;
      }

      // คอลัมน์ที่คลุมล้ำเกิน maxDataCol (เช่น min=1, max=16384) → ตัด max ให้พอดี maxDataCol
      let effectiveMax = max;
      if ((opts.clearFormatting || opts.resetUsedRange) && maxDataCol > 0 && max > maxDataCol) {
        effectiveMax = maxDataCol;
        colTag = setAttr(colTag, 'max', String(effectiveMax));
      }

      if (opts.unhideColumns) {
        if (isHidden) {
          colTag = removeAttr(colTag, 'hidden');
          unhiddenCols += Math.max(1, effectiveMax - min + 1);
        }
        if (isZeroWidth) {
          colTag = setAttr(colTag, 'width', '12');
          if (!isHidden) unhiddenCols += Math.max(1, effectiveMax - min + 1);
        }
        if (getAttr(colTag, 'collapsed') === '1') {
          colTag = removeAttr(colTag, 'collapsed');
        }
      }

      // ถอด style ระดับคอลัมน์เฉพาะเมื่อ style นั้นมี fill หรือ border (ป้องกันสี/เส้นลามถึงแถว 1,048,576)
      // ถ้าเป็น style แค่ฟอนต์/รูปแบบตัวเลข ให้คงไว้เพื่อให้คอลัมน์ใช้งานต่อได้ปกติ
      if (opts.clearFormatting) {
        const colStyle = getAttr(colTag, 'style');
        if (colStyle !== null && visualXfSet.has(colStyle)) {
          colTag = removeAttr(colTag, 'style');
        }
      }

      keptCols.push(colTag);
    }

    const replacement = keptCols.length > 0 ? `<cols>${keptCols.join('')}</cols>` : '';
    out = out.replace(/<cols\b[^>]*>[\s\S]*?<\/cols>/, () => replacement);
  }

  // --------------------------------------------------------------------------
  // 5) ล้างเงื่อนไข AutoFilter ที่ซ่อนแถวค้างอยู่ (<filterColumn>) + ปรับขอบเขต <autoFilter>
  // --------------------------------------------------------------------------
  let updatedFilterRef: string | null | undefined = undefined;
  if (opts.clearAutoFilters || opts.resetUsedRange) {
    out = out.replace(/<autoFilter\b([^>]*?)(?:\/>|>([\s\S]*?)<\/autoFilter>)/, (fullMatch, attrs: string, inner: string | undefined) => {
      let openTag = `<autoFilter${attrs}>`;
      let body = inner ?? '';

      // 5a) ล้างเงื่อนไขกรองที่ใช้งานอยู่ (<filterColumn>) โดยคงแถบ dropdown ของ AutoFilter ไว้
      if (opts.clearAutoFilters && body) {
        const fcMatches = body.match(/<filterColumn\b[^>]*?(?:\/>|>[\s\S]*?<\/filterColumn>)/g);
        if (fcMatches && fcMatches.length > 0) {
          clearedFilters += fcMatches.length;
          body = body.replace(/<filterColumn\b[^>]*?(?:\/>|>[\s\S]*?<\/filterColumn>)/g, '');
        }
      }

      // 5b) ปรับ ref ของ <autoFilter> ไม่ให้ล้ำเกินขอบเขตข้อมูลจริง (เช่น A1:AA1959 → A1:Z81)
      if (opts.resetUsedRange) {
        const afRef = getAttr(openTag, 'ref');
        const parsed = afRef ? parseRangeRef(afRef) : null;
        if (parsed) {
          if (maxDataRow === 0 || maxDataCol === 0 || parsed.r0 > maxDataRow || parsed.c0 > maxDataCol) {
            updatedFilterRef = null;
            return ''; // AutoFilter อยู่นอกข้อมูลทั้งหมด → ลบออก
          }
          if (parsed.r1 > maxDataRow || parsed.c1 > maxDataCol) {
            const newR1 = Math.min(parsed.r1, maxDataRow);
            const newC1 = Math.min(parsed.c1, maxDataCol);
            const newRef = `${colIndexToLetters(parsed.c0)}${parsed.r0}:${colIndexToLetters(newC1)}${newR1}`;
            openTag = setAttr(openTag, 'ref', newRef);
            updatedFilterRef = `$${colIndexToLetters(parsed.c0)}$${parsed.r0}:$${colIndexToLetters(newC1)}$${newR1}`;
          }
        }
      }

      if (!body.trim()) {
        return openTag.replace(/>$/, '/>');
      }
      return `${openTag}${body}</autoFilter>`;
    });
  }

  // --------------------------------------------------------------------------
  // 6) ตัดช่วง Conditional Formatting และ Data Validation ที่ลามไปถึงแถว 1,048,576
  // --------------------------------------------------------------------------
  if (opts.clearFormatting || opts.resetUsedRange) {
    out = out.replace(/<conditionalFormatting\b([^>]*)>([\s\S]*?)<\/conditionalFormatting>/g, (fullMatch, attrs: string, inner: string) => {
      const openTag = `<conditionalFormatting${attrs}>`;
      const sqref = getAttr(openTag, 'sqref');
      if (!sqref) return fullMatch;
      const clamped = clampSqrefString(sqref, maxDataRow, maxDataCol);
      if (!clamped.changed) return fullMatch;
      trimmedCfRules++;
      if (!clamped.value) return '';
      const newOpen = setAttr(openTag, 'sqref', clamped.value);
      return `${newOpen}${inner}</conditionalFormatting>`;
    });

    // จัดการ <dataValidation sqref="..."> ที่ลามไปถึงแถว 1,048,576 เช่นเดียวกัน
    out = out.replace(/<dataValidations\b([^>]*)>([\s\S]*?)<\/dataValidations>/g, (fullMatch, dvAttrs: string, dvInner: string) => {
      let changedAny = false;
      const keptDvs: string[] = [];
      for (const m of dvInner.matchAll(/<dataValidation\b([^>]*?)(?:\/>|>([\s\S]*?)<\/dataValidation>)/g)) {
        const raw = m[0];
        const attrs = m[1];
        const body = m[2];
        const openTag = `<dataValidation${attrs}>`;
        const sqref = getAttr(openTag, 'sqref');
        if (!sqref) {
          keptDvs.push(raw);
          continue;
        }
        const clamped = clampSqrefString(sqref, maxDataRow, maxDataCol);
        if (!clamped.changed) {
          keptDvs.push(raw);
          continue;
        }
        changedAny = true;
        trimmedCfRules++;
        if (!clamped.value) continue;
        const newOpen = setAttr(openTag, 'sqref', clamped.value);
        keptDvs.push(body !== undefined ? `${newOpen}${body}</dataValidation>` : newOpen.replace(/>$/, '/>'));
      }
      if (!changedAny) return fullMatch;
      if (keptDvs.length === 0) return '';
      const newDvOpen = setAttr(`<dataValidations${dvAttrs}>`, 'count', String(keptDvs.length));
      return `${newDvOpen}${keptDvs.join('')}</dataValidations>`;
    });
  }

  // --------------------------------------------------------------------------
  // 7) ปรับขอบเขตข้อมูลที่ Excel ตรวจจับ (<dimension ref="..."/>)
  // --------------------------------------------------------------------------
  let newDimension = oldDimension;
  if (opts.resetUsedRange) {
    if (maxDataRow > 0 && maxDataCol > 0) {
      const startRef = `${colIndexToLetters(minDataCol)}${minDataRow}`;
      const endRef = `${colIndexToLetters(maxDataCol)}${maxDataRow}`;
      newDimension = startRef === endRef ? startRef : `${startRef}:${endRef}`;
    } else {
      newDimension = 'A1';
    }
    if (/<dimension\b[^>]*?\/?>/.test(out)) {
      out = out.replace(/<dimension\b[^>]*?\/?>/, `<dimension ref="${newDimension}"/>`);
    } else if (/<sheetViews\b/.test(out)) {
      out = out.replace(/<sheetViews\b/, `<dimension ref="${newDimension}"/><sheetViews`);
    } else if (/<sheetData\b/.test(out)) {
      out = out.replace(/<sheetData\b/, `<dimension ref="${newDimension}"/><sheetData`);
    }
  }

  return {
    xml: out,
    updatedFilterRef,
    summary: {
      name: sheetName,
      wasHidden,
      hiddenState,
      oldDimension,
      newDimension,
      unhiddenRows,
      unhiddenCols,
      clearedFilters,
      clearedCells,
      removedEmptyRows,
      removedEmptyMerges,
      trimmedCfRules,
      dataCellCount,
      formulaCount,
    },
  };
}

// ============================================================================
// Public Entrypoint: cleanAndUnhideExcel
// ============================================================================

export async function cleanAndUnhideExcel(
  input: File | ArrayBuffer | Uint8Array,
  options: Partial<ExcelCleanOptions> = {}
): Promise<ExcelCleanResult> {
  const opts: ExcelCleanOptions = { ...DEFAULT_EXCEL_CLEAN_OPTIONS, ...options };
  const rawBytes =
    input instanceof Uint8Array
      ? input
      : input instanceof ArrayBuffer
      ? new Uint8Array(input)
      : new Uint8Array(await input.arrayBuffer());

  const originalSize = rawBytes.byteLength;

  // ตรวจไฟล์ .xls รุ่นเก่า (OLE2)
  if (rawBytes.length >= 4 && rawBytes[0] === 0xd0 && rawBytes[1] === 0xcf && rawBytes[2] === 0x11 && rawBytes[3] === 0xe0) {
    throw new Error('ไฟล์ .xls (Excel 97–2003) ยังไม่รองรับ — กรุณาเปิดใน Excel แล้วบันทึกเป็น .xlsx ก่อนใช้งานครับ');
  }

  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(rawBytes);
  } catch {
    throw new Error('ไม่สามารถเปิดไฟล์นี้ได้ — กรุณาตรวจสอบว่าเป็นไฟล์ Excel (.xlsx / .xlsm) ที่ไม่ได้ล็อกรหัสผ่าน');
  }

  const wbFile = zip.file('xl/workbook.xml');
  if (!wbFile) {
    throw new Error('ไม่พบโครงสร้าง workbook.xml — ไฟล์นี้ไม่ใช่ไฟล์ Excel (.xlsx / .xlsm) มาตรฐาน');
  }

  let wbXml = await wbFile.async('string');
  let wbModified = false;

  // วิเคราะห์ styles.xml เพื่อแยก style ที่มีเส้นขอบ/สีพื้นหลัง vs ฟอนต์/รูปแบบตัวเลขอย่างเดียว
  const stylesFile = zip.file('xl/styles.xml');
  const stylesXml = stylesFile ? await stylesFile.async('string') : null;
  const visualXfSet = parseVisualXfSet(stylesXml);

  // อ่าน relationships เพื่อจับคู่ r:id → path ของไฟล์ชีตจริง (xl/worksheets/sheet1.xml ฯลฯ)
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  const relMap = new Map<string, string>();
  if (relsFile) {
    const relsXml = await relsFile.async('string');
    for (const m of relsXml.matchAll(/<Relationship\b[^>]*?\/?>/g)) {
      const id = getAttr(m[0], 'Id');
      const target = getAttr(m[0], 'Target');
      if (id && target) relMap.set(id, resolveZipTarget('xl', target));
    }
  }

  // รวบรวมรายชื่อชีตทั้งหมดและปลดซ่อนชีต (Unhide Sheets) ใน workbook.xml
  const sheetInfos: { index: number; name: string; path: string; wasHidden: boolean; hiddenState?: string }[] = [];
  let unhiddenSheets = 0;
  let sheetIdxCounter = 0;

  wbXml = wbXml.replace(/<sheet\b[^>]*?\/?>/g, tag => {
    const currentIdx = sheetIdxCounter++;
    const rawName = getAttr(tag, 'name') || `Sheet ${currentIdx + 1}`;
    const name = decodeXmlEntities(rawName);
    const rId = getAttr(tag, 'r:id') || getAttr(tag, 'id') || '';
    const state = getAttr(tag, 'state') || undefined;
    const isHidden = state === 'hidden' || state === 'veryHidden';
    const targetPath = relMap.get(rId) || '';

    if (targetPath) {
      sheetInfos.push({ index: currentIdx, name, path: targetPath, wasHidden: isHidden, hiddenState: state });
    }

    if (opts.unhideSheets && isHidden) {
      unhiddenSheets++;
      wbModified = true;
      return removeAttr(tag, 'state');
    }
    return tag;
  });

  // ประมวลผลทุกชีตที่เป็น worksheet (ข้าม chartsheet / dialogsheet ที่ไม่ใช่ worksheet XML)
  const sheets: SheetCleanSummary[] = [];
  const filterUpdates = new Map<number, string | null>();
  let totalUnhiddenRows = 0;
  let totalUnhiddenCols = 0;
  let totalClearedFilters = 0;
  let totalClearedCells = 0;
  let totalRemovedEmptyRows = 0;
  let totalRemovedEmptyMerges = 0;
  let totalTrimmedCfRules = 0;

  for (const info of sheetInfos) {
    const sf = zip.file(info.path);
    if (!sf) continue;
    const sheetXml = await sf.async('string');
    // ตรวจว่าเป็น <worksheet ...> (ไม่ใช่ chartsheet)
    if (!/<worksheet\b/.test(sheetXml)) {
      sheets.push({
        name: info.name,
        wasHidden: info.wasHidden,
        hiddenState: info.hiddenState,
        oldDimension: '-',
        newDimension: '-',
        unhiddenRows: 0,
        unhiddenCols: 0,
        clearedFilters: 0,
        clearedCells: 0,
        removedEmptyRows: 0,
        removedEmptyMerges: 0,
        trimmedCfRules: 0,
        dataCellCount: 0,
        formulaCount: 0,
      });
      continue;
    }

    // อ่านขอบเขต Excel Tables (<tableParts>) ของชีตนี้ถ้ามี เพื่อไม่ให้ตัดขอบเขตเกินตารางจริง
    const tableBounds: RangeRect[] = [];
    if (/<tableParts\b/.test(sheetXml)) {
      const lastSlash = info.path.lastIndexOf('/');
      const dir = lastSlash >= 0 ? info.path.slice(0, lastSlash) : '';
      const base = lastSlash >= 0 ? info.path.slice(lastSlash + 1) : info.path;
      const sheetRelsFile = zip.file(`${dir}/_rels/${base}.rels`);
      if (sheetRelsFile) {
        const sRelsXml = await sheetRelsFile.async('string');
        for (const rm of sRelsXml.matchAll(/<Relationship\b[^>]*?\/?>/g)) {
          const type = getAttr(rm[0], 'Type') || '';
          const target = getAttr(rm[0], 'Target') || '';
          if (type.includes('/table') && target) {
            const tblPath = resolveZipTarget(dir, target);
            const tblFile = zip.file(tblPath);
            if (tblFile) {
              const tblXml = await tblFile.async('string');
              const tblOpen = /<table\b[^>]*>/.exec(tblXml);
              const tRef = tblOpen ? getAttr(tblOpen[0], 'ref') : null;
              const parsed = tRef ? parseRangeRef(tRef) : null;
              if (parsed) tableBounds.push(parsed);
            }
          }
        }
      }
    }

    const { xml: cleanedXml, summary, updatedFilterRef } = cleanWorksheetXml(
      sheetXml,
      info.name,
      info.wasHidden,
      info.hiddenState,
      opts,
      visualXfSet,
      tableBounds
    );
    zip.file(info.path, cleanedXml);
    sheets.push(summary);
    if (updatedFilterRef !== undefined) {
      filterUpdates.set(info.index, updatedFilterRef);
    }
    totalUnhiddenRows += summary.unhiddenRows;
    totalUnhiddenCols += summary.unhiddenCols;
    totalClearedFilters += summary.clearedFilters;
    totalClearedCells += summary.clearedCells;
    totalRemovedEmptyRows += summary.removedEmptyRows;
    totalRemovedEmptyMerges += summary.removedEmptyMerges;
    totalTrimmedCfRules += summary.trimmedCfRules;
  }

  // อัปเดต <definedNames> ใน workbook.xml:
  // 1) ซิงค์ _xlnm._FilterDatabase ให้ตรงกับขอบเขต <autoFilter> ที่ปรับแล้ว
  // 2) ลบชื่ออ้างอิงเสีย (#REF!) ที่ไม่ใช้งานแล้ว
  let removedBrokenNames = 0;
  if (filterUpdates.size > 0 || opts.cleanBrokenDefinedNames) {
    wbXml = wbXml.replace(/<definedNames\b[^>]*>([\s\S]*?)<\/definedNames>/, (fullBlock, inner: string) => {
      let blockChanged = false;
      const keptNames: string[] = [];

      for (const m of inner.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)) {
        const raw = m[0];
        const attrs = m[1];
        const val = m[2];
        const openTag = `<definedName${attrs}>`;
        const dName = getAttr(openTag, 'name') || '';
        const localSheetIdAttr = getAttr(openTag, 'localSheetId');

        // 1) ลบชื่ออ้างอิงเสีย (#REF!)
        if (opts.cleanBrokenDefinedNames && val.includes('#REF!')) {
          removedBrokenNames++;
          blockChanged = true;
          continue;
        }

        // 2) อัปเดต _xlnm._FilterDatabase ถ้าขอบเขต autoFilter ของชีตนั้นเปลี่ยน
        if (dName === '_xlnm._FilterDatabase' && localSheetIdAttr !== null) {
          const sIdx = parseInt(localSheetIdAttr, 10);
          if (filterUpdates.has(sIdx)) {
            const newFilterRef = filterUpdates.get(sIdx);
            blockChanged = true;
            if (newFilterRef === null) {
              continue; // ลบ _FilterDatabase ออกถ้า autoFilter ถูกลบ
            }
            const bangIdx = val.lastIndexOf('!');
            if (bangIdx >= 0) {
              const updatedVal = `${val.slice(0, bangIdx + 1)}${newFilterRef}`;
              keptNames.push(`${openTag}${updatedVal}</definedName>`);
              continue;
            }
          }
        }

        keptNames.push(raw);
      }

      if (!blockChanged) return fullBlock;
      wbModified = true;
      if (keptNames.length === 0) return '';
      return `<definedNames>${keptNames.join('')}</definedNames>`;
    });
  }

  if (wbModified) {
    zip.file('xl/workbook.xml', wbXml);
  }

  const outBytes = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });

  const cleanedSize = outBytes.byteLength;
  const sizeSavedPct = originalSize > 0
    ? Math.max(0, Math.round(((originalSize - cleanedSize) / originalSize) * 100))
    : 0;

  return {
    bytes: outBytes,
    originalSize,
    cleanedSize,
    sizeSavedPct,
    totalSheets: sheets.length,
    unhiddenSheets,
    unhiddenRows: totalUnhiddenRows,
    unhiddenCols: totalUnhiddenCols,
    clearedFilters: totalClearedFilters,
    clearedCells: totalClearedCells,
    removedEmptyRows: totalRemovedEmptyRows,
    removedEmptyMerges: totalRemovedEmptyMerges,
    trimmedCfRules: totalTrimmedCfRules,
    removedBrokenNames,
    sheets,
  };
}
