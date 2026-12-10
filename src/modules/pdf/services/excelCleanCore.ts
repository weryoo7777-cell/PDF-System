/**
 * Excel Clean & Unhide Engine (.xlsx / .xlsm — Client-side OOXML via JSZip)
 *
 * ทำงานตรงกับไฟล์ XML ภายใน .xlsx โดยไม่ผ่านตัวแปลงที่ทำให้สูตรหรือสไตล์ของข้อมูลจริงหาย:
 * 1) Clear Formatting: ลบเซลล์ว่างที่มีการตกแต่งรูปแบบ (s="...") โดยไม่มีข้อมูล/สูตร และล้างสไตล์แถว/คอลัมน์ส่วนเกิน
 * 2) Unhide Rows: ปลดซ่อนทุกแถว (ลบ hidden="1" และแก้แถวความสูง 0 ที่ซ่อนไว้)
 * 3) Unhide Columns: ปลดซ่อนทุกคอลัมน์ (ลบ hidden="1" และแก้คอลัมน์ความกว้าง 0 ที่ซ่อนไว้)
 * 4) Unhide Sheets: แสดงชีตที่ซ่อนทั้งหมด (ลบ state="hidden" และ state="veryHidden" ใน workbook.xml)
 * 5) Reset Used Range: ปรับ <dimension ref="..."/> ให้ตรงกับขอบเขตข้อมูลจริง ลดพื้นที่ส่วนเกินที่ทำให้ไฟล์ช้า
 * 6) คงข้อมูลจริง สูตรคำนวณ (<f>) เซลล์ผสานที่มีข้อมูล รูปภาพ กราฟ และโครงสร้างชีตไว้ครบถ้วน 100%
 */
import JSZip from 'jszip';

export interface ExcelCleanOptions {
  clearFormatting: boolean;
  unhideRows: boolean;
  unhideColumns: boolean;
  unhideSheets: boolean;
  resetUsedRange: boolean;
}

export const DEFAULT_EXCEL_CLEAN_OPTIONS: ExcelCleanOptions = {
  clearFormatting: true,
  unhideRows: true,
  unhideColumns: true,
  unhideSheets: true,
  resetUsedRange: true,
};

export interface SheetCleanSummary {
  name: string;
  wasHidden: boolean;
  hiddenState?: string;
  oldDimension: string;
  newDimension: string;
  unhiddenRows: number;
  unhiddenCols: number;
  clearedCells: number;
  removedEmptyRows: number;
  removedEmptyMerges: number;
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
  clearedCells: number;
  removedEmptyRows: number;
  removedEmptyMerges: number;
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

function parseRangeRef(ref: string): { r0: number; c0: number; r1: number; c1: number } | null {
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
  if (re.test(tag)) return tag.replace(re, `$1"${value}"`);
  return tag.replace(/(\s*\/?>)$/, ` ${name}="${value}"$1`);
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
// Worksheet processor
// ============================================================================

interface MergeInfo {
  rawTag: string;
  r0: number;
  c0: number;
  r1: number;
  c1: number;
}

function cleanWorksheetXml(
  xml: string,
  sheetName: string,
  wasHidden: boolean,
  hiddenState: string | undefined,
  opts: ExcelCleanOptions
): { xml: string; summary: SheetCleanSummary } {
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

  // อ่าน style ระดับคอลัมน์ไว้ล่วงหน้า เผื่อส่งต่อให้เซลล์ข้อมูลจริงที่ไม่ได้ระบุ s="..." เอง ก่อนล้าง style ระดับคอลัมน์
  const colStyleMap = new Map<number, string>();
  const colsPreviewMatch = /<cols\b[^>]*>([\s\S]*?)<\/cols>/.exec(out);
  if (colsPreviewMatch && opts.clearFormatting) {
    for (const cm of colsPreviewMatch[1].matchAll(/<col\b[^>]*?\/?>/g)) {
      const st = getAttr(cm[0], 'style');
      if (!st || st === '0') continue;
      const min = parseInt(getAttr(cm[0], 'min') || '1', 10);
      const max = Math.min(parseInt(getAttr(cm[0], 'max') || String(min), 10), 16384);
      // เก็บเฉพาะคอลัมน์ช่วงใช้งานทั่วไป (ถ้าคลุมกว้างมาก จะตรวจอีกทีตอนเจอเซลล์ข้อมูล)
      if (max - min <= 512) {
        for (let c = min; c <= max; c++) colStyleMap.set(c, st);
      }
    }
  }

  // วิเคราะห์ <sheetData>
  const sheetDataMatch = /<sheetData\b[^>]*>([\s\S]*?)<\/sheetData>/.exec(out);

  let minDataRow = Infinity;
  let maxDataRow = 0;
  let minDataCol = Infinity;
  let maxDataCol = 0;
  let dataCellCount = 0;
  let formulaCount = 0;
  let unhiddenRows = 0;
  let unhiddenCols = 0;
  let clearedCells = 0;
  let removedEmptyRows = 0;
  let removedEmptyMerges = 0;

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

    // แยก mergeCell ที่มีข้อมูลอยู่ข้างใน (active) vs mergeCell ว่างส่วนเกิน
    const activeMerges: MergeInfo[] = [];
    for (const mg of merges) {
      let hasAnyData = false;
      // ถ้า merge กินพื้นที่ใหญ่เกินไปเช็คผ่าน dataCoordSet (O(dataCells)) แทน loop r*c
      const area = (mg.r1 - mg.r0 + 1) * (mg.c1 - mg.c0 + 1);
      if (area <= 256) {
        outer: for (let r = mg.r0; r <= mg.r1; r++) {
          for (let c = mg.c0; c <= mg.c1; c++) {
            if (dataCoordSet.has(`${r},${c}`)) { hasAnyData = true; break outer; }
          }
        }
      } else {
        for (const key of dataCoordSet) {
          const [rStr, cStr] = key.split(',');
          const r = parseInt(rStr, 10), c = parseInt(cStr, 10);
          if (r >= mg.r0 && r <= mg.r1 && c >= mg.c0 && c <= mg.c1) { hasAnyData = true; break; }
        }
      }
      if (hasAnyData) {
        activeMerges.push(mg);
        if (mg.r0 < minDataRow) minDataRow = mg.r0;
        if (mg.r1 > maxDataRow) maxDataRow = mg.r1;
        if (mg.c0 < minDataCol) minDataCol = mg.c0;
        if (mg.c1 > maxDataCol) maxDataCol = mg.c1;
      } else if (!opts.clearFormatting) {
        activeMerges.push(mg);
      } else {
        removedEmptyMerges++;
      }
    }

    // สร้าง lookup ว่าเซลล์ (r, c) อยู่ใน merge ที่มีข้อมูลหรือไม่ (คงรูปแบบเส้นขอบของ merge ที่มีข้อมูลไว้)
    const activeMergeCellSet = new Set<string>();
    const largeActiveMerges: MergeInfo[] = [];
    for (const mg of activeMerges) {
      const area = (mg.r1 - mg.r0 + 1) * (mg.c1 - mg.c0 + 1);
      if (area <= 256) {
        for (let r = mg.r0; r <= mg.r1; r++) {
          for (let c = mg.c0; c <= mg.c1; c++) activeMergeCellSet.add(`${r},${c}`);
        }
      } else {
        largeActiveMerges.push(mg);
      }
    }
    const isInActiveMerge = (r: number, c: number): boolean => {
      if (activeMergeCellSet.has(`${r},${c}`)) return true;
      return largeActiveMerges.some(mg => r >= mg.r0 && r <= mg.r1 && c >= mg.c0 && c <= mg.c1);
    };

    // ------------------------------------------------------------------------
    // Pass 2: สร้าง <sheetData> ใหม่ — ปลดซ่อนแถว + ลบเซลล์ว่างตกแต่งเกินจำเป็น + ลบแถวว่างส่วนเกิน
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

      // 1) ปลดซ่อนแถว (Unhide Rows)
      if (opts.unhideRows) {
        const hiddenVal = getAttr(rowOpen, 'hidden');
        const isHiddenAttr = hiddenVal === '1' || hiddenVal?.toLowerCase() === 'true';
        const htVal = getAttr(rowOpen, 'ht');
        const isZeroHeight = htVal !== null && parseFloat(htVal) <= 0.05 && getAttr(rowOpen, 'customHeight') === '1';
        if (isHiddenAttr) {
          rowOpen = removeAttr(rowOpen, 'hidden');
          unhiddenRows++;
        }
        if (isZeroHeight) {
          rowOpen = removeAttr(rowOpen, 'ht');
          rowOpen = removeAttr(rowOpen, 'customHeight');
          if (!isHiddenAttr) unhiddenRows++;
        }
        if (getAttr(rowOpen, 'collapsed') === '1') {
          rowOpen = removeAttr(rowOpen, 'collapsed');
        }
      }

      // เก็บสไตล์ระดับแถวเดิม (ถ้ามี) เผื่อส่งต่อให้เซลล์ข้อมูลจริงที่ไม่มี s="..." ของตัวเอง
      const rowStyleAttr = getAttr(rowOpen, 's');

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

          const { hasData } = inspectCellContent(cellBody);
          if (hasData) {
            // ถ้าแถวหรือคอลัมน์มีสไตล์เดิมและกำลังจะล้างสไตล์ส่วนเกิน ให้คงสไตล์นั้นไว้ที่เซลล์ที่มีข้อมูลจริง
            if (opts.clearFormatting && !getAttr(cellOpen, 's')) {
              const inheritedStyle = rowStyleAttr || colStyleMap.get(colNum) || null;
              if (inheritedStyle && inheritedStyle !== '0') {
                cellOpen = setAttr(cellOpen + '>', 's', inheritedStyle).slice(0, -1);
              }
            }
            keptCells.push(cellOpen + cellClosePart);
          } else if (isInActiveMerge(cRow, colNum)) {
            if (opts.clearFormatting && !getAttr(cellOpen, 's')) {
              const inheritedStyle = rowStyleAttr || colStyleMap.get(colNum) || null;
              if (inheritedStyle && inheritedStyle !== '0') {
                cellOpen = setAttr(cellOpen + '>', 's', inheritedStyle).slice(0, -1);
              }
            }
            keptCells.push(cellOpen + cellClosePart);
          } else if (opts.clearFormatting) {
            // เซลล์ว่าง (ไม่มีค่า/สูตร/ข้อความ และไม่อยู่ใน merge ที่มีข้อมูล) → ลบออก!
            if (getAttr(cellOpen, 's') !== null || cRow > maxDataRow || colNum > maxDataCol) {
              clearedCells++;
            }
          } else {
            keptCells.push(cellOpen + cellClosePart);
          }
        }
      }

      // 3) จัดการแถวว่างและสไตล์ส่วนเกินระดับแถว
      if (opts.clearFormatting) {
        if (rowStyleAttr !== null) {
          rowOpen = removeAttr(rowOpen, 's');
          rowOpen = removeAttr(rowOpen, 'customFormat');
        }
        // ลบ spans ที่อาจค้างค่ากว้างเกินจริง (เช่น 1:16384) ให้ Excel คำนวณใหม่ตามข้อมูลจริง
        if (getAttr(rowOpen, 'spans') !== null) {
          rowOpen = removeAttr(rowOpen, 'spans');
        }
      }

      if (keptCells.length === 0) {
        // แถวที่ไม่มีเซลล์ข้อมูลเหลือแล้ว
        if (opts.clearFormatting || opts.resetUsedRange) {
          if (rowNum > maxDataRow) {
            removedEmptyRows++;
            continue; // ลบแถวว่างส่วนเกินท้ายชีตทิ้งทั้งหมด
          }
          // แถวว่างที่คั่นอยู่ระหว่างแถวข้อมูล: เก็บไว้เฉพาะเมื่อมีความสูงกำหนดเอง (ht) เพื่อคงระยะห่างสวยงาม
          const hasCustomHt = getAttr(rowOpen, 'ht') !== null && parseFloat(getAttr(rowOpen, 'ht')!) > 0;
          if (hasCustomHt) {
            newRows.push(`${rowOpen}/>`);
          } else {
            removedEmptyRows++;
          }
        } else {
          newRows.push(isSelfClosing ? `${rowOpen}/>` : `${rowOpen}></row>`);
        }
      } else {
        newRows.push(`${rowOpen}>${keptCells.join('')}</row>`);
      }
    }

    const newSheetData = newRows.length > 0 ? `<sheetData>${newRows.join('')}</sheetData>` : '<sheetData/>';
    out = out.replace(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, () => newSheetData);

    // อัปเดต <mergeCells> ถ้ามี mergeCell ว่างส่วนเกินถูกลบออก
    if (mergeBlockMatch && removedEmptyMerges > 0) {
      if (activeMerges.length === 0) {
        out = out.replace(/<mergeCells\b[^>]*>[\s\S]*?<\/mergeCells>/, '');
      } else {
        const rebuilt = `<mergeCells count="${activeMerges.length}">${activeMerges.map(m => m.rawTag).join('')}</mergeCells>`;
        out = out.replace(/<mergeCells\b[^>]*>[\s\S]*?<\/mergeCells>/, () => rebuilt);
      }
    }
  }

  // --------------------------------------------------------------------------
  // 4) ปลดซ่อนคอลัมน์ (Unhide Columns) + ตัดคอลัมน์ตกแต่งส่วนเกินหลัง maxDataCol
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
      const isZeroWidth = wAttr !== null && parseFloat(wAttr) <= 0.1 && getAttr(colTag, 'customWidth') === '1';

      // ถ้าเป็นช่วงคอลัมน์เกินขอบเขตข้อมูลจริง (เช่น min > maxDataCol เช่น คอลัมน์ 20 ถึง 16384)
      if ((opts.clearFormatting || opts.resetUsedRange) && maxDataCol > 0 && min > maxDataCol) {
        if (opts.unhideColumns && isHidden) {
          // นับเฉพาะคอลัมน์จริงที่ซ่อนอยู่ (ไม่นับลามไปถึง 16384 เป็นหมื่นคอลัมน์ถ้าเกินขอบเขต)
          unhiddenCols += Math.min(max - min + 1, 50);
        }
        continue; // ตัด <col> ส่วนเกินออก (Excel จะแสดงเป็นคอลัมน์ปกติที่ไม่ได้ซ่อนและไม่มีรูปแบบเกิน)
      }
      if ((opts.clearFormatting || opts.resetUsedRange) && maxDataCol === 0) {
        if (opts.unhideColumns && isHidden) unhiddenCols += Math.min(max - min + 1, 50);
        continue;
      }

      // ถ้าคอลัมน์คลุมล้ำเกิน maxDataCol (เช่น min=1, max=16384) → ตัด max ให้พอดี maxDataCol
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

      // ลบ style ระดับคอลัมน์ (style="...") ที่ทำให้ Excel ขยายรูปแบบลงไปถึงแถว 1,048,576
      if (opts.clearFormatting && getAttr(colTag, 'style') !== null) {
        colTag = removeAttr(colTag, 'style');
      }

      keptCols.push(colTag);
    }

    const replacement = keptCols.length > 0 ? `<cols>${keptCols.join('')}</cols>` : '';
    out = out.replace(/<cols\b[^>]*>[\s\S]*?<\/cols>/, () => replacement);
  }

  // --------------------------------------------------------------------------
  // 5) ปรับขอบเขตข้อมูลที่ Excel ตรวจจับ (<dimension ref="..."/>)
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
    summary: {
      name: sheetName,
      wasHidden,
      hiddenState,
      oldDimension,
      newDimension,
      unhiddenRows,
      unhiddenCols,
      clearedCells,
      removedEmptyRows,
      removedEmptyMerges,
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
  const sheetInfos: { name: string; path: string; wasHidden: boolean; hiddenState?: string }[] = [];
  let unhiddenSheets = 0;

  wbXml = wbXml.replace(/<sheet\b[^>]*?\/?>/g, tag => {
    const rawName = getAttr(tag, 'name') || `Sheet ${sheetInfos.length + 1}`;
    const name = decodeXmlEntities(rawName);
    const rId = getAttr(tag, 'r:id') || getAttr(tag, 'id') || '';
    const state = getAttr(tag, 'state') || undefined;
    const isHidden = state === 'hidden' || state === 'veryHidden';
    const targetPath = relMap.get(rId) || '';

    if (targetPath) {
      sheetInfos.push({ name, path: targetPath, wasHidden: isHidden, hiddenState: state });
    }

    if (opts.unhideSheets && isHidden) {
      unhiddenSheets++;
      return removeAttr(tag, 'state');
    }
    return tag;
  });

  if (opts.unhideSheets && unhiddenSheets > 0) {
    zip.file('xl/workbook.xml', wbXml);
  }

  // ประมวลผลทุกชีตที่เป็น worksheet (ข้าม chartsheet / dialogsheet ที่ไม่ใช่ worksheet XML)
  const sheets: SheetCleanSummary[] = [];
  let totalUnhiddenRows = 0;
  let totalUnhiddenCols = 0;
  let totalClearedCells = 0;
  let totalRemovedEmptyRows = 0;
  let totalRemovedEmptyMerges = 0;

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
        clearedCells: 0,
        removedEmptyRows: 0,
        removedEmptyMerges: 0,
        dataCellCount: 0,
        formulaCount: 0,
      });
      continue;
    }
    const { xml: cleanedXml, summary } = cleanWorksheetXml(
      sheetXml,
      info.name,
      info.wasHidden,
      info.hiddenState,
      opts
    );
    zip.file(info.path, cleanedXml);
    sheets.push(summary);
    totalUnhiddenRows += summary.unhiddenRows;
    totalUnhiddenCols += summary.unhiddenCols;
    totalClearedCells += summary.clearedCells;
    totalRemovedEmptyRows += summary.removedEmptyRows;
    totalRemovedEmptyMerges += summary.removedEmptyMerges;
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
    clearedCells: totalClearedCells,
    removedEmptyRows: totalRemovedEmptyRows,
    removedEmptyMerges: totalRemovedEmptyMerges,
    sheets,
  };
}
