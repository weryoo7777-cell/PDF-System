/**
 * Multi-Bank Statement PDF Parser (100% Client-Side, Zero Backend Required)
 *
 * รองรับสเตทเมนต์ธนาคารไทยทุกธนาคารหลัก:
 * - BAY (ธนาคารกรุงศรีอยุธยา / Bank of Ayudhya)
 * - KBANK (ธนาคารกสิกรไทย / Kasikornbank)
 * - SCB (ธนาคารไทยพาณิชย์ / Siam Commercial Bank)
 * - BBL (ธนาคารกรุงเทพ / Bangkok Bank)
 * - KTB (ธนาคารกรุงไทย / Krungthai Bank)
 * - TTB (ธนาคารทหารไทยธนชาต / TMBThanachart)
 * - GSB (ธนาคารออมสิน / Government Savings Bank)
 * - UOB (ธนาคารยูโอบี / United Overseas Bank)
 *
 * เทคนิคหลัก (แก้ปัญหา Client-Side Reader เดิมที่อ่านได้ 0 รายการ):
 * 1) จัดกลุ่มข้อความตามพิกัด Y จริง (Coordinate-Based Row Clustering) แทนการพึ่ง item.hasEOL ที่แตกเซลล์
 * 2) ตรวจจับคอลัมน์ Debit / Credit / Balance จากพิกัด X ของหัวตารางร่วมกับ Dual-Way Running Balance Reconciliation
 * 3) รองรับวันที่ทุกรูปแบบ (DD/MM/YYYY, DD/MM/YY พ.ศ./ค.ศ., DD-MM-YY, DD MMM YYYY, ไทย "22 ส.ค. 68")
 * 4) สกัดข้อมูลบัญชีครบ (เลขที่บัญชี, ชื่อบัญชี, สาขา, ยอดยกมาต้นงวด) + สรุปรายเดือน (Monthly Summaries) + ตรวจดุลบัญชี
 * 5) มี OCR Fallback อัตโนมัติกรณีไฟล์เป็นภาพสแกนหรือรูปถ่าย
 */
import JSZip from 'jszip';
import type {
  BankMeta,
  BankStatementData,
  BankTransaction,
  MonthlySummary,
} from '../../../services/bankStatementApi';

export interface TextCell {
  x: number;
  xEnd: number;
  y: number;
  text: string;
}

export interface PageRow {
  page: number;
  y: number;
  cells: TextCell[];
  text: string;
}

export interface ParseStatementOptions {
  bankCode?: string;
  onProgress?: (msg: string) => void;
}

export const BANK_META_MAP: Record<string, BankMeta> = {
  BAY: {
    code: 'BAY',
    name: 'ธนาคารกรุงศรีอยุธยา (Bank of Ayudhya)',
    short_name: 'กรุงศรี (BAY)',
    color: '#FEC400',
    badge_class: 'bg-amber-500 text-slate-950 font-bold border-amber-600',
  },
  KBANK: {
    code: 'KBANK',
    name: 'ธนาคารกสิกรไทย (Kasikornbank)',
    short_name: 'กสิกรไทย (KBANK)',
    color: '#138F2D',
    badge_class: 'bg-emerald-600 text-white font-bold border-emerald-700',
  },
  SCB: {
    code: 'SCB',
    name: 'ธนาคารไทยพาณิชย์ (Siam Commercial Bank)',
    short_name: 'ไทยพาณิชย์ (SCB)',
    color: '#4E2A84',
    badge_class: 'bg-purple-700 text-white font-bold border-purple-800',
  },
  BBL: {
    code: 'BBL',
    name: 'ธนาคารกรุงเทพ (Bangkok Bank)',
    short_name: 'กรุงเทพ (BBL)',
    color: '#1E3A8A',
    badge_class: 'bg-blue-800 text-white font-bold border-blue-900',
  },
  KTB: {
    code: 'KTB',
    name: 'ธนาคารกรุงไทย (Krungthai Bank)',
    short_name: 'กรุงไทย (KTB)',
    color: '#00A3E0',
    badge_class: 'bg-sky-500 text-white font-bold border-sky-600',
  },
  TTB: {
    code: 'TTB',
    name: 'ธนาคารทหารไทยธนชาต (TMBThanachart)',
    short_name: 'ทีทีบี (TTB)',
    color: '#002D63',
    badge_class: 'bg-blue-950 text-orange-400 font-bold border-blue-900',
  },
  GSB: {
    code: 'GSB',
    name: 'ธนาคารออมสิน (Government Savings Bank)',
    short_name: 'ออมสิน (GSB)',
    color: '#EB1985',
    badge_class: 'bg-pink-600 text-white font-bold border-pink-700',
  },
  UOB: {
    code: 'UOB',
    name: 'ธนาคารยูโอบี (United Overseas Bank)',
    short_name: 'ยูโอบี (UOB)',
    color: '#003B70',
    badge_class: 'bg-slate-800 text-white font-bold border-slate-900',
  },
  AUTO: {
    code: 'PDF',
    name: 'สเตทเมนต์ธนาคาร (Multi-Bank Reader)',
    short_name: 'สเตทเมนต์ทั่วไป',
    color: '#0F172A',
    badge_class: 'bg-slate-800 text-white font-bold border-slate-900',
  },
};

// รหัสย่อ (Mnemonic) มาตรฐานของธนาคารกรุงศรีอยุธยา (BAY) และธนาคารไทย
const MNE_DESC_MAP: Record<string, { desc: string; dir?: 'debit' | 'credit' }> = {
  TW: { desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  TD: { desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  WN: { desc: 'ถอนเงิน/ชำระค่าสินค้าหรือบริการ', dir: 'debit' },
  WD: { desc: 'ถอนเงินสด (Cash Withdrawal)', dir: 'debit' },
  CW: { desc: 'ถอนเงินสด (Cash Withdrawal)', dir: 'debit' },
  AW: { desc: 'ถอนเงินผ่านตู้ ATM', dir: 'debit' },
  AT: { desc: 'รายการผ่านตู้ ATM' },
  DP: { desc: 'ฝากเงินสด (Cash Deposit)', dir: 'credit' },
  CD: { desc: 'ฝากเงินสด (Cash Deposit)', dir: 'credit' },
  DN: { desc: 'รับฝากเงิน/โอนเข้า', dir: 'credit' },
  AD: { desc: 'ฝากเงินผ่านตู้ CDM/ATM', dir: 'credit' },
  IN: { desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  IT: { desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  INT: { desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  WT: { desc: 'ภาษีหัก ณ ที่จ่ายดอกเบี้ย (WHT)', dir: 'debit' },
  TX: { desc: 'ภาษีหัก ณ ที่จ่าย (Tax)', dir: 'debit' },
  TAX: { desc: 'ภาษีหัก ณ ที่จ่าย (Tax)', dir: 'debit' },
  FE: { desc: 'ค่าธรรมเนียมธนาคาร (Bank Fee)', dir: 'debit' },
  FEE: { desc: 'ค่าธรรมเนียมธนาคาร (Bank Fee)', dir: 'debit' },
  SC: { desc: 'ค่าบริการธนาคาร (Service Charge)', dir: 'debit' },
  CH: { desc: 'ค่าธรรมเนียม/เช็ค (Charge/Cheque)' },
  CL: { desc: 'เช็คเรียกเก็บ (Cheque Clearing)' },
  CQ: { desc: 'รายการเช็ค (Cheque)' },
  CR: { desc: 'รายการเครดิต/เงินเข้า (Credit)', dir: 'credit' },
  DR: { desc: 'รายการเดบิต/เงินออก (Debit)', dir: 'debit' },
  TR: { desc: 'โอนเงิน (Transfer)' },
  FT: { desc: 'โอนเงินระหว่างบัญชี (Fund Transfer)' },
  FTW: { desc: 'โอนเงินออก (Fund Transfer Out)', dir: 'debit' },
  FTD: { desc: 'โอนเงินเข้า (Fund Transfer In)', dir: 'credit' },
  MB: { desc: 'โอนเงินผ่าน Mobile Banking' },
  NB: { desc: 'โอนเงินผ่าน Internet Banking' },
  IB: { desc: 'โอนเงินผ่าน Internet Banking' },
  ORFT: { desc: 'โอนเงินต่างธนาคาร (ORFT)' },
  ENET: { desc: 'รายการผ่าน Internet Banking' },
  PP: { desc: 'รายการพร้อมเพย์ (PromptPay)' },
  QR: { desc: 'ชำระ/รับเงินผ่าน QR Code' },
  BP: { desc: 'ชำระค่าสินค้า/บริการ (Bill Payment)', dir: 'debit' },
  SW: { desc: 'โอน/หักบัญชีอัตโนมัติ (Sweep Out)', dir: 'debit' },
  SD: { desc: 'รับโอนบัญชีอัตโนมัติ (Sweep In)', dir: 'credit' },
  X1: { desc: 'โอนเงินเข้า/รับโอน', dir: 'credit' },
  X2: { desc: 'โอนเงินออก/ชำระเงิน', dir: 'debit' },
  ATS: { desc: 'หักบัญชีอัตโนมัติ (ATS)', dir: 'debit' },
};

const EN_MONTHS: Record<string, string> = {
  jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06',
  jul: '07', aug: '08', sep: '09', sept: '09', oct: '10', nov: '11', dec: '12',
};

const TH_MONTHS: Record<string, string> = {
  'ม.ค.': '01', 'ม.ค': '01', 'มกราคม': '01',
  'ก.พ.': '02', 'ก.พ': '02', 'กุมภาพันธ์': '02',
  'มี.ค.': '03', 'มี.ค': '03', 'มีนาคม': '03',
  'เม.ย.': '04', 'เม.ย': '04', 'เมษายน': '04',
  'พ.ค.': '05', 'พ.ค': '05', 'พฤษภาคม': '05',
  'มิ.ย.': '06', 'มิ.ย': '06', 'มิถุนายน': '06',
  'ก.ค.': '07', 'ก.ค': '07', 'กรกฎาคม': '07',
  'ส.ค.': '08', 'ส.ค': '08', 'สิงหาคม': '08',
  'ก.ย.': '09', 'ก.ย': '09', 'กันยายน': '09',
  'ต.ค.': '10', 'ต.ค': '10', 'ตุลาคม': '10',
  'พ.ย.': '11', 'พ.ย': '11', 'พฤศจิกายน': '11',
  'ธ.ค.': '12', 'ธ.ค': '12', 'ธันวาคม': '12',
};

const round2 = (n: number): number => Math.round(n * 100) / 100;

function normalizeYear(rawYear: string): string {
  let y = parseInt(rawYear, 10);
  if (rawYear.length === 2) {
    // ปี พ.ศ. 2 หลัก (เช่น 60–75 → 2560–2575 → ค.ศ. 2017–2032), ปี ค.ศ. 2 หลัก (เช่น 18–39 → 2018–2039)
    if (y >= 55 && y <= 85) y = 2500 + y - 543;
    else y = 2000 + y;
  } else if (y >= 2400) {
    y = y - 543;
  }
  return String(y);
}

/** แยกวันที่จากต้นบรรทัด (รองรับ DD/MM/YYYY, DD-MM-YY, DD MMM YYYY, ไทย DD ม.ค. 68) และแปลงเป็น DD/MM/YYYY */
export function extractDateFromRow(text: string): { date: string; rest: string; matchEnd: number } | null {
  const s = text.trim();
  // 1) DD/MM/YYYY หรือ DD-MM-YYYY หรือ DD/MM/YY (อนุญาตเลขลำดับนำหน้า optional หรือเวลาติดกัน)
  const mNum = s.match(/^(?:\d{1,4}\s+)?(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{2,4})(?=\s|$|\d{2}:)/);
  if (mNum) {
    const dd = parseInt(mNum[1], 10);
    const mm = parseInt(mNum[2], 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12) {
      const date = `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${normalizeYear(mNum[3])}`;
      return { date, rest: s.slice(mNum[0].length).trim(), matchEnd: mNum[0].length };
    }
  }
  // 2) DD MMM YYYY / DD MMM YY (เช่น 22 Aug 2025, 05 JAN 26)
  const mEn = s.match(/^(?:\d{1,4}\s+)?(\d{1,2})[\s\-]([A-Za-z]{3,4})\.?[\s\-](\d{2,4})(?=\s|$)/);
  if (mEn) {
    const dd = parseInt(mEn[1], 10);
    const mm = EN_MONTHS[mEn[2].toLowerCase()];
    if (dd >= 1 && dd <= 31 && mm) {
      const date = `${String(dd).padStart(2, '0')}/${mm}/${normalizeYear(mEn[3])}`;
      return { date, rest: s.slice(mEn[0].length).trim(), matchEnd: mEn[0].length };
    }
  }
  // 3) DD <เดือนไทย> YY/YYYY (เช่น 22 ส.ค. 68, 22 ส.ค. 2568)
  const mTh = s.match(/^(?:\d{1,4}\s+)?(\d{1,2})\s+([ก-ฮ]+\.?[ก-ฮ]*\.?)\s+(\d{2,4})(?=\s|$)/);
  if (mTh) {
    const dd = parseInt(mTh[1], 10);
    const mm = TH_MONTHS[mTh[2]];
    if (dd >= 1 && dd <= 31 && mm) {
      const date = `${String(dd).padStart(2, '0')}/${mm}/${normalizeYear(mTh[3])}`;
      return { date, rest: s.slice(mTh[0].length).trim(), matchEnd: mTh[0].length };
    }
  }
  return null;
}

export function detectBankCode(fullText: string, overrideBank = 'AUTO'): string {
  if (overrideBank && overrideBank !== 'AUTO' && BANK_META_MAP[overrideBank]) {
    return overrideBank;
  }
  if (/bank\s*of\s*ayudhya|krungsri|กรุงศรีอยุธยา|กรุงศรี|ayudthbk|\bbay\b/i.test(fullText)) return 'BAY';
  if (/kasikornbank|kasikorn|kbank|กสิกรไทย|กสิกร|kasithbk|k-biz/i.test(fullText)) return 'KBANK';
  if (/siam\s*commercial|\bscb\b|ไทยพาณิชย์|sicothbk/i.test(fullText)) return 'SCB';
  if (/bangkok\s*bank|\bbbl\b|กรุงเทพ|bualuang|bkkbthbk/i.test(fullText)) return 'BBL';
  if (/krung\s*thai|krungthai|\bktb\b|กรุงไทย|krththbk/i.test(fullText)) return 'KTB';
  if (/tmbthanachart|ttbbank|\bttb\b|ทหารไทยธนชาต|ทหารไทย|ธนชาต|tmbkthbk/i.test(fullText)) return 'TTB';
  if (/government\s*savings|\bgsb\b|ออมสิน|gsbathbk/i.test(fullText)) return 'GSB';
  if (/united\s*overseas|\buob\b|ยูโอบี|uovbthbk/i.test(fullText)) return 'UOB';
  return 'AUTO';
}

interface ParsedAmountToken {
  raw: string;
  absValue: number;
  signedHint: 'debit' | 'credit' | null;
  x: number;
  xEnd: number;
}

/** ดึงตัวเลขเงินทั้งหมดในแถว (พร้อมเครื่องหมาย +/- หรือ DR/CR และพิกัด X ของแต่ละจำนวนเงิน) */
function extractAmountsFromRow(row: PageRow, dateEndX: number): ParsedAmountToken[] {
  const out: ParsedAmountToken[] = [];
  // รูปแบบจำนวนเงิน: [-+]? 1,234.56 [+-]? หรือ 1,234.56 DR/CR
  const amtPattern = /(?<!\d)([+-]?\s?\d{1,3}(?:,\d{3})*\.\d{2}|[+-]?\s?\d+\.\d{2})([-+]|(?:\s*(?:DR|CR)))?(?!\d)/gi;

  for (const cell of row.cells) {
    if (cell.xEnd <= dateEndX - 2) continue;
    let m: RegExpExecArray | null;
    amtPattern.lastIndex = 0;
    while ((m = amtPattern.exec(cell.text)) !== null) {
      const numStr = m[1].replace(/\s+/g, '');
      const suffix = (m[2] || '').trim().toUpperCase();
      const cleaned = numStr.replace(/,/g, '');
      const val = Math.abs(parseFloat(cleaned));
      if (!Number.isFinite(val)) continue;
      let signedHint: 'debit' | 'credit' | null = null;
      if (numStr.startsWith('-') || suffix === '-' || suffix === 'DR') signedHint = 'debit';
      else if (numStr.startsWith('+') || suffix === '+' || suffix === 'CR') signedHint = 'credit';

      // ประมาณพิกัด X ของ token ภายใน cell
      const frac = cell.text.length > 0 ? m.index / cell.text.length : 0;
      const fracEnd = cell.text.length > 0 ? (m.index + m[0].length) / cell.text.length : 1;
      const cellW = Math.max(1, cell.xEnd - cell.x);
      out.push({
        raw: m[0],
        absValue: round2(val),
        signedHint,
        x: cell.x + frac * cellW,
        xEnd: cell.x + fracEnd * cellW,
      });
    }
  }
  return out;
}

/** ตรวจจับพิกัด X ของคอลัมน์ Debit / Credit / Balance จากแถวหัวตาราง */
function detectColumnLayout(rows: PageRow[]): {
  debitX: number | null;
  creditX: number | null;
  balanceX: number | null;
} {
  let debitX: number | null = null;
  let creditX: number | null = null;
  let balanceX: number | null = null;

  for (const row of rows.slice(0, 120)) {
    const low = row.text.toLowerCase();
    const hasBalWord = /balance|คงเหลือ|ยอดคงเหลือ/.test(low);
    const hasFlowWord = /withdraw|debit|deposit|credit|ถอน|ฝาก|เงินออก|เงินเข้า|เดบิต|เครดิต/.test(low);
    if (!hasBalWord && !hasFlowWord) continue;

    for (const c of row.cells) {
      const t = c.text.toLowerCase();
      const mid = (c.x + c.xEnd) / 2;
      if (debitX === null && /withdraw|debit|ถอน|เงินออก|เดบิต|จ่าย/.test(t) && !/deposit|credit|ฝาก|เงินเข้า/.test(t)) {
        debitX = mid;
      }
      if (creditX === null && /deposit|credit|ฝาก|เงินเข้า|เครดิต|รับ/.test(t) && !/withdraw|debit|ถอน|เงินออก/.test(t)) {
        creditX = mid;
      }
      if (balanceX === null && /balance|คงเหลือ/.test(t)) {
        balanceX = mid;
      }
    }
    if (debitX !== null && creditX !== null && balanceX !== null) break;
  }

  return { debitX, creditX, balanceX };
}

function extractAccountInfo(
  rows: PageRow[],
  bankCode: string,
  totalPages: number
): {
  account_no: string;
  account_name: string;
  branch: string;
  explicitBeginningBalance: number | null;
  explicitEndingBalance: number | null;
} {
  const page1Rows = rows.filter(r => r.page === 1);
  const page1Text = page1Rows.map(r => r.text).join('\n');
  const fullTopText = rows.slice(0, 80).map(r => r.text).join('\n');

  // 1) เลขที่บัญชี
  const accLabeled =
    page1Text.match(/(?:Account\s*(?:Number|No\.?)|A\/C\s*No\.?|เลขที่บัญชี|เลขบัญชี)\s*[:.]?\s*([0-9Xx*]{3}[-\s][0-9Xx*]{1,2}[-\s][0-9Xx*]{4,6}[-\s][0-9Xx*]{1}|[0-9Xx*]{3}-[0-9Xx*]{6}-[0-9Xx*]{1}|[0-9]{10,12})/i)
    || fullTopText.match(/\b(\d{3}-\d{1}-\d{5}-\d{1})\b/)
    || fullTopText.match(/\b(\d{3}-\d{6}-\d{1})\b/)
    || fullTopText.match(/\b(\d{3}-\d{1}-\d{4}-\d{2})\b/);
  const account_no = accLabeled ? accLabeled[1].replace(/\s+/g, '') : '-';

  // 2) สาขา
  let branch = '';
  for (const r of page1Rows.slice(0, 30)) {
    const m = r.text.match(/(?:Branch(?:\s*Name)?|สาขา(?:เจ้าของบัญชี)?)\s*[:.]?\s*(.+)/i);
    if (m && m[1]) {
      let val = m[1]
        .replace(/(?:Account\s*(?:No|Number|Type)|Currency|Statement|Period|Page|เลขที่บัญชี|ประเภทบัญชี|สกุลเงิน|หน้า)\b.*$/i, '')
        .trim();
      if (val.length >= 2 && val.length <= 80 && !/^[-:]+$/.test(val)) {
        branch = val;
        break;
      }
    }
  }

  // 3) ชื่อบัญชี
  let account_name = '';
  for (const r of page1Rows.slice(0, 30)) {
    const m = r.text.match(/(?:Account\s*Name|Customer\s*Name|ชื่อบัญชี|ชื่อ-สกุล)\s*[:.]?\s*(.+)/i);
    if (m && m[1]) {
      const val = m[1]
        .replace(/(?:Account\s*(?:No|Number|Type)|Branch|Currency|Statement|Period|Page|เลขที่บัญชี|สาขา|ประเภทบัญชี|หน้า)\b.*$/i, '')
        .trim();
      if (val.length >= 2 && val.length <= 100 && !/^[-:]+$/.test(val)) {
        account_name = val;
        break;
      }
    }
  }
  // Fallback ชื่อบัญชีแบบหัวจดหมาย (เช่น MISS LING ZHANG / MR. ... / บริษัท ... จำกัด)
  if (!account_name) {
    for (const r of page1Rows.slice(0, 22)) {
      const t = r.text
        .replace(/(?:Account\s*(?:No|Number|Type)|A\/C\s*No|Statement|Branch|Page|Currency|Period|เลขที่บัญชี|สาขา|ประเภทบัญชี|หน้า)\b.*$/i, '')
        .trim();
      if (!t || extractDateFromRow(t)) continue;
      const mPerson = t.match(/\b((?:MR\.?|MRS\.?|MISS|MS\.?|DR\.?)\s+[A-Z][A-Za-z\s.'-]{2,55})/);
      if (mPerson) {
        account_name = mPerson[1].trim();
        break;
      }
      const mThaiCo = t.match(/((?:บริษัท|ห้างหุ้นส่วนจำกัด|บจก\.|หจก\.|นาย|นางสาว|นาง)\s+[^\d]{3,65})/);
      if (mThaiCo && !/กรุงศรี|กสิกร|ไทยพาณิชย์|กรุงเทพ|กรุงไทย|ทหารไทย|ออมสิน|ยูโอบี|จำกัด\s*\(มหาชน\)/.test(mThaiCo[1])) {
        account_name = mThaiCo[1].trim();
        break;
      }
    }
  }

  // 4) ยอดยกมาต้นงวด (Beginning Balance / B/F) และยอดปลายงวด (Ending Balance)
  let explicitBeginningBalance: number | null = null;
  let explicitEndingBalance: number | null = null;

  for (const r of rows) {
    const t = r.text;
    if (explicitBeginningBalance === null && /(?:brought\s*forward|beginning\s*balance|opening\s*balance|balance\s*b\/f|\bb\/f\b|ยอดยกมา(?:ต้นงวด)?)/i.test(t)) {
      const amts = extractAmountsFromRow(r, 0);
      if (amts.length > 0) {
        const last = amts[amts.length - 1];
        explicitBeginningBalance = last.signedHint === 'debit' ? -last.absValue : last.absValue;
      }
    }
    if (/(?:ending\s*balance|closing\s*balance|ยอดคงเหลือปลายงวด|ยอดยกไป(?:สิ้นงวด)?)/i.test(t)) {
      const amts = extractAmountsFromRow(r, 0);
      if (amts.length > 0) {
        const last = amts[amts.length - 1];
        explicitEndingBalance = last.signedHint === 'debit' ? -last.absValue : last.absValue;
      }
    }
  }

  void bankCode;
  void totalPages;
  return { account_no, account_name, branch, explicitBeginningBalance, explicitEndingBalance };
}

const isSummaryOrHeaderRow = (text: string): boolean => {
  const t = text.trim();
  if (!t) return true;
  if (/^(?:date|trans(?:action)?\s*date|วันที่|ว\.ด\.ป)/i.test(t)) return true;
  if (/(?:brought\s*forward|carried\s*forward|balance\s*b\/f|balance\s*c\/f|beginning\s*balance|ending\s*balance|total\s*(?:debit|credit|withdrawal|deposit|items|transactions)|ยอดยกมา|ยอดยกไป|รวมรายการ|รวมยอด(?:ถอน|ฝาก)|สรุปรายการ)/i.test(t)) {
    return true;
  }
  return false;
};

/**
 * เอนจินวิเคราะห์แถวสเตทเมนต์ทั้งหมด (Pure, Unit-Testable)
 */
export function parseStatementRows(
  rows: PageRow[],
  fileName: string,
  totalPages: number,
  bankOverride = 'AUTO'
): BankStatementData {
  const fullText = rows.slice(0, 150).map(r => r.text).join('\n');
  const detectedCode = detectBankCode(fullText, bankOverride);
  const bankMeta = BANK_META_MAP[detectedCode] || BANK_META_MAP.AUTO;
  const acct = extractAccountInfo(rows, detectedCode, totalPages);
  const colLayout = detectColumnLayout(rows);

  interface RawTxCandidate {
    page: number;
    date: string;
    time: string;
    tran: string;
    mne: string;
    reference: string;
    description: string;
    amounts: ParsedAmountToken[];
    rawLine: string;
  }

  const candidates: RawTxCandidate[] = [];

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (isSummaryOrHeaderRow(row.text)) continue;

    const dateHit = extractDateFromRow(row.text);
    if (!dateHit) continue;

    // หาพิกัด X สิ้นสุดของคอลัมน์วันที่เพื่อไม่สับสนกับตัวเลขอื่น
    const firstCell = row.cells[0];
    const dateEndX = firstCell ? firstCell.xEnd : 0;
    let amounts = extractAmountsFromRow(row, dateEndX);

    // บางธนาคารวางจำนวนเงินไว้บรรทัดถัดไปที่ไม่มีวันที่ (ห่าง <= 14pt ในหน้าเดียวกัน)
    if (amounts.length < 2 && i + 1 < rows.length && rows[i + 1].page === row.page && !extractDateFromRow(rows[i + 1].text) && !isSummaryOrHeaderRow(rows[i + 1].text)) {
      const nextAmts = extractAmountsFromRow(rows[i + 1], 0);
      if (amounts.length + nextAmts.length >= 2) {
        amounts = [...amounts, ...nextAmts];
      }
    }

    if (amounts.length < 2) continue;

    // แยกส่วนข้อความก่อนจำนวนเงิน และส่วนหลัง Balance (เช่น รหัสพนักงาน TLR / สาขา BR ใน BAY หรือช่องทางใน KBANK)
    const lastAmtEndX = amounts[amounts.length - 1].xEnd;
    const rightTailCells = row.cells.filter(c => c.x >= lastAmtEndX - 1);
    const rightTailText = rightTailCells.map(c => c.text).join(' ').trim();
    const rightTailTokens = rightTailText ? rightTailText.split(/\s+/).filter(Boolean) : [];
    const rightIsOnlyShortCodes = rightTailTokens.length > 0 && rightTailTokens.every(tk => /^[A-Z0-9\-/]{1,8}$/i.test(tk) && !/[\u0E00-\u0E7F]/.test(tk));

    let middle = dateHit.rest;
    for (const a of amounts) {
      middle = middle.replace(a.raw, ' ');
    }
    if (rightIsOnlyShortCodes && rightTailText) {
      const idxTail = middle.lastIndexOf(rightTailText);
      if (idxTail >= 0) middle = middle.slice(0, idxTail);
    }
    middle = middle.replace(/\s+/g, ' ').trim();

    let time = '';
    const mTime = middle.match(/\b([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?\b/);
    if (mTime) {
      time = `${mTime[1].padStart(2, '0')}:${mTime[2]}`;
      middle = middle.replace(mTime[0], ' ').replace(/\s+/g, ' ').trim();
    }

    // แยก token ในช่วงกลาง (รหัส 4 หลัก / MNE 2-4 ตัวอักษร / เลขอ้างอิง 6-18 หลัก)
    const tokens = middle.split(' ').filter(Boolean);
    let tran = '';
    let mne = '';
    let reference = '';
    const descParts: string[] = [];

    for (let ti = 0; ti < tokens.length; ti++) {
      const tk = tokens[ti];
      const upper = tk.toUpperCase();

      // ข้ามวันที่ย้อนหลัง (BKDT เช่น 22/08/2025) หรือขีดคั่น "-"
      if (tk === '-' || tk === '–' || /^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(tk)) continue;

      if (!tran && /^\d{3,4}$/.test(tk) && ti <= 2) {
        tran = tk;
        continue;
      }
      if (!mne && (MNE_DESC_MAP[upper] || (/^[A-Z]{2,4}$/.test(tk) && ti <= 3 && !/^(MR|MS|MRS|DR|CO|LTD|THB|USD|EUR|ATM|CDM|POS|SMS|APP|WEB|KTB|SCB|BBL|BAY|TTB|GSB|UOB)$/i.test(tk)))) {
        mne = upper;
        continue;
      }
      if (!reference && (/^\d{6,18}$/.test(tk) || (/^[A-Z0-9]{8,18}$/.test(tk) && /\d{4,}/.test(tk)))) {
        reference = tk;
        continue;
      }
      descParts.push(tk);
    }

    let description = descParts.join(' ').trim();

    // เก็บบรรทัดคำอธิบายต่อท้าย (ถ้าบรรทัดถัดไปในหน้าเดียวกันไม่มีวันที่ ไม่มีจำนวนเงิน และไม่ใช่หัว/ท้ายหน้า)
    if (!description && i + 1 < rows.length && rows[i + 1].page === row.page) {
      const nextRow = rows[i + 1];
      const nextTxt = nextRow.text.trim();
      if (
        nextTxt.length >= 3 &&
        nextTxt.length <= 120 &&
        !extractDateFromRow(nextTxt) &&
        !isSummaryOrHeaderRow(nextTxt) &&
        extractAmountsFromRow(nextRow, 0).length === 0 &&
        !/^(?:page|หน้า\s*\d|statement|bank\s*of|ธนาคาร|เลขที่บัญชี|สาขา)/i.test(nextTxt)
      ) {
        description = nextTxt;
      }
    }

    if (!description && mne && MNE_DESC_MAP[mne]) {
      description = MNE_DESC_MAP[mne].desc;
    }

    candidates.push({
      page: row.page,
      date: dateHit.date,
      time,
      tran,
      mne,
      reference,
      description,
      amounts,
      rawLine: row.text,
    });
  }

  // แปลง candidates เป็น BankTransaction พร้อม Dual-Way Running Balance Reconciliation
  const transactions: BankTransaction[] = [];
  let prevBalance: number | null = acct.explicitBeginningBalance;

  const classifyDirection = (
    c: RawTxCandidate,
    txAmtToken: ParsedAmountToken,
    bal: number,
    prevBal: number | null
  ): 'debit' | 'credit' => {
    const amt = txAmtToken.absValue;

    // 1) ตรวจสมการยอดคงเหลือเทียบกับแถวก่อนหน้า (แม่นยำ 100% ทางคณิตศาสตร์!)
    if (prevBal !== null && amt > 0) {
      const diffIfCredit = Math.abs(round2(prevBal + amt) - bal);
      const diffIfDebit = Math.abs(round2(prevBal - amt) - bal);
      if (diffIfCredit <= 0.02 && diffIfDebit > 0.02) return 'credit';
      if (diffIfDebit <= 0.02 && diffIfCredit > 0.02) return 'debit';
    }

    // 2) เครื่องหมาย +/- หรือ DR/CR ที่พิมพ์มาใน PDF
    if (txAmtToken.signedHint) return txAmtToken.signedHint;

    // 3) พิกัด X ของคอลัมน์ Debit vs Credit จากหัวตาราง
    if (colLayout.debitX !== null && colLayout.creditX !== null) {
      const mid = (txAmtToken.x + txAmtToken.xEnd) / 2;
      const dDeb = Math.abs(mid - colLayout.debitX);
      const dCred = Math.abs(mid - colLayout.creditX);
      if (Math.abs(dDeb - dCred) >= 12) {
        return dCred < dDeb ? 'credit' : 'debit';
      }
    }

    // 4) รหัสประเภท (MNE) และคำสำคัญในรายละเอียด
    if (c.mne && MNE_DESC_MAP[c.mne]?.dir) return MNE_DESC_MAP[c.mne].dir!;
    if (/รับโอน|เงินเข้า|ฝาก|ดอกเบี้ย|deposit|credit|transfer\s*in|tr\s*fr|cr\b/i.test(c.rawLine)) return 'credit';
    if (/โอนออก|ถอน|ชำระ|จ่าย|ค่าธรรมเนียม|ภาษี|withdraw|debit|transfer\s*out|payment|fee|dr\b/i.test(c.rawLine)) return 'debit';
    return 'debit';
  };

  for (let idx = 0; idx < candidates.length; idx++) {
    const c = candidates[idx];
    const balToken = c.amounts[c.amounts.length - 1];
    const balance = balToken.signedHint === 'debit' ? -balToken.absValue : balToken.absValue;

    let debit = 0;
    let credit = 0;

    if (c.amounts.length >= 3) {
      // มี 3 ตัวเลขในแถว: [Debit, Credit, Balance]
      const a0 = c.amounts[c.amounts.length - 3].absValue;
      const a1 = c.amounts[c.amounts.length - 2].absValue;
      if (a0 > 0 && a1 === 0) {
        debit = a0;
      } else if (a1 > 0 && a0 === 0) {
        credit = a1;
      } else if (prevBalance !== null) {
        // ยืนยันด้วยสมการยอดคงเหลือ
        if (Math.abs(round2(prevBalance - a0 + a1) - balance) <= 0.02) {
          debit = a0;
          credit = a1;
        } else if (Math.abs(round2(prevBalance + a0 - a1) - balance) <= 0.02) {
          credit = a0;
          debit = a1;
        } else {
          debit = a0;
          credit = a1;
        }
      } else {
        debit = a0;
        credit = a1;
      }
    } else {
      const txTok = c.amounts[c.amounts.length - 2];
      const dir = classifyDirection(c, txTok, balance, prevBalance);
      if (dir === 'credit') credit = txTok.absValue;
      else debit = txTok.absValue;
    }

    const description =
      c.description ||
      (c.mne && MNE_DESC_MAP[c.mne]?.desc) ||
      (credit > 0 ? 'รับโอน / เงินฝากเข้า' : 'ถอนเงิน / โอนเงินออก');

    transactions.push({
      bank: detectedCode,
      page: c.page,
      date: c.date,
      time: c.time || undefined,
      tran: c.tran || undefined,
      mne: c.mne || undefined,
      reference: c.reference || undefined,
      debit: debit > 0 ? round2(debit) : null,
      credit: credit > 0 ? round2(credit) : null,
      balance: round2(balance),
      description,
    });

    prevBalance = balance;
  }

  // คำนวณยอดยกมาต้นงวด, ผลรวมฝาก/ถอน, ยอดคงเหลือปลายงวด และสรุปรายเดือน
  let beginningBalance = acct.explicitBeginningBalance ?? 0;
  if (acct.explicitBeginningBalance === null && transactions.length > 0) {
    const first = transactions[0];
    beginningBalance = round2(first.balance - (first.credit || 0) + (first.debit || 0));
  }

  let totalCredits = 0;
  let totalDebits = 0;
  const monthMap = new Map<string, MonthlySummary>();

  for (const tx of transactions) {
    const cr = tx.credit || 0;
    const dr = tx.debit || 0;
    totalCredits = round2(totalCredits + cr);
    totalDebits = round2(totalDebits + dr);

    const parts = tx.date.split('/');
    if (parts.length === 3) {
      const mKey = `${parts[2]}-${parts[1]}`;
      const cur = monthMap.get(mKey);
      if (cur) {
        cur.credits = round2(cur.credits + cr);
        cur.debits = round2(cur.debits + dr);
        cur.count += 1;
        cur.end_bal = tx.balance;
      } else {
        monthMap.set(mKey, {
          month: mKey,
          credits: round2(cr),
          debits: round2(dr),
          count: 1,
          end_bal: tx.balance,
        });
      }
    }
  }

  const monthlySummaries = Array.from(monthMap.values()).sort((a, b) => a.month.localeCompare(b.month));
  const endingBalance =
    transactions.length > 0
      ? transactions[transactions.length - 1].balance
      : acct.explicitEndingBalance ?? beginningBalance;
  const calculatedEnding = round2(beginningBalance + totalCredits - totalDebits);
  const discrepancy = round2(Math.abs(calculatedEnding - endingBalance));
  const isBalanced = transactions.length > 0 && discrepancy <= 0.05;

  const now = new Date();
  const pad2 = (n: number) => String(n).padStart(2, '0');
  const extractedAt = `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())} ${pad2(now.getHours())}:${pad2(now.getMinutes())}:${pad2(now.getSeconds())}`;

  return {
    account_info: {
      bank_code: detectedCode,
      bank_name: bankMeta.name,
      short_name: bankMeta.short_name,
      badge_class: bankMeta.badge_class,
      color: bankMeta.color,
      account_no: acct.account_no,
      account_name: acct.account_name,
      branch: acct.branch,
      total_pages: totalPages,
      extracted_at: extractedAt,
    },
    detected_bank: bankMeta,
    summary: {
      beginning_balance: beginningBalance,
      total_deposits: totalCredits,
      total_credits: totalCredits,
      total_withdrawals: totalDebits,
      total_debits: totalDebits,
      net_movement: round2(totalCredits - totalDebits),
      ending_balance: endingBalance,
      calculated_ending_balance: calculatedEnding,
      discrepancy,
      total_transactions: transactions.length,
      is_balanced: isBalanced,
      total_pages: totalPages,
      active_months: monthlySummaries.length,
    },
    monthly_summaries: monthlySummaries,
    transactions,
    excel_download_url: '',
    file_name: fileName,
    session_id: `local_${Date.now()}`,
  };
}

/** แปลงรายการ pdf.js textContent ของ 1 หน้า เป็นแถว PageRow โดยจัดกลุ่มจากพิกัด Y จริง (ไม่พึ่ง item.hasEOL) */
export function buildPageRowsFromTextItems(
  items: Array<{ str?: string; transform?: number[]; width?: number; height?: number }>,
  vpTransform: number[],
  pageNum: number,
  utilTransform?: (m1: number[], m2: number[]) => number[]
): PageRow[] {
  const mul = (m1: number[], m2: number[]): number[] => [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];

  const cells: TextCell[] = [];
  for (const it of items) {
    if (!it || typeof it.str !== 'string') continue;
    const text = it.str.replace(/\s+/g, ' ').trim();
    if (!text) continue;
    const m = Array.isArray(it.transform) && it.transform.length === 6 ? it.transform : [1, 0, 0, 1, 0, 0];
    const tx = utilTransform ? utilTransform(vpTransform, m) : mul(vpTransform, m);
    const x = tx[4];
    const y = tx[5];
    const size = Math.max(5, Math.hypot(tx[2], tx[3]) || Math.hypot(tx[0], tx[1]) || it.height || 9);
    const w = typeof it.width === 'number' && it.width > 0 ? it.width : text.length * size * 0.45;
    cells.push({ x, xEnd: x + w, y, text });
  }

  if (cells.length === 0) return [];

  // เรียงจากบนลงล่าง แล้วจัดกลุ่มแถวด้วยความต่าง Y <= 3.8 pt
  cells.sort((a, b) => a.y - b.y || a.x - b.x);
  const rowGroups: TextCell[][] = [];
  for (const cell of cells) {
    let matched: TextCell[] | null = null;
    for (let i = rowGroups.length - 1; i >= Math.max(0, rowGroups.length - 4); i--) {
      const grp = rowGroups[i];
      const avgY = grp.reduce((s, c) => s + c.y, 0) / grp.length;
      if (Math.abs(cell.y - avgY) <= 3.8) {
        matched = grp;
        break;
      }
      if (cell.y - avgY > 12) break;
    }
    if (matched) matched.push(cell);
    else rowGroups.push([cell]);
  }

  return rowGroups.map(grp => {
    grp.sort((a, b) => a.x - b.x);
    // รวมชิ้นข้อความที่ชิดกันมาก (<= 1.2pt) เป็น cell เดียวกัน และสร้าง text เต็มแถว
    const mergedCells: TextCell[] = [{ ...grp[0] }];
    for (let i = 1; i < grp.length; i++) {
      const prev = mergedCells[mergedCells.length - 1];
      const cur = grp[i];
      const gap = cur.x - prev.xEnd;
      if (gap <= 1.2 && gap >= -4) {
        prev.text += cur.text;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (gap <= 6 && /^[+-]$/.test(prev.text) && /^\d/.test(cur.text)) {
        prev.text += cur.text;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (gap <= 5 && /^[,.\-/:]$/.test(cur.text)) {
        prev.text += cur.text;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else {
        mergedCells.push({ ...cur });
      }
    }
    const avgY = grp.reduce((s, c) => s + c.y, 0) / grp.length;
    const text = mergedCells.map(c => c.text).join(' ').replace(/\s+/g, ' ').trim();
    return { page: pageNum, y: avgY, cells: mergedCells, text };
  });
}

/** อ่านและวิเคราะห์สเตทเมนต์จากไฟล์ PDF หรือรูปภาพแบบ 100% Client-Side (+ Auto OCR สำหรับไฟล์สแกน) */
export async function parseBankStatementPdf(
  file: File,
  pdfjsInstance: any,
  options: ParseStatementOptions = {}
): Promise<BankStatementData> {
  const bankCode = options.bankCode || 'AUTO';
  const onProgress = options.onProgress;
  const isImage = file.type.startsWith('image/') || /\.(png|jpe?g|webp|bmp)$/i.test(file.name);

  if (isImage) {
    onProgress?.('กำลังอ่านข้อความจากภาพสเตทเมนต์ด้วย OCR…');
    const ocrRows = await ocrImageFileToRows(file);
    return parseStatementRows(ocrRows, file.name, 1, bankCode);
  }

  onProgress?.('กำลังเปิดไฟล์สเตทเมนต์ PDF…');
  const ab = await file.arrayBuffer();
  const doc = await pdfjsInstance.getDocument({ data: new Uint8Array(ab) }).promise;
  const totalPages: number = doc.numPages;
  const allRows: PageRow[] = [];

  try {
    for (let p = 1; p <= totalPages; p++) {
      if (p === 1 || p % 5 === 0 || p === totalPages) {
        onProgress?.(`กำลังอ่านตารางรายการเดินบัญชี หน้า ${p}/${totalPages}…`);
      }
      const page = await doc.getPage(p);
      const vp = page.getViewport({ scale: 1 });
      const tc = await page.getTextContent();
      const pageRows = buildPageRowsFromTextItems(
        (tc.items || []) as any[],
        vp.transform,
        p,
        pdfjsInstance?.Util?.transform
      );
      allRows.push(...pageRows);
    }

    // ถ้าเป็น PDF สแกน (ไม่มี Text Layer เลย) → รัน OCR อัตโนมัติ (จำกัดทีละหน้าพร้อม progress)
    if (allRows.length < 5) {
      onProgress?.('ตรวจพบสเตทเมนต์ภาพสแกน กำลังอ่านอักษรด้วย OCR (ไทย+อังกฤษ)…');
      const ocrRows = await ocrScannedPdfPagesToRows(doc, totalPages, onProgress);
      return parseStatementRows(ocrRows, file.name, totalPages, bankCode);
    }

    onProgress?.('กำลังตรวจสอบกระทบยอดและสรุปรายเดือน…');
    return parseStatementRows(allRows, file.name, totalPages, bankCode);
  } finally {
    try { doc.destroy(); } catch { /* ignore */ }
  }
}

async function ocrCanvasToPageRows(canvas: HTMLCanvasElement, worker: any, pageNum: number): Promise<PageRow[]> {
  try {
    await worker.setParameters({ tessedit_pageseg_mode: '6' });
  } catch { /* ignore */ }
  const res: any = await Promise.race([
    worker.recognize(canvas, {}, { blocks: true }),
    new Promise<null>(resolve => setTimeout(() => resolve(null), 40000)),
  ]);
  if (!res?.data) return [];

  const cells: TextCell[] = [];
  const pushWord = (wd: any) => {
    const txt = String(wd?.text || '').replace(/\s+/g, ' ').trim();
    const b = wd?.bbox;
    if (!txt || !b || b.x1 <= b.x0 || b.y1 <= b.y0) return;
    cells.push({ x: b.x0, xEnd: b.x1, y: (b.y0 + b.y1) / 2, text: txt });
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
  }
  if (cells.length === 0) return [];

  cells.sort((a, b) => a.y - b.y || a.x - b.x);
  const groups: TextCell[][] = [];
  for (const cell of cells) {
    let matched: TextCell[] | null = null;
    for (let i = groups.length - 1; i >= Math.max(0, groups.length - 4); i--) {
      const avgY = groups[i].reduce((s, c) => s + c.y, 0) / groups[i].length;
      if (Math.abs(cell.y - avgY) <= 10) {
        matched = groups[i];
        break;
      }
    }
    if (matched) matched.push(cell);
    else groups.push([cell]);
  }
  return groups.map(g => {
    g.sort((a, b) => a.x - b.x);
    return {
      page: pageNum,
      y: g.reduce((s, c) => s + c.y, 0) / g.length,
      cells: g,
      text: g.map(c => c.text).join(' ').replace(/\s+/g, ' ').trim(),
    };
  });
}

async function ocrImageFileToRows(file: File): Promise<PageRow[]> {
  const url = URL.createObjectURL(file);
  let worker: any = null;
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = reject;
      el.src = url;
    });
    const canvas = document.createElement('canvas');
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext('2d')!;
    ctx.drawImage(img, 0, 0);
    const tesseractMod: any = await import('tesseract.js');
    const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
    if (!createWorker) return [];
    worker = await createWorker('tha+eng', 1, {
      workerPath: '/tesseract/worker.min.js',
      corePath: '/tesseract/',
      errorHandler: () => { /* ignore */ },
    });
    return await ocrCanvasToPageRows(canvas, worker, 1);
  } finally {
    if (worker) { try { await worker.terminate(); } catch { /* ignore */ } }
    URL.revokeObjectURL(url);
  }
}

async function ocrScannedPdfPagesToRows(
  doc: any,
  totalPages: number,
  onProgress?: (msg: string) => void
): Promise<PageRow[]> {
  const tesseractMod: any = await import('tesseract.js');
  const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
  if (!createWorker) return [];

  let worker: any = null;
  const rows: PageRow[] = [];
  try {
    worker = await createWorker('tha+eng', 1, {
      workerPath: '/tesseract/worker.min.js',
      corePath: '/tesseract/',
      errorHandler: () => { /* ignore */ },
    });
    for (let p = 1; p <= totalPages; p++) {
      onProgress?.(`กำลังอ่านหน้าสแกนด้วย OCR หน้า ${p}/${totalPages}…`);
      const page = await doc.getPage(p);
      const vp = page.getViewport({ scale: 2.2 });
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.ceil(vp.width));
      canvas.height = Math.max(1, Math.ceil(vp.height));
      const ctx = canvas.getContext('2d', { willReadFrequently: true });
      if (!ctx) continue;
      ctx.fillStyle = '#FFFFFF';
      ctx.fillRect(0, 0, canvas.width, canvas.height);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
      const pageRows = await ocrCanvasToPageRows(canvas, worker, p);
      rows.push(...pageRows);
    }
    return rows;
  } finally {
    if (worker) { try { await worker.terminate(); } catch { /* ignore */ } }
  }
}

// ---------------------------------------------------------------------------
// Styled 2-Tab Excel Workbook Generator (รายการเดินบัญชี + สรุปรายเดือน)
// ---------------------------------------------------------------------------

// eslint-disable-next-line no-control-regex
const escXml = (s: string) =>
  String(s ?? '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');

export async function buildBankStatementExcelBlob(data: BankStatementData): Promise<Blob> {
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

  const colL = (c: number) => String.fromCharCode(65 + c);
  const strC = (r: number, c: number, txt: string, s: number) => `<c r="${colL(c)}${r}" t="s" s="${s}"><v>${sId(txt)}</v></c>`;
  const numC = (r: number, c: number, v: number, s: number) => `<c r="${colL(c)}${r}" s="${s}"><v>${Number.isInteger(v) ? v : v.toFixed(2)}</v></c>`;
  const frmC = (r: number, c: number, f: string, v: number, s: number) => `<c r="${colL(c)}${r}" s="${s}"><f>${escXml(f)}</f><v>${v.toFixed(2)}</v></c>`;
  const blkC = (r: number, c: number, s: number) => `<c r="${colL(c)}${r}" s="${s}"/>`;

  const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>
  <fonts count="5">
    <font><sz val="13"/><name val="TH Sarabun New"/></font>
    <font><b/><sz val="16"/><name val="TH Sarabun New"/></font>
    <font><b/><sz val="13"/><name val="TH Sarabun New"/></font>
    <font><b/><sz val="13"/><color rgb="FFBE123C"/><name val="TH Sarabun New"/></font>
    <font><b/><sz val="13"/><color rgb="FF047857"/><name val="TH Sarabun New"/></font>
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
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="11">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="3" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="2" fillId="3" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>`;

  // ---- SHEET 1: รายการเดินบัญชี (11 Columns matching UI) ----
  const s1Rows: string[] = [];
  const s1Merges = ['A1:K1', 'A2:K2', 'A3:K3', 'A4:K4', 'A5:K5'];
  s1Rows.push(`<row r="1" ht="26" customHeight="1">${strC(1, 0, `รายการเดินบัญชีธนาคาร — ${data.account_info.bank_name}`, 1)}</row>`);
  s1Rows.push(`<row r="2" ht="21" customHeight="1">${strC(2, 0, `เลขที่บัญชี: ${data.account_info.account_no || '-'}   |   ชื่อบัญชี: ${data.account_info.account_name || '-'}`, 2)}</row>`);
  s1Rows.push(`<row r="3" ht="21" customHeight="1">${strC(3, 0, `สาขา: ${data.account_info.branch || '-'}   |   จำนวนหน้า: ${data.account_info.total_pages} หน้า   |   จำนวนรายการ: ${data.transactions.length} รายการ`, 2)}</row>`);
  s1Rows.push(`<row r="4" ht="21" customHeight="1">${strC(4, 0, `ยอดยกมาต้นงวด: ${data.summary.beginning_balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}   |   ยอดคงเหลือปลายงวด: ${data.summary.ending_balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}`, 2)}</row>`);
  s1Rows.push(`<row r="5" ht="10" customHeight="1"/>`);

  const hdrs1 = ['#', 'วันที่', 'เวลา', 'รหัส', 'ประเภท', 'เลขอ้างอิง', 'เงินออก (ถอน)', 'เงินเข้า (ฝาก)', 'ยอดคงเหลือ', 'รายละเอียด', 'หน้า'];
  s1Rows.push(`<row r="6" ht="26" customHeight="1">${hdrs1.map((h, i) => strC(6, i, h, 3)).join('')}</row>`);

  const dataStart1 = 7;
  data.transactions.forEach((tx, idx) => {
    const r = dataStart1 + idx;
    const cells = [
      numC(r, 0, idx + 1, 4),
      strC(r, 1, tx.date || '', 4),
      strC(r, 2, tx.time || '-', 4),
      strC(r, 3, tx.tran || '-', 4),
      strC(r, 4, tx.mne || '-', 4),
      strC(r, 5, tx.reference || '-', 4),
      tx.debit ? numC(r, 6, tx.debit, 7) : blkC(r, 6, 6),
      tx.credit ? numC(r, 7, tx.credit, 8) : blkC(r, 7, 6),
      numC(r, 8, tx.balance, 6),
      strC(r, 9, tx.description || '-', 5),
      strC(r, 10, `p.${tx.page}`, 4),
    ];
    s1Rows.push(`<row r="${r}" ht="21" customHeight="1">${cells.join('')}</row>`);
  });

  const dataEnd1 = dataStart1 + data.transactions.length - 1;
  const totalRow1 = Math.max(dataStart1, dataEnd1 + 1);
  if (data.transactions.length > 0) {
    const totDeb = data.summary.total_debits || data.summary.total_withdrawals || 0;
    const totCred = data.summary.total_credits || data.summary.total_deposits || 0;
    s1Rows.push(
      `<row r="${totalRow1}" ht="25" customHeight="1">`
      + strC(totalRow1, 0, 'รวมทั้งหมด', 9)
      + [1, 2, 3, 4, 5].map(c => blkC(totalRow1, c, 9)).join('')
      + frmC(totalRow1, 6, `SUM(G${dataStart1}:G${dataEnd1})`, totDeb, 10)
      + frmC(totalRow1, 7, `SUM(H${dataStart1}:H${dataEnd1})`, totCred, 10)
      + numC(totalRow1, 8, data.summary.ending_balance, 10)
      + blkC(totalRow1, 9, 9)
      + blkC(totalRow1, 10, 9)
      + `</row>`
    );
    s1Merges.push(`A${totalRow1}:F${totalRow1}`);
  }

  const sheet1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:K${totalRow1}"/>
  <sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="6" topLeftCell="A7" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>
    <col min="1" max="1" width="8" customWidth="1"/>
    <col min="2" max="2" width="13" customWidth="1"/>
    <col min="3" max="3" width="9" customWidth="1"/>
    <col min="4" max="4" width="9" customWidth="1"/>
    <col min="5" max="5" width="10" customWidth="1"/>
    <col min="6" max="6" width="17" customWidth="1"/>
    <col min="7" max="7" width="18" customWidth="1"/>
    <col min="8" max="8" width="18" customWidth="1"/>
    <col min="9" max="9" width="18" customWidth="1"/>
    <col min="10" max="10" width="38" customWidth="1"/>
    <col min="11" max="11" width="9" customWidth="1"/>
  </cols>
  <sheetData>${s1Rows.join('')}</sheetData>
  <mergeCells count="${s1Merges.length}">${s1Merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>
  <pageMargins left="0.35" right="0.35" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>
  <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

  // ---- SHEET 2: สรุปรายเดือน & กระทบยอด ----
  const s2Rows: string[] = [];
  const s2Merges = ['A1:F1', 'A2:F2'];
  s2Rows.push(`<row r="1" ht="26" customHeight="1">${strC(1, 0, `สรุปรายเดือนและการกระทบยอด — ${data.account_info.bank_name}`, 1)}</row>`);
  s2Rows.push(`<row r="2" ht="21" customHeight="1">${strC(2, 0, `เลขที่บัญชี: ${data.account_info.account_no || '-'}   |   ชื่อบัญชี: ${data.account_info.account_name || '-'}`, 2)}</row>`);
  s2Rows.push(`<row r="3" ht="10" customHeight="1"/>`);

  const hdrs2 = ['ปี-เดือน (งวด)', 'จำนวนรายการ', 'เงินเข้า (Total Credit)', 'เงินออก (Total Debit)', 'เปลี่ยนแปลงสุทธิ (Net)', 'ยอดคงเหลือสิ้นเดือน'];
  s2Rows.push(`<row r="4" ht="26" customHeight="1">${hdrs2.map((h, i) => strC(4, i, h, 3)).join('')}</row>`);

  const mStart = 5;
  data.monthly_summaries.forEach((m, idx) => {
    const r = mStart + idx;
    const net = round2(m.credits - m.debits);
    s2Rows.push(
      `<row r="${r}" ht="21" customHeight="1">`
      + strC(r, 0, m.month, 4)
      + numC(r, 1, m.count, 4)
      + numC(r, 2, m.credits, 8)
      + numC(r, 3, m.debits, 7)
      + frmC(r, 4, `C${r}-D${r}`, net, 6)
      + numC(r, 5, m.end_bal, 6)
      + `</row>`
    );
  });

  const mEnd = mStart + data.monthly_summaries.length - 1;
  let cursor2 = mStart + data.monthly_summaries.length;
  if (data.monthly_summaries.length > 0) {
    const totCred = data.summary.total_credits || data.summary.total_deposits || 0;
    const totDeb = data.summary.total_debits || data.summary.total_withdrawals || 0;
    s2Rows.push(
      `<row r="${cursor2}" ht="25" customHeight="1">`
      + strC(cursor2, 0, 'รวมทุกงวด', 9)
      + frmC(cursor2, 1, `SUM(B${mStart}:B${mEnd})`, data.transactions.length, 9)
      + frmC(cursor2, 2, `SUM(C${mStart}:C${mEnd})`, totCred, 10)
      + frmC(cursor2, 3, `SUM(D${mStart}:D${mEnd})`, totDeb, 10)
      + frmC(cursor2, 4, `C${cursor2}-D${cursor2}`, round2(totCred - totDeb), 10)
      + numC(cursor2, 5, data.summary.ending_balance, 10)
      + `</row>`
    );
    cursor2++;
  }

  // ตารางการกระทบยอดด้านล่าง Sheet 2
  cursor2 += 1;
  const auditStart = cursor2;
  s2Rows.push(`<row r="${cursor2}" ht="24" customHeight="1">${strC(cursor2, 0, 'การพิสูจน์ยอดทางบัญชี (Reconciliation Audit)', 3)}${blkC(cursor2, 1, 3)}${blkC(cursor2, 2, 3)}</row>`);
  s2Merges.push(`A${cursor2}:C${cursor2}`);
  cursor2++;
  const auditItems: Array<[string, number]> = [
    ['ยอดยกมาต้นงวด (Beginning Balance)', data.summary.beginning_balance],
    ['บวก: เงินฝาก/โอนเข้าสะสม (Total Credits)', data.summary.total_credits || data.summary.total_deposits || 0],
    ['หัก: เงินถอน/โอนออกสะสม (Total Debits)', data.summary.total_debits || data.summary.total_withdrawals || 0],
    ['ยอดคงเหลือคำนวณได้ (Calculated Ending)', data.summary.calculated_ending_balance ?? data.summary.ending_balance],
    ['ยอดคงเหลือปลายงวดตามเอกสาร (Printed Ending)', data.summary.ending_balance],
    ['ผลต่างการกระทบยอด (Discrepancy)', data.summary.discrepancy ?? 0],
  ];
  for (const [label, val] of auditItems) {
    s2Rows.push(`<row r="${cursor2}" ht="21" customHeight="1">${strC(cursor2, 0, label, 5)}${blkC(cursor2, 1, 5)}${numC(cursor2, 2, val, 6)}</row>`);
    s2Merges.push(`A${cursor2}:B${cursor2}`);
    cursor2++;
  }
  void auditStart;

  const sheet2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:F${cursor2}"/>
  <sheetViews><sheetView workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>
    <col min="1" max="1" width="22" customWidth="1"/>
    <col min="2" max="2" width="18" customWidth="1"/>
    <col min="3" max="3" width="22" customWidth="1"/>
    <col min="4" max="4" width="22" customWidth="1"/>
    <col min="5" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="22" customWidth="1"/>
  </cols>
  <sheetData>${s2Rows.join('')}</sheetData>
  <mergeCells count="${s2Merges.length}">${s2Merges.map(m => `<mergeCell ref="${m}"/>`).join('')}</mergeCells>
  <pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.2" footer="0.2"/>
  <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>`;

  const sharedStringsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${strings
    .map(s => `<si><t xml:space="preserve">${escXml(s)}</t></si>`)
    .join('')}</sst>`;

  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
</Types>`);
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`);
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
</Relationships>`);
  zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="รายการเดินบัญชี" sheetId="1" r:id="rId1"/>
    <sheet name="สรุปรายเดือน" sheetId="2" r:id="rId2"/>
  </sheets>
</workbook>`);
  zip.file('xl/styles.xml', stylesXml);
  zip.file('xl/sharedStrings.xml', sharedStringsXml);
  zip.file('xl/worksheets/sheet1.xml', sheet1Xml);
  zip.file('xl/worksheets/sheet2.xml', sheet2Xml);

  return await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}
