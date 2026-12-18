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
  TN: { desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  TD: { desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  WN: { desc: 'ถอนเงิน/ชำระค่าสินค้าหรือบริการ', dir: 'debit' },
  WD: { desc: 'ถอนเงินสด (Cash Withdrawal)', dir: 'debit' },
  CW: { desc: 'ถอนเงินสด (Cash Withdrawal)', dir: 'debit' },
  AW: { desc: 'ถอนเงินผ่านตู้ ATM', dir: 'debit' },
  AT: { desc: 'รายการผ่านตู้ ATM' },
  DP: { desc: 'ฝากเงินสด (Cash Deposit)', dir: 'credit' },
  CD: { desc: 'ฝากเงินสด (Cash Deposit)', dir: 'credit' },
  DN: { desc: 'รับฝากเงิน/เงินโอนเข้า', dir: 'credit' },
  BD: { desc: 'รายการปรับปรุงยอดเข้าย้อนหลัง (Backdate Credit)', dir: 'credit' },
  AD: { desc: 'ฝากเงินผ่านตู้ CDM/ATM', dir: 'credit' },
  IN: { desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  IT: { desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  INT: { desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  WT: { desc: 'ภาษีหัก ณ ที่จ่ายดอกเบี้ย (Withholding Tax)', dir: 'debit' },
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

// ตารางแปลงรหัสรายการ 4 หลักของธนาคารกรุงศรีอยุธยา (BAY TRAN Code → ประเภท MNE + คำอธิบายมาตรฐาน)
const BAY_TRAN_MAP: Record<string, { mne: string; desc: string; dir: 'debit' | 'credit' }> = {
  // 16xx: รายการถอน / โอนออก / ชำระค่าสินค้า (Debit)
  '1601': { mne: 'WD', desc: 'ถอนเงินสด (Cash Withdrawal)', dir: 'debit' },
  '1602': { mne: 'WN', desc: 'ถอนเงิน/ชำระค่าสินค้าหรือบริการ', dir: 'debit' },
  '1603': { mne: 'WD', desc: 'ถอนเงิน/จ่ายเช็ค (Withdrawal)', dir: 'debit' },
  '1604': { mne: 'WN', desc: 'ถอนเงิน/ชำระค่าสินค้าหรือบริการ', dir: 'debit' },
  '1610': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1611': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1612': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1613': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1614': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1615': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1616': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1618': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1619': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1620': { mne: 'AT', desc: 'ถอนเงินผ่านตู้ ATM (ATM Withdrawal)', dir: 'debit' },
  '1621': { mne: 'AT', desc: 'ถอนเงินผ่านตู้ ATM (ATM Withdrawal)', dir: 'debit' },
  '1622': { mne: 'AT', desc: 'ถอนเงินผ่านตู้ ATM (ATM Withdrawal)', dir: 'debit' },
  '1630': { mne: 'BP', desc: 'ชำระค่าสินค้า/บริการ (Bill Payment)', dir: 'debit' },
  '1631': { mne: 'BP', desc: 'ชำระค่าสินค้า/บริการ (Bill Payment)', dir: 'debit' },
  '1640': { mne: 'FE', desc: 'ค่าธรรมเนียมธนาคาร (Bank Fee)', dir: 'debit' },
  '1650': { mne: 'FE', desc: 'ค่าธรรมเนียมธนาคาร (Bank Fee)', dir: 'debit' },
  '1660': { mne: 'WT', desc: 'ภาษีหัก ณ ที่จ่ายดอกเบี้ย (Withholding Tax)', dir: 'debit' },
  '1670': { mne: 'WT', desc: 'ภาษีหัก ณ ที่จ่ายดอกเบี้ย (Withholding Tax)', dir: 'debit' },
  '1680': { mne: 'DR', desc: 'รายการหักบัญชี/ปรับปรุงเดบิต (Debit)', dir: 'debit' },
  '1690': { mne: 'DR', desc: 'รายการหักบัญชี/ปรับปรุงเดบิต (Debit)', dir: 'debit' },
  // 17xx: รายการฝาก / โอนเข้า / ดอกเบี้ย (Credit)
  '1701': { mne: 'DP', desc: 'ฝากเงินสด (Cash Deposit)', dir: 'credit' },
  '1702': { mne: 'DN', desc: 'รับฝากเงิน/เงินโอนเข้าบัญชี', dir: 'credit' },
  '1703': { mne: 'CL', desc: 'ฝากเช็คเรียกเก็บ (Cheque Deposit)', dir: 'credit' },
  '1710': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1711': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1712': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1713': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1714': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1715': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1716': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1718': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1719': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1720': { mne: 'AD', desc: 'ฝากเงินผ่านตู้ CDM/ATM', dir: 'credit' },
  '1721': { mne: 'AD', desc: 'ฝากเงินผ่านตู้ CDM/ATM', dir: 'credit' },
  '1740': { mne: 'IN', desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  '1750': { mne: 'IN', desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  '1780': { mne: 'CR', desc: 'รายการเครดิต/ปรับปรุงเงินเข้า (Credit)', dir: 'credit' },
  '1790': { mne: 'CR', desc: 'รายการเครดิต/ปรับปรุงเงินเข้า (Credit)', dir: 'credit' },
  // กลุ่มรหัสอื่นๆ ของ BAY
  '1101': { mne: 'DP', desc: 'ฝากเงินสด (Cash Deposit)', dir: 'credit' },
  '1102': { mne: 'DN', desc: 'รับฝากเงิน/เงินโอนเข้า', dir: 'credit' },
  '1112': { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)', dir: 'credit' },
  '1201': { mne: 'WD', desc: 'ถอนเงินสด (Cash Withdrawal)', dir: 'debit' },
  '1202': { mne: 'WN', desc: 'ถอนเงิน/ชำระค่าสินค้าหรือบริการ', dir: 'debit' },
  '1212': { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)', dir: 'debit' },
  '1501': { mne: 'FE', desc: 'ค่าธรรมเนียมธนาคาร (Bank Fee)', dir: 'debit' },
  '1502': { mne: 'FE', desc: 'ค่าธรรมเนียมธนาคาร (Bank Fee)', dir: 'debit' },
  '1801': { mne: 'IN', desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  '1802': { mne: 'IN', desc: 'ดอกเบี้ยรับ (Interest)', dir: 'credit' },
  '1811': { mne: 'WT', desc: 'ภาษีหัก ณ ที่จ่ายดอกเบี้ย (Withholding Tax)', dir: 'debit' },
  '1812': { mne: 'WT', desc: 'ภาษีหัก ณ ที่จ่ายดอกเบี้ย (Withholding Tax)', dir: 'debit' },
  '1901': { mne: 'BD', desc: 'รายการปรับปรุงยอดเข้าย้อนหลัง (Backdate Credit)', dir: 'credit' },
  '1902': { mne: 'BD', desc: 'รายการปรับปรุงยอดเข้าย้อนหลัง (Backdate Credit)', dir: 'credit' },
};

/** แปลงรหัส TRAN 4 หลักของกรุงศรี (BAY) เป็นประเภทและคำอธิบายมาตรฐาน */
export function resolveBayTranInfo(
  tran: string,
  mne: string,
  dir: 'debit' | 'credit'
): { mne: string; desc: string } {
  if (tran && BAY_TRAN_MAP[tran]) {
    const info = BAY_TRAN_MAP[tran];
    return { mne: info.mne, desc: info.desc };
  }
  if (mne && MNE_DESC_MAP[mne]) {
    return { mne, desc: MNE_DESC_MAP[mne].desc };
  }
  if (tran) {
    if (tran.startsWith('16')) {
      return tran.endsWith('2') && !tran.startsWith('161')
        ? { mne: 'WN', desc: 'ถอนเงิน/ชำระค่าสินค้าหรือบริการ' }
        : { mne: 'TW', desc: 'โอนเงินออก (Transfer Out)' };
    }
    if (tran.startsWith('17')) {
      return tran.endsWith('2') && !tran.startsWith('171')
        ? { mne: 'DN', desc: 'รับฝากเงิน/เงินโอนเข้าบัญชี' }
        : { mne: 'TN', desc: 'โอนเงินเข้า (Transfer In)' };
    }
  }
  return dir === 'credit'
    ? { mne: mne || 'TN', desc: 'โอนเงินเข้า (Transfer In)' }
    : { mne: mne || 'TW', desc: 'โอนเงินออก (Transfer Out)' };
}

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

/** แยกวันที่จากต้นบรรทัด (รองรับ DD/MM/YYYY, DD-MM-YY, DD.MM.YYYY, 6 หลัก DDMMYY เช่น 141026, DD MMM YYYY, ไทย DD ม.ค. 68) และแปลงเป็น DD/MM/YYYY */
export function extractDateFromRow(text: string): { date: string; rest: string; matchEnd: number } | null {
  const s = text.replace(/^[|.,:;'"\-_~`«»‘’“”()[\]=*+!?\s]+/, '').trim();
  const fixD = (v: string) =>
    v
      .replace(/[OoQD]/g, '0')
      .replace(/[Il|!]/g, '1')
      .replace(/[Ss]/g, '5')
      .replace(/B/g, '8')
      .replace(/Z/g, '2');

  const d0 = '[0-3OoQD1Il|!Z]';
  const dAny = '[0-9OoQDIl|!SsBZ]';
  const m0 = '[01OoQDIl|!]';
  const sep = '[\\/\\-.|\\\\,:]';

  // 1) DD/MM/YYYY หรือ DD-MM-YYYY หรือ DD.MM.YYYY หรือ DD/MM/YY (รองรับเครื่องหมายคั่นเพี้ยนจาก OCR และเวลาติดกันเช่น 04/01/251539)
  const mNum = s.match(
    new RegExp(`^(?:\\d{1,4}\\s+)?(${d0}${dAny}|\\d)${sep}(${m0}${dAny}|\\d)${sep}(${dAny}{2,4})(?=[\\s.,;:)\\]]|$|\\d{2}:|\\d{4}\\b)`)
  );
  if (mNum) {
    const dd = parseInt(fixD(mNum[1]), 10);
    const mm = parseInt(fixD(mNum[2]), 10);
    const yyRaw = fixD(mNum[3]);
    const yyNum = parseInt(normalizeYear(yyRaw), 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12 && yyNum >= 1995 && yyNum <= 2035) {
      const date = `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yyNum}`;
      return { date, rest: s.slice(mNum[0].length).replace(/^[.,;:)\]]+/, '').trim(), matchEnd: mNum[0].length };
    }
  }
  // 1b) วันที่ 6 หลัก/8 หลักไม่มีเครื่องหมายคั่น หรือเครื่องหมายคั่นหลุด 1 ตัว (เช่น BAY รูปแบบใหม่ "141026", "151026", "14/1026", "1410/26", "14102026")
  const mCompact = s.match(
    new RegExp(`^(${d0}${dAny})[\\/\\-.]?(${m0}${dAny})[\\/\\-.]?(${dAny}{2}(?:${dAny}{2})?)(?=[\\s.,;:)\\]]|$)`)
  );
  if (mCompact) {
    const dd = parseInt(fixD(mCompact[1]), 10);
    const mm = parseInt(fixD(mCompact[2]), 10);
    const yyRaw = fixD(mCompact[3]);
    const yyNum = parseInt(normalizeYear(yyRaw), 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12 && yyNum >= 2010 && yyNum <= 2035) {
      const date = `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yyNum}`;
      return { date, rest: s.slice(mCompact[0].length).replace(/^[.,;:)\]]+/, '').trim(), matchEnd: mCompact[0].length };
    }
  }
  // 1c) กรณี OCR อ่านเครื่องหมาย "/" ใน DD/MM/YY เป็น "1", "I", "l", "|" (ทั้ง 2 ตัวหรือ 1 ตัว เช่น "04101125", "11/05125", "14105/25")
  const mSlashAsOne = s.match(
    new RegExp(`^(${d0}${dAny})[\\/\\-.1Il|](${m0}${dAny})[\\/\\-.1Il|](${dAny}{2})(?=[\\s.,;:)\\]]|$)`)
  );
  if (mSlashAsOne) {
    const dd = parseInt(fixD(mSlashAsOne[1]), 10);
    const mm = parseInt(fixD(mSlashAsOne[2]), 10);
    const yyNum = parseInt(normalizeYear(fixD(mSlashAsOne[3])), 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12 && yyNum >= 2010 && yyNum <= 2035) {
      const date = `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yyNum}`;
      return { date, rest: s.slice(mSlashAsOne[0].length).replace(/^[.,;:)\]]+/, '').trim(), matchEnd: mSlashAsOne[0].length };
    }
  }
  // 1d) กรณีวันที่ 6 หลักของ BAY มีช่องว่างหลุดด้านใน (เช่น "15 1026 1602 WN" หรือ "1510 26 1602 WN")
  const mSplitCompact = s.match(
    new RegExp(`^(${d0}${dAny})\\s?(${m0}${dAny})\\s?(${dAny}{2})(?=\\s+(?:1[1-9]\\d{2}|[0-2]\\d{3})\\b)`)
  );
  if (mSplitCompact) {
    const dd = parseInt(fixD(mSplitCompact[1]), 10);
    const mm = parseInt(fixD(mSplitCompact[2]), 10);
    const yyNum = parseInt(normalizeYear(fixD(mSplitCompact[3])), 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12 && yyNum >= 2010 && yyNum <= 2035) {
      const date = `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yyNum}`;
      return { date, rest: s.slice(mSplitCompact[0].length).trim(), matchEnd: mSplitCompact[0].length };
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
  // รูปแบบจำนวนเงิน:
  // 1) ปกติ: [-+]? 1,234.56 [+-–—]? หรือคอมม่าจาง (5761,564.32) หรือ DR/CR
  // 2) จุดทศนิยมจางเป็นช่องว่างพร้อมเครื่องหมาย +/- (เช่น "846 00-", "1,750 00-", "250,000 00+")
  // 3) จุดทศนิยมจางเป็นช่องว่างในยอดหลักพันขึ้นไปที่มีจุลภาค (เช่น "589,511 76", "4,630,627 38")
  // ป้องกันการจับวันที่แบบจุด (04.01.25) ด้วย (?<!\d[.,/-])(?<![\d/]) แต่ยังคงจับ .669,050.00- ได้หากมีจุดขยะนำหน้า
  const amtPattern =
    /(?<!\d[.,/-])(?<![\d/])(?:([+\-–—]?\s?\d+(?:[,.]\d{3,6})*[.,]\s?\d{2})(\s?[+\-–—](?!\s?\d)|(?:\s*(?:DR|CR)))?|([+\-–—]?\d{1,3}(?:[,.]\d{3})*)\s+(\d{2})(\s?[+\-–—](?!\s?\d))|(\d{1,3}(?:,\d{3})+)\s+(\d{2})(?=\s|$))(?![\d]|[.,]\d)/gi;

  for (const cell of row.cells) {
    if (dateEndX > 0 && cell.xEnd <= dateEndX + 0.5) continue;
    // แก้ตัวอักษรที่ OCR อ่านเพี้ยนจากตัวเลขเฉพาะ token ที่เป็นรูปแบบยอดเงินชัดเจนเท่านั้น
    // (เช่น 2,149.OO- → 2,149.00-, 589,5ll.76 → 589,511.76, 669,0S0.00- → 669,050.00-, 223.3B- → 223.38-, 669'050:00- → 669,050.00-)
    const normalizedCellText = cell.text
      .replace(/(?<=\d)['`](?=\d{3}[.,:]\d{2})/g, ',')
      .replace(/(?<=\d,\d{3})[:;](?=\d{2}(?:\s?[+\-–—]|\s|$))/g, '.')
      .replace(/(?<=\d)[:;](?=\d{2}\s?[+\-–—])/g, '.')
      .replace(
        /(?<![A-Za-z0-9])([+\-–—]?[0-9OoIlSsB]+(?:[,.][0-9OoIlSsB]{3,6})*[.,][0-9OoIlSsB]{2}[+\-–—]?)(?![A-Za-z0-9])/g,
        tok => {
          const digitCount = (tok.match(/\d/g) || []).length;
          if (digitCount < 2) return tok;
          return tok
            .replace(/[Oo]/g, '0')
            .replace(/[Il]/g, '1')
            .replace(/[Ss]/g, '5')
            .replace(/B/g, '8');
        }
      );
    let m: RegExpExecArray | null;
    amtPattern.lastIndex = 0;
    while ((m = amtPattern.exec(normalizedCellText)) !== null) {
      let signPrefix = '';
      let intPart = '';
      let decPart = '';
      let suffix = '';

      if (m[1]) {
        const rawToken = m[1].replace(/\s+/g, '');
        signPrefix = /^[\-–—]/.test(rawToken) ? '-' : rawToken.startsWith('+') ? '+' : '';
        const unsigned = rawToken.replace(/^[+\-–—]/, '');
        const decSepIdx = unsigned.length - 3;
        if (decSepIdx < 1 || (unsigned[decSepIdx] !== '.' && unsigned[decSepIdx] !== ',')) continue;
        intPart = unsigned.slice(0, decSepIdx).replace(/[,.]/g, '');
        decPart = unsigned.slice(decSepIdx + 1);
        suffix = (m[2] || '').trim().toUpperCase();
      } else if (m[3] && m[4]) {
        const rawInt = m[3].replace(/\s+/g, '');
        signPrefix = /^[\-–—]/.test(rawInt) ? '-' : rawInt.startsWith('+') ? '+' : '';
        intPart = rawInt.replace(/^[+\-–—]/, '').replace(/[,.]/g, '');
        decPart = m[4];
        suffix = (m[5] || '').trim().toUpperCase();
      } else if (m[6] && m[7]) {
        intPart = m[6].replace(/[,.]/g, '');
        decPart = m[7];
      } else {
        continue;
      }

      if (!/^\d+$/.test(intPart) || !/^\d{2}$/.test(decPart)) continue;
      const val = parseFloat(`${intPart}.${decPart}`);
      if (!Number.isFinite(val)) continue;
      let signedHint: 'debit' | 'credit' | null = null;
      if (signPrefix === '-' || suffix === '-' || suffix === '–' || suffix === '—' || suffix === 'DR') signedHint = 'debit';
      else if (signPrefix === '+' || suffix === '+' || suffix === 'CR') signedHint = 'credit';

      // ประมาณพิกัด X ของ token ภายใน cell
      const frac = normalizedCellText.length > 0 ? m.index / normalizedCellText.length : 0;
      const fracEnd = normalizedCellText.length > 0 ? (m.index + m[0].length) / normalizedCellText.length : 1;
      const cellW = Math.max(1, cell.xEnd - cell.x);
      out.push({
        raw: cell.text.slice(m.index, m.index + m[0].length) || m[0],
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

  // รวบรวมแถวส่วนหัว (15 แถวแรกของหน้า 1..5 และ 2 หน้าสุดท้าย) เพื่อป้องกันกรณีหน้า 1 สแกนไม่ชัดแต่หน้าอื่นชัด
  const headerRows: PageRow[] = [];
  const pagesToInspect = new Set<number>();
  for (let p = 1; p <= Math.min(totalPages, 5); p++) pagesToInspect.add(p);
  if (totalPages > 5) {
    pagesToInspect.add(totalPages - 1);
    pagesToInspect.add(totalPages);
  }
  const perPageCount = new Map<number, number>();
  for (const r of rows) {
    if (!pagesToInspect.has(r.page)) continue;
    const cnt = perPageCount.get(r.page) || 0;
    if (cnt >= 15) continue;
    perPageCount.set(r.page, cnt + 1);
    headerRows.push(r);
  }
  const headerText = headerRows.map(r => r.text).join('\n');

  // 1) เลขที่บัญชี
  const accLabeled =
    page1Text.match(/(?:Account\s*(?:Number|No\.?)|A\/C\s*No\.?|เลขที่บัญชี|เลขบัญชี)\s*[:.]?\s*([0-9Xx*]{3}\s*[-\s]\s*[0-9Xx*]{1,2}\s*[-\s]\s*[0-9Xx*]{4,6}\s*[-\s]\s*[0-9Xx*]{1}|[0-9Xx*]{3}-[0-9Xx*]{6}-[0-9Xx*]{1}|[0-9]{10,12})/i)
    || fullTopText.match(/\b(\d{3}-\d{1}-\d{5}-\d{1})\b/)
    || fullTopText.match(/\b(\d{3}-\d{6}-\d{1})\b/)
    || fullTopText.match(/\b(\d{3}-\d{1}-\d{4}-\d{2})\b/)
    || headerText.match(/(?:A\/C\s*NO\.?|ACCOUNT-?NO\.?)\s*[:.]?\s*(\d{3}\s*-\s*\d{1}\s*-\s*\d{5}\s*-\s*\d{1})/i);
  const account_no = accLabeled ? accLabeled[1].replace(/\s+/g, '') : '-';

  // รหัสสาขา 4 หลักจากหัวเอกสาร เช่น "BR.0464-F3" หรือ "A/C BR. : 0464"
  const mBrCode =
    headerText.match(/\bA\/C\s*BR\.?\s*[:.]?\s*0?(\d{3,4})\b/i)
    || headerText.match(/\bBR\.?\s*[:.]?\s*(\d{4})(?:-[A-Z0-9]+)?\b/i);
  const branchCode = mBrCode ? mBrCode[1].padStart(4, '0') : '';

  // 2) สาขา (รองรับทั้งป้าย "Branch: ...", รูปแบบลงท้ายด้วย BRANCH เช่น "LOTUS'S PATTAYA (NORTH) BRANCH", และรหัสในวงเล็บ "(0464)")
  let branch = '';
  for (const r of headerRows) {
    if (extractDateFromRow(r.text)) continue;
    const cleanedLine = r.text
      .replace(/(?:REPORT-?NO\.?\s*\S+|BANK\s+OF\s+AYUDHYA[,\s]*LTD\.?)/gi, ' ')
      .replace(/(?:PAGE-?NO\.?|Account\s*(?:No|Number|Type)|Currency|Statement|Period|Page|เลขที่บัญชี|ประเภทบัญชี|สกุลเงิน|หน้า)\b.*$/i, '')
      .replace(/\s+/g, ' ')
      .trim();
    if (!cleanedLine) continue;

    // 2a) ชื่อสาขาที่ลงท้ายด้วยคำว่า BRANCH (แบบฟอร์มกรุงศรี BAY: "LOTUS'S PATTAYA (NORTH) BRANCH")
    const mSuffixBranch = cleanedLine.match(/^([A-Z0-9ก-๛][A-Z0-9ก-๛\s'.,\-()/]{2,65}?)\s+BRANCH\b/i);
    if (mSuffixBranch && mSuffixBranch[1] && !/^(?:SAVINGS|CURRENT|STATEMENT|ACCOUNT)$/i.test(mSuffixBranch[1].trim())) {
      branch = mSuffixBranch[1].replace(/^[:.\-\s]+/, '').trim();
      break;
    }

    // 2b) ป้ายนำหน้า "Branch: ..." หรือ "สาขา: ..."
    const mPrefixBranch = cleanedLine.match(/(?:Branch(?:\s*Name)?|สาขา(?:เจ้าของบัญชี)?)\s*[:.]?\s*(.+)/i);
    if (mPrefixBranch && mPrefixBranch[1]) {
      const val = mPrefixBranch[1].trim();
      if (val.length >= 2 && val.length <= 80 && !/^[-:]+$/.test(val) && !/^\d{1,3}$/.test(val)) {
        branch = val;
        break;
      }
    }

    // 2c) รูปแบบกรุงศรี (BAY) ที่มีรหัสสาขาในวงเล็บ เช่น LOTUS'S PATTAYA (NORTH) (0464)
    const mBayBr = cleanedLine.match(/([A-Z0-9ก-๛][A-Z0-9ก-๛\s'.,\-()/]{2,60}\(\s*0?\d{3,4}\s*\))/);
    if (mBayBr && !/TEL|FAX|PHONE|PAGE|ACCOUNT/i.test(mBayBr[1])) {
      branch = mBayBr[1].replace(/^(?:BRANCH|สาขา)\s*[:.]?\s*/i, '').trim();
      break;
    }
  }
  if (branch && branchCode && !branch.includes(branchCode)) {
    branch = `${branch} (${branchCode})`;
  } else if (!branch && branchCode) {
    branch = `(${branchCode})`;
  }

  // 3) ชื่อบัญชี (ตรวจทั้งป้ายชัดเจน เช่น "NAME : MISS LING ZHANG", "ชื่อบัญชี บริษัท ..." และหัวจดหมายบุคคล/นิติบุคคลข้ามหน้า)
  let account_name = '';
  for (let i = 0; i < headerRows.length; i++) {
    const r = headerRows[i];
    if (extractDateFromRow(r.text)) continue;
    const m = r.text.match(/(?:Account\s*Name|Customer\s*Name|\bName\b|ชื่อบัญชี|ชื่อ-สกุล)(?:\s*[:.]\s*|\s+)(.*)/i);
    if (m) {
      let val = (m[1] || '')
        .replace(/(?:Account\s*(?:No|Number|Type)|A\/C\s*(?:No|BR)|Branch|Currency|Statement|Period|Page|DATE|TIME|เลขที่บัญชี|สาขา|ประเภทบัญชี|หน้า)\b.*$/i, '')
        .trim();
      if (!val && i + 1 < headerRows.length && headerRows[i + 1].page === r.page && !extractDateFromRow(headerRows[i + 1].text)) {
        val = headerRows[i + 1].text.replace(/(?:Account\s*(?:No|Number)|Branch|Page).*$/i, '').trim();
      }
      if (val.length >= 2 && val.length <= 100 && !/^[-:]+$/.test(val) && !/^(?:of|the|bank)\b/i.test(val)) {
        account_name = val;
        break;
      }
    }
  }
  // Fallback ชื่อบัญชีแบบหัวจดหมาย (เช่น MISS LING ZHANG / MR. ... / ... CO., LTD. / บริษัท ... จำกัด)
  if (!account_name) {
    for (const r of headerRows) {
      if (extractDateFromRow(r.text)) continue;
      const t = r.text
        .replace(/(?:Account\s*(?:No|Number|Type)|A\/C\s*No|SAVINGS\s+STATEMENT|Statement|Branch|Page|Currency|Period|REPORT-?NO|เลขที่บัญชี|สาขา|ประเภทบัญชี|หน้า)\b.*$/i, '')
        .trim();
      if (!t) continue;
      const mPerson = t.match(/\b((?:M[I1l]SS|MR\.?|MRS\.?|MS\.?|DR\.?)\s+[A-Z][A-Za-z\s.'-]{2,55})/);
      if (mPerson) {
        account_name = mPerson[1]
          .replace(/^M[1l]SS\b/, 'MISS')
          .replace(/\s+/g, ' ')
          .trim();
        break;
      }
      const mEngCo = t.match(/\b([A-Z0-9][A-Za-z0-9\s&.,'-]{2,55}(?:CO\.?,?\s*LTD\.?|LIMITED|INC\.?|CORP\.?))\b/i);
      if (mEngCo && !/BANK\s+OF\s+AYUDHYA|KASIKORN|SIAM\s+COMMERCIAL|BANGKOK\s+BANK|KRUNG\s*THAI|TMB|GOVERNMENT\s+SAVINGS|UNITED\s+OVERSEAS/i.test(mEngCo[1])) {
        account_name = mEngCo[1].replace(/\s+/g, ' ').trim();
        break;
      }
      const mThaiCo = t.match(/((?:บริษัท|ห้างหุ้นส่วนจำกัด|บจก\.|หจก\.|นาย|นางสาว|นาง)\s+[^\n]{3,65})/);
      if (mThaiCo && !/กรุงศรี|กสิกร|ไทยพาณิชย์|กรุงเทพ|กรุงไทย|ทหารไทย|ออมสิน|ยูโอบี|จำกัด\s*\(มหาชน\)/.test(mThaiCo[1])) {
        account_name = mThaiCo[1].replace(/\s+\d{3}-\d.*$/, '').trim();
        break;
      }
    }
  }

  // 4) ยอดยกมาต้นงวด (Beginning Balance / B/F) — ต้องอยู่บนหน้า 1 ก่อนรายการเดินบัญชีรายการแรกเท่านั้น (ไม่เผลอดึง B/F ของหน้า 20!)
  let explicitBeginningBalance: number | null = null;
  let explicitEndingBalance: number | null = null;

  for (const r of page1Rows) {
    const t = r.text;
    const isBfRow = /(?:brought\s*forward|beginning\s*balance|opening\s*balance|balance\s*b\/f|\bb\/f\b|ยอดยกมา(?:ต้นงวด)?)/i.test(t);
    if (isBfRow) {
      const amts = extractAmountsFromRow(r, 0);
      if (amts.length > 0) {
        const last = amts[amts.length - 1];
        explicitBeginningBalance = last.signedHint === 'debit' ? -last.absValue : last.absValue;
      }
      break;
    }
    // ถ้าเจอรายการเดินบัญชีรายการแรกก่อนเจอ B/F ให้หยุดหา B/F (จะคำนวณจากยอดแรกย้อนกลับได้แม่นยำกว่า)
    if (!isSummaryOrHeaderRow(t) && extractDateFromRow(t) && extractAmountsFromRow(r, 0).length >= 2) {
      break;
    }
  }

  // ยอดคงเหลือปลายงวดจากหน้าสุดท้าย
  for (let i = rows.length - 1; i >= Math.max(0, rows.length - 40); i--) {
    const r = rows[i];
    if (/(?:ending\s*balance|closing\s*balance|ยอดคงเหลือปลายงวด|ยอดยกไป(?:สิ้นงวด)?)/i.test(r.text)) {
      const amts = extractAmountsFromRow(r, 0);
      if (amts.length > 0) {
        const last = amts[amts.length - 1];
        explicitEndingBalance = last.signedHint === 'debit' ? -last.absValue : last.absValue;
        break;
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
  if (/(?:brought\s*forward|carried\s*forward|balance\s*b\/f|balance\s*c\/f|\bb\/f\b|\bc\/f\b|beginning\s*balance|ending\s*balance|total\s*(?:debit|credit|withdrawal|deposit|items|transactions)|ยอดยกมา|ยอดยกไป|รวมรายการ|รวมยอด(?:ถอน|ฝาก)|สรุปรายการ)/i.test(t)) {
    return true;
  }
  return false;
};

/** ระยะ Levenshtein ระหว่างตัวเลขทศนิยม 2 ตำแหน่ง (ใช้แยก OCR เพี้ยน 1 หลักออกจากกรณีแถวหาย) */
export function ocrDigitEditDistance(a: number, b: number): number {
  const sa = Math.abs(round2(a)).toFixed(2);
  const sb = Math.abs(round2(b)).toFixed(2);
  if (sa === sb) return 0;
  const la = sa.length;
  const lb = sb.length;
  if (Math.abs(la - lb) > 2) return Math.abs(la - lb);

  const dp = new Int32Array(lb + 1);
  for (let j = 0; j <= lb; j++) dp[j] = j;
  for (let i = 1; i <= la; i++) {
    let prev = dp[0];
    dp[0] = i;
    for (let j = 1; j <= lb; j++) {
      const tmp = dp[j];
      const cost = sa[i - 1] === sb[j - 1] ? 0 : 1;
      dp[j] = Math.min(dp[j] + 1, dp[j - 1] + 1, prev + cost);
      prev = tmp;
    }
  }
  return dp[lb];
}

const daysInCalendarMonth = (year: number, month: number): number =>
  new Date(Date.UTC(year, month, 0)).getUTCDate();

/**
 * ซ่อมปี/เดือน/วันที่ที่ OCR อ่านเพี้ยน (เช่น 2005 แทน 2025, 2026 หลุดแทรกกลางปี 2025, เดือน 08 แทรกกลางเดือน 03)
 * ด้วยอัลกอริทึม Longest Non-Decreasing Subsequence (LNDS) บนลำดับปี-เดือนจริงของสเตทเมนต์
 */
export function repairStatementDates(transactions: BankTransaction[]): void {
  const n = transactions.length;
  if (n < 4) return;

  interface ParsedDateParts {
    day: number;
    month: number;
    year: number;
    ym: number; // year * 12 + (month - 1)
  }

  const parsed: Array<ParsedDateParts | null> = transactions.map(tx => {
    const m = String(tx.date || '').match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
    if (!m) return null;
    const day = parseInt(m[1], 10);
    const month = parseInt(m[2], 10);
    const year = parseInt(m[3], 10);
    if (month < 1 || month > 12 || day < 1 || day > 31) return null;
    return { day, month, year, ym: year * 12 + (month - 1) };
  });

  const validYears = parsed.filter((p): p is ParsedDateParts => p !== null).map(p => p.year).sort((a, b) => a - b);
  if (validYears.length < 4) return;
  const medianYear = validYears[Math.floor(validYears.length / 2)];

  // หา LNDS ของค่า ym (รองรับทั้งเรียงเก่า→ใหม่ และใหม่→เก่า) โดยคัดปีที่หลุดจาก median เกิน 3 ปีออกก่อน
  const computeSpine = (descending: boolean): { length: number; onSpine: boolean[] } => {
    const tailVals: number[] = [];
    const tailIdx: number[] = [];
    const prevIdx = new Int32Array(n).fill(-1);

    for (let i = 0; i < n; i++) {
      const p = parsed[i];
      if (!p || Math.abs(p.year - medianYear) > 3) continue;
      const val = descending ? -p.ym : p.ym;

      // upper_bound เพื่อหาตำแหน่งแทรกสำหรับลำดับไม่ลดลง (non-decreasing)
      let lo = 0;
      let hi = tailVals.length;
      while (lo < hi) {
        const mid = (lo + hi) >> 1;
        if (tailVals[mid] <= val) lo = mid + 1;
        else hi = mid;
      }
      tailVals[lo] = val;
      tailIdx[lo] = i;
      if (lo > 0) prevIdx[i] = tailIdx[lo - 1];
    }

    const onSpine = new Array<boolean>(n).fill(false);
    if (tailIdx.length > 0) {
      let cur = tailIdx[tailIdx.length - 1];
      while (cur !== -1) {
        onSpine[cur] = true;
        cur = prevIdx[cur];
      }
    }
    return { length: tailIdx.length, onSpine };
  };

  const asc = computeSpine(false);
  const desc = computeSpine(true);
  const isDesc = desc.length > asc.length + 2;
  const onSpine = isDesc ? desc.onSpine : asc.onSpine;
  const spineLen = isDesc ? desc.length : asc.length;
  if (spineLen < 3) return;

  // เติมพิกัด spine ซ้าย/ขวาของทุกแถว
  const leftSpineYM = new Int32Array(n).fill(-1);
  const rightSpineYM = new Int32Array(n).fill(-1);
  let lastYM = -1;
  for (let i = 0; i < n; i++) {
    if (onSpine[i] && parsed[i]) lastYM = parsed[i]!.ym;
    leftSpineYM[i] = lastYM;
  }
  let nextYM = -1;
  for (let i = n - 1; i >= 0; i--) {
    if (onSpine[i] && parsed[i]) nextYM = parsed[i]!.ym;
    rightSpineYM[i] = nextYM;
  }

  // ซ่อมแถวที่หลุดจากลำดับปี-เดือนจริง (off-spine)
  for (let i = 0; i < n; i++) {
    const p = parsed[i];
    if (!p || onSpine[i]) continue;
    const lYM = leftSpineYM[i];
    const rYM = rightSpineYM[i];
    let targetYM = p.ym;

    if (lYM !== -1 && rYM !== -1) {
      if (lYM === rYM) {
        targetYM = lYM;
      } else {
        const minYM = Math.min(lYM, rYM);
        const maxYM = Math.max(lYM, rYM);
        const lYear = Math.floor(lYM / 12);
        const rYear = Math.floor(rYM / 12);
        const candL = lYear * 12 + (p.month - 1);
        const candR = rYear * 12 + (p.month - 1);
        const lMonth = (lYM % 12) + 1;
        const rMonth = (rYM % 12) + 1;
        if (candL >= minYM && candL <= maxYM) targetYM = candL;
        else if (candR >= minYM && candR <= maxYM) targetYM = candR;
        else if (p.month === lMonth) targetYM = lYM;
        else if (p.month === rMonth) targetYM = rYM;
        else targetYM = (!isDesc ? p.day >= 16 : p.day <= 15) ? lYM : rYM;
      }
    } else if (lYM !== -1) {
      targetYM = lYM;
    } else if (rYM !== -1) {
      targetYM = rYM;
    }

    if (targetYM !== p.ym) {
      const targetYear = Math.floor(targetYM / 12);
      const targetMonth = (targetYM % 12) + 1;
      const clampedDay = Math.min(p.day, daysInCalendarMonth(targetYear, targetMonth));
      p.year = targetYear;
      p.month = targetMonth;
      p.day = clampedDay;
      p.ym = targetYM;
      transactions[i].date = `${String(clampedDay).padStart(2, '0')}/${String(targetMonth).padStart(2, '0')}/${targetYear}`;
    }
  }

  // ซ่อมวันที่เพี้ยนโดดเดี่ยว 1 แถวเมื่อแถวก่อนหน้าและแถวถัดไปเป็นวันเดียวกันเป๊ะ (เช่น 09/05 → 05/05 → 09/05)
  for (let i = 1; i < n - 1; i++) {
    const prev = parsed[i - 1];
    const cur = parsed[i];
    const nxt = parsed[i + 1];
    if (!prev || !cur || !nxt) continue;
    if (prev.ym === nxt.ym && prev.day === nxt.day && cur.ym === prev.ym && cur.day !== prev.day) {
      cur.day = prev.day;
      transactions[i].date = transactions[i - 1].date;
    }
  }
}

/**
 * ซ่อมตัวเลข Balance และ Amount ที่ OCR อ่านเพี้ยนเฉพาะจุด 1 หลัก หรือเลขนำหน้าจางเป็น 00.00-
 * หลักความปลอดภัย:
 * - ซ่อม Balance เฉพาะเมื่อ 3-Row Sandwich ตรงเป๊ะ OR edit distance = 1 จากแถวติดกันที่ยืนยันได้
 * - ซ่อม Amount เฉพาะเมื่อ edit distance = 1 (เช่น 365,000→35,000, 2,844→4,844, 299→399, 603→403)
 *   หรือเป็นแถวที่จำนวนเงินเป็น 0/ว่าง และทิศทางตรงกับ TRAN/MNE (ห้ามโปะยอดจากแถวที่หายเด็ดขาด!)
 */
function reconcileOcrAmountAndBalanceTypos(
  transactions: BankTransaction[],
  explicitBeginningBalance: number | null,
  detectedCode: string,
  balanceOnlyIndices: Set<number>
): BankTransaction[] {
  const n = transactions.length;
  if (n === 0) return transactions;

  const flowOf = (tx: BankTransaction) => round2((tx.credit || 0) - (tx.debit || 0));
  const rawAmtOf = (tx: BankTransaction) => tx.credit || tx.debit || 0;
  const knownDirOf = (tx: BankTransaction): 'debit' | 'credit' | null => {
    if (tx.tran && BAY_TRAN_MAP[tx.tran]) return BAY_TRAN_MAP[tx.tran].dir;
    if (tx.mne && MNE_DESC_MAP[tx.mne]?.dir) return MNE_DESC_MAP[tx.mne].dir!;
    return null;
  };
  const applyAmount = (tx: BankTransaction, absAmt: number, dir: 'debit' | 'credit') => {
    const val = round2(absAmt);
    tx.debit = dir === 'debit' ? val : null;
    tx.credit = dir === 'credit' ? val : null;
    if (detectedCode === 'BAY') {
      const resolved = resolveBayTranInfo(tx.tran || '', tx.mne || '', dir);
      tx.mne = resolved.mne || tx.mne;
      tx.description = resolved.desc;
    }
  };

  const runExactSandwich = () => {
    for (let i = 1; i < n - 1; i++) {
      const prevBal = transactions[i - 1].balance;
      const cur = transactions[i];
      const nxt = transactions[i + 1];
      if (rawAmtOf(cur) === 0 || rawAmtOf(nxt) === 0) continue;
      const expectedCurBal = round2(prevBal + flowOf(cur));
      if (
        Math.abs(expectedCurBal - cur.balance) > 0.05 &&
        Math.abs(round2(expectedCurBal + flowOf(nxt)) - nxt.balance) <= 0.02
      ) {
        cur.balance = expectedCurBal;
      }
    }
  };

  // Pass 1a: 3-Row Exact Balance Sandwich
  runExactSandwich();

  // Pass 1b: Forward Edit-Distance-1 Balance Repair (เช่น 5,704,128.35 → 5,704,126.35, 5,703,626.35 → 5,703,426.35)
  for (let i = 0; i < n; i++) {
    const prevBal = i === 0 ? explicitBeginningBalance : transactions[i - 1].balance;
    if (prevBal === null) continue;
    const cur = transactions[i];
    const curAmt = rawAmtOf(cur);
    if (curAmt === 0) continue;
    // ห้ามแก้ balance ที่ตรงสมการกับแถวถัดไปอยู่แล้ว (แสดงว่า balance นี้ถูกต้อง 100%)
    if (
      i < n - 1 &&
      rawAmtOf(transactions[i + 1]) > 0 &&
      Math.abs(round2(cur.balance + flowOf(transactions[i + 1])) - transactions[i + 1].balance) <= 0.05
    ) {
      continue;
    }
    const expected = round2(prevBal + flowOf(cur));
    if (Math.abs(expected - cur.balance) <= 0.05) continue;
    if (ocrDigitEditDistance(cur.balance, expected) !== 1) continue;

    // หากยอดรายการของแถวนี้เองเพี้ยน 1 หลักจาก |cur.balance - prevBal| ให้ปล่อย Pass 2 แก้ยอดรายการแทน
    // ยกเว้นเมื่อ expected ทำให้แถวถัดไปตรงขึ้นอย่างชัดเจน (เช่น edit distance กับ nxt.balance ลดลงจริง เช่น #1265: 2 → 1)
    const curDeltaAmt = Math.abs(round2(cur.balance - prevBal));
    let strictlyImprovesNext = false;
    if (i < n - 1 && rawAmtOf(transactions[i + 1]) > 0) {
      const nxt = transactions[i + 1];
      const edAfter = ocrDigitEditDistance(nxt.balance, round2(expected + flowOf(nxt)));
      const edBefore = ocrDigitEditDistance(nxt.balance, round2(cur.balance + flowOf(nxt)));
      strictlyImprovesNext = edAfter < edBefore && edAfter <= 1;
    }
    if (!strictlyImprovesNext && ocrDigitEditDistance(curAmt, curDeltaAmt) === 1) continue;

    // ตรวจว่า prevBal น่าเชื่อถือ (แถวแรก หรือตรงกับแถวก่อนหน้า)
    let prevTrustworthy = i === 0;
    if (i === 1) {
      prevTrustworthy = explicitBeginningBalance === null || Math.abs(round2(explicitBeginningBalance + flowOf(transactions[0])) - prevBal) <= 0.05;
    } else if (i >= 2) {
      prevTrustworthy = Math.abs(round2(transactions[i - 2].balance + flowOf(transactions[i - 1])) - prevBal) <= 0.05;
    }
    if (!prevTrustworthy) continue;

    // ตรวจว่าเมื่อแก้แล้วสอดคล้องกับแถวถัดไปมากขึ้น (หรือเป็นแถวสุดท้าย)
    let nextSupports = i === n - 1;
    if (i < n - 1) {
      const nxt = transactions[i + 1];
      const nxtAmt = rawAmtOf(nxt);
      if (nxtAmt > 0) {
        const expNextBal = round2(expected + flowOf(nxt));
        nextSupports =
          Math.abs(expNextBal - nxt.balance) <= 0.05 ||
          ocrDigitEditDistance(nxt.balance, expNextBal) === 1 ||
          ocrDigitEditDistance(nxtAmt, Math.abs(round2(nxt.balance - expected))) === 1;
      } else {
        nextSupports = true;
      }
    }
    if (nextSupports) {
      cur.balance = expected;
    }
  }

  // Pass 1c: Backward Edit-Distance-1 Balance Repair (เช่น 5,118,340.45 → 511,834.45, 5,700,047.25 → 5,700,047.35, 1,161,884.71 → 1,181,884.71)
  for (let i = n - 2; i >= 0; i--) {
    const cur = transactions[i];
    const nxt = transactions[i + 1];
    const nxtAmt = rawAmtOf(nxt);
    if (nxtAmt === 0) continue;
    const prevBal = i === 0 ? explicitBeginningBalance : transactions[i - 1].balance;
    // ห้ามแก้ balance ที่ตรงสมการกับแถวก่อนหน้าอยู่แล้ว (แสดงว่า balance นี้ถูกต้อง 100% — จุดเพี้ยนอยู่ที่ยอดรายการของแถวถัดไปแทน)
    if (
      prevBal !== null &&
      rawAmtOf(cur) > 0 &&
      Math.abs(round2(prevBal + flowOf(cur)) - cur.balance) <= 0.05
    ) {
      continue;
    }
    const expectedFromNext = round2(nxt.balance - flowOf(nxt));
    if (Math.abs(expectedFromNext - cur.balance) <= 0.05) continue;
    if (ocrDigitEditDistance(cur.balance, expectedFromNext) !== 1) continue;

    const curRaw = rawAmtOf(cur);
    const curSupports =
      curRaw === 0 ||
      (prevBal !== null &&
        (Math.abs(round2(prevBal + flowOf(cur)) - expectedFromNext) <= 0.05 ||
          ocrDigitEditDistance(curRaw, Math.abs(round2(expectedFromNext - prevBal))) === 1));

    // หากยอดรายการของแถวถัดไป (nxtAmt) เองเพี้ยน 1 หลักแบบจำนวนหลักเท่าเดิม (เช่น 603 → 403) ให้ปล่อย Pass 2 แก้ nxtAmt แทน
    // เว้นแต่ curSupports จะยืนยันว่า cur.balance ผิดจริง หรือการแก้ balance เป็นแค่แก้ 1 หลักเท่าเดิมแต่ nxtAmt ต้องเพิ่ม/ลดหลัก
    const exactPrevMatch =
      prevBal !== null && curRaw > 0 && Math.abs(round2(prevBal + flowOf(cur)) - expectedFromNext) <= 0.02;
    const nxtDeltaAmt = Math.abs(round2(nxt.balance - cur.balance));
    const nxtAmtSameLenTypo =
      ocrDigitEditDistance(nxtAmt, nxtDeltaAmt) === 1 &&
      Math.abs(round2(nxtAmt)).toFixed(2).length === Math.abs(round2(nxtDeltaAmt)).toFixed(2).length;
    if (!exactPrevMatch && nxtAmtSameLenTypo) {
      continue;
    }

    const nxtTrustworthy =
      i + 1 === n - 1 ||
      (rawAmtOf(transactions[i + 2]) > 0 &&
        Math.abs(round2(nxt.balance + flowOf(transactions[i + 2])) - transactions[i + 2].balance) <= 0.05);
    const isLargeBalanceSpike = Math.abs(expectedFromNext - cur.balance) >= 5000;

    if (curSupports || (nxtTrustworthy && isLargeBalanceSpike)) {
      cur.balance = expectedFromNext;
    }
  }

  // Pass 2: ซ่อมจำนวนเงินที่ว่าง (00.00- / 0,000.00- / balance-only) และซ่อมจำนวนเงินที่ OCR อ่านเพี้ยน 1 หลัก
  for (let i = 0; i < n; i++) {
    const prevBal = i === 0 ? explicitBeginningBalance : transactions[i - 1].balance;
    if (prevBal === null) continue;
    const cur = transactions[i];
    const delta = round2(cur.balance - prevBal);
    const absDelta = round2(Math.abs(delta));
    if (absDelta <= 0.005) continue;

    const deltaDir: 'debit' | 'credit' = delta > 0 ? 'credit' : 'debit';
    const knownDir = knownDirOf(cur);
    const rawAmt = rawAmtOf(cur);

    const nextVerified =
      i === n - 1 ||
      (rawAmtOf(transactions[i + 1]) > 0 &&
        Math.abs(round2(cur.balance + flowOf(transactions[i + 1])) - transactions[i + 1].balance) <= 0.05);
    const prevVerified =
      i === 0 ||
      (i === 1
        ? explicitBeginningBalance === null || Math.abs(round2(explicitBeginningBalance + flowOf(transactions[0])) - prevBal) <= 0.05
        : Math.abs(round2(transactions[i - 2].balance + flowOf(transactions[i - 1])) - prevBal) <= 0.05);

    if (rawAmt === 0) {
      // แถวที่ยอดเงินเป็น 0/ว่าง (เช่น "400.00-" อ่านเป็น "00.00-", "40,000.00-" อ่านเป็น "0,000.00-", หรือแถวที่พบเฉพาะ Balance)
      if (knownDir && knownDir !== deltaDir) continue;
      const isBalOnly = balanceOnlyIndices.has(i);
      const safeToFill = isBalOnly
        ? nextVerified && prevVerified && absDelta <= 50_000_000
        : (nextVerified || prevVerified) && absDelta <= 50_000_000;
      if (safeToFill) {
        applyAmount(cur, absDelta, deltaDir);
      }
      continue;
    }

    // แถวที่มียอดเงินอยู่แล้ว: ตรวจว่าตรงสมการหรือไม่ ถ้าไม่ตรง ซ่อมเฉพาะเมื่อ edit distance = 1 เท่านั้น!
    if (Math.abs(round2(prevBal + flowOf(cur)) - cur.balance) <= 0.05) continue;
    if (ocrDigitEditDistance(rawAmt, absDelta) !== 1) continue;

    const rawDir: 'debit' | 'credit' = cur.credit ? 'credit' : 'debit';
    const dirConsistent = deltaDir === rawDir || (knownDir !== null && knownDir === deltaDir);
    if (!dirConsistent) continue;
    if (rawAmt < 10 && !nextVerified) continue;

    applyAmount(cur, absDelta, deltaDir);
  }

  // Pass 3: คัดแถว balance-only ที่ไม่สามารถยืนยันยอดได้ออก เพื่อไม่ให้เกิดแถวขยะ แล้วรัน Sandwich ซ้ำอีกรอบ
  const filtered = transactions.filter((tx, idx) => !(balanceOnlyIndices.has(idx) && rawAmtOf(tx) === 0));
  if (filtered.length >= 3) {
    for (let i = 1; i < filtered.length - 1; i++) {
      const prevBal = filtered[i - 1].balance;
      const cur = filtered[i];
      const nxt = filtered[i + 1];
      if (rawAmtOf(cur) === 0 || rawAmtOf(nxt) === 0) continue;
      const expectedCurBal = round2(prevBal + flowOf(cur));
      if (
        Math.abs(expectedCurBal - cur.balance) > 0.05 &&
        Math.abs(round2(expectedCurBal + flowOf(nxt)) - nxt.balance) <= 0.02
      ) {
        cur.balance = expectedCurBal;
      }
    }
  }
  return filtered;
}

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
    tlr: string;
    branch: string;
    description: string;
    amounts: ParsedAmountToken[];
    rawLine: string;
    balanceOnly?: boolean;
  }

  const isValidHHMM = (tk: string): boolean => {
    if (!/^\d{4}$/.test(tk)) return false;
    const hh = parseInt(tk.slice(0, 2), 10);
    const mm = parseInt(tk.slice(2, 4), 10);
    return hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59;
  };

  // Helper หาวันที่ใกล้ที่สุดบนหน้าเดียวกัน (หรือข้ามไปหน้าก่อนหน้า/ถัดไปกรณีหน้ามีแถวเดียวถูกสแกนตัดวันที่ เช่น หน้า 12 "5/25")
  const findNearestDateOnPage = (rowIdx: number, pageNum: number): string | null => {
    for (let j = rowIdx - 1; j >= 0 && rows[j].page === pageNum; j--) {
      if (isSummaryOrHeaderRow(rows[j].text)) continue;
      const hit = extractDateFromRow(rows[j].text);
      if (hit) return hit.date;
    }
    for (let j = rowIdx + 1; j < rows.length && rows[j].page === pageNum; j++) {
      if (isSummaryOrHeaderRow(rows[j].text)) continue;
      const hit = extractDateFromRow(rows[j].text);
      if (hit) return hit.date;
    }
    // Fallback ข้ามหน้า: ใช้วันที่ของแถวสุดท้ายในหน้าก่อนหน้า (หรือแถวแรกในหน้าถัดไป)
    for (let j = rowIdx - 1; j >= 0 && rows[j].page >= pageNum - 1; j--) {
      if (isSummaryOrHeaderRow(rows[j].text)) continue;
      const hit = extractDateFromRow(rows[j].text);
      if (hit) return hit.date;
    }
    for (let j = rowIdx + 1; j < rows.length && rows[j].page <= pageNum + 1; j++) {
      if (isSummaryOrHeaderRow(rows[j].text)) continue;
      const hit = extractDateFromRow(rows[j].text);
      if (hit) return hit.date;
    }
    return null;
  };

  const hasBankTxSignature = (text: string): boolean => {
    const tks = text.split(/\s+/).filter(Boolean);
    let hasTran = false;
    let hasMne = false;
    let hasRef = false;
    for (const tk of tks.slice(0, 8)) {
      const up = tk.toUpperCase();
      if (BAY_TRAN_MAP[tk]) hasTran = true;
      if (MNE_DESC_MAP[up]) hasMne = true;
      if (/^\d{8,14}$/.test(tk)) hasRef = true;
    }
    return hasTran || (hasMne && hasRef);
  };

  const candidates: RawTxCandidate[] = [];

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (isSummaryOrHeaderRow(row.text)) continue;

    let dateHit = extractDateFromRow(row.text);
    let inheritedDate = false;
    if (!dateHit) {
      // กู้แถวที่ OCR อ่านวันที่เพี้ยน (เช่น "14/0S/25" อ่านเป็นขยะ) แต่มีรหัส TRAN/MNE ชัดเจนพร้อมจำนวนเงินครบ 2 ตัว
      const probeAmounts = extractAmountsFromRow(row, 0);
      if (probeAmounts.length >= 2 && hasBankTxSignature(row.text)) {
        const nearDate = findNearestDateOnPage(i, row.page);
        if (nearDate) {
          // ตัด token แรกออกหากหน้าตาเหมือนวันที่เพี้ยนหรือถูกขอบสแกนตัด (เช่น "5/25", "14/0S/25", "XX/99/26")
          const firstSpace = row.text.indexOf(' ');
          const firstTok = firstSpace > 0 ? row.text.slice(0, firstSpace) : row.text;
          const looksLikeCorruptedDate =
            firstTok.length >= 3 &&
            firstTok.length <= 12 &&
            !BAY_TRAN_MAP[firstTok] &&
            !/^\d{8,14}$/.test(firstTok) &&
            /[\/\-.1Il|]/.test(firstTok);
          dateHit = {
            date: nearDate,
            rest: looksLikeCorruptedDate && firstSpace > 0 ? row.text.slice(firstSpace + 1).trim() : row.text.trim(),
            matchEnd: looksLikeCorruptedDate ? firstTok.length : 0,
          };
          inheritedDate = true;
        }
      }
    }
    if (!dateHit) continue;

    // หาพิกัด X สิ้นสุดของคอลัมน์วันที่ (ข้าม cell แรกเฉพาะเมื่อ cell แรกมีแค่วันที่ล้วน ไม่ใช่บรรทัดรวมทั้งแถว)
    const firstCell = row.cells[0];
    const dateEndX = !inheritedDate && firstCell && firstCell.text.length <= dateHit.matchEnd + 2 ? firstCell.xEnd : 0;
    let amounts = extractAmountsFromRow(row, dateEndX);

    // กรณีภาพสแกนเอียงเล็กน้อยจนจำนวนเงินหลุดไปอยู่แถวข้างเคียง (±12pt) ที่ไม่มีวันที่
    if (amounts.length < 2) {
      for (const offset of [-1, 1]) {
        const adj = rows[i + offset];
        if (!adj || adj.page !== row.page) continue;
        if (Math.abs(adj.y - row.y) > 12) continue;
        if (extractDateFromRow(adj.text) || isSummaryOrHeaderRow(adj.text)) continue;
        const adjAmts = extractAmountsFromRow(adj, 0);
        if (amounts.length + adjAmts.length >= 2) {
          amounts = [...amounts, ...adjAmts].sort((a, b) => a.x - b.x);
          break;
        }
      }
    }

    // กรณีพบจำนวนเงินเพียง 1 ตัว (เฉพาะ Balance ไม่มีเครื่องหมาย +/-) บนแถวที่มีวันที่ + รหัส TRAN/MNE ชัดเจน
    // (เช่น ยอดรายการจางหายจน OCR อ่านไม่ได้ แต่ยอดคงเหลือชัด) → เก็บไว้ตรวจสอบกับแถวก่อนหน้า/ถัดไปอย่างเข้มงวด
    const isBalanceOnlyCandidate =
      amounts.length === 1 &&
      !inheritedDate &&
      amounts[0].signedHint === null &&
      amounts[0].absValue > 0 &&
      hasBankTxSignature(dateHit.rest);

    if (amounts.length < 2 && !isBalanceOnlyCandidate) continue;

    // แยกส่วนข้อความหลัง Balance (เช่น รหัสพนักงาน TLR.ID เช่น 9925W และสาขา FRBR เช่น 0700 ใน BAY)
    const lastAmtEndX = amounts[amounts.length - 1].xEnd;
    const rightTailCells = row.cells.filter(c => c.x >= lastAmtEndX - 1);
    const rightTailText = rightTailCells.map(c => c.text).join(' ').trim();
    const rightTailTokens = rightTailText ? rightTailText.split(/\s+/).filter(Boolean) : [];
    const rightIsOnlyShortCodes = rightTailTokens.length > 0 && rightTailTokens.every(tk => /^[A-Z0-9\-/.]{1,9}$/i.test(tk) && !/[\u0E00-\u0E7F]/.test(tk));
    const tlr = rightIsOnlyShortCodes && rightTailTokens.length >= 1 ? rightTailTokens[0] : '';
    const txBranch = rightIsOnlyShortCodes && rightTailTokens.length >= 2 ? rightTailTokens[1] : '';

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

    // แยก token ในช่วงกลาง (เวลา HHMM แบบไม่มีโคลอน / รหัส TRAN 4 หลัก / MNE 2-4 ตัวอักษร / เลขอ้างอิง 6-18 หลัก)
    const tokens = middle.split(' ').filter(Boolean);
    const early4DigitIndices: number[] = [];
    for (let ti = 0; ti < Math.min(tokens.length, 6); ti++) {
      if (/^\d{4}$/.test(tokens[ti])) early4DigitIndices.push(ti);
    }

    let tran = '';
    let mne = '';
    let reference = '';
    const descParts: string[] = [];

    for (let ti = 0; ti < tokens.length; ti++) {
      const tk = tokens[ti];
      const upper = tk.toUpperCase();

      // ข้ามวันที่ย้อนหลัง (BKDT เช่น 22/08/2025) หรือขีดคั่น "-"
      if (tk === '-' || tk === '–' || /^\d{1,2}[\/\-.]\d{1,2}[\/\-.]\d{2,4}$/.test(tk)) continue;

      // กรณี BAY มีเลข 4 หลัก 2 ตัวติดกัน (เช่น "1539 1712" หรือ "1720 1612"): ตัวแรกคือเวลา HH:MM และตัวที่สองคือรหัส TRAN
      // เวลาจะอยู่หน้า TRAN/MNE เสมอ (ห้ามเผลอจับคอลัมน์ BKDT เช่น "0310" หลัง "1902 BD" มาเป็นเวลา!)
      if (!time && !tran && !mne && isValidHHMM(tk) && ti <= 2) {
        const hasAdjacent4DigitNext = Boolean(tokens[ti + 1] && /^\d{4}$/.test(tokens[ti + 1]));
        const nextTkUpper = (tokens[ti + 1] || '').toUpperCase();
        const followedByKnownMne = Boolean(MNE_DESC_MAP[nextTkUpper]);
        const looksLikeBayTran = Boolean(BAY_TRAN_MAP[tk]) || /^1[5-9]\d{2}$/.test(tk);
        if (hasAdjacent4DigitNext || (detectedCode === 'BAY' && !looksLikeBayTran && !followedByKnownMne)) {
          time = `${tk.slice(0, 2)}:${tk.slice(2, 4)}`;
          continue;
        }
      }

      if (!tran && /^\d{3,4}$/.test(tk) && ti <= 4) {
        tran = tk;
        continue;
      }
      if (!mne && (MNE_DESC_MAP[upper] || (/^[A-Z]{2,4}$/.test(tk) && ti <= 5 && !/^(MR|MS|MRS|DR|CO|LTD|THB|USD|EUR|ATM|CDM|POS|SMS|APP|WEB|KTB|SCB|BBL|BAY|TTB|GSB|UOB)$/i.test(tk)))) {
        mne = upper;
        continue;
      }
      if (!reference && (/^\d{6,18}$/.test(tk) || (/^[A-Z0-9]{8,18}$/.test(tk) && /\d{4,}/.test(tk)))) {
        reference = tk;
        continue;
      }
      descParts.push(tk);
    }

    // สำหรับ BAY: สเตทเมนต์ไม่มีคอลัมน์คำอธิบายอิสระ เศษข้อความสั้นที่เหลือ (เช่น "™", "T™", "ซ พ้ พ", "ซ ท้") คือ MNE ที่ OCR อ่านเพี้ยน
    // จึงตัดเศษขยะออกแล้วแปลงจากรหัส TRAN + MNE เป็นคำอธิบายมาตรฐานแทน
    let description = detectedCode === 'BAY' ? '' : descParts.join(' ').trim();

    // เก็บบรรทัดคำอธิบายต่อท้ายสำหรับธนาคารอื่นที่มีข้อความอธิบายบรรทัดถัดไป (เช่น KBANK/SCB/BBL/KTB)
    if (detectedCode !== 'BAY' && !description && i + 1 < rows.length && rows[i + 1].page === row.page) {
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
      tlr,
      branch: txBranch,
      description,
      amounts,
      rawLine: row.text,
      balanceOnly: isBalanceOnlyCandidate,
    });
  }

  // แปลง candidates เป็น BankTransaction พร้อม Dual-Way Running Balance Reconciliation
  let transactions: BankTransaction[] = [];
  const balanceOnlyIndices = new Set<number>();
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

    // 4) รหัส TRAN 4 หลักของ BAY, รหัสประเภท (MNE), และคำสำคัญในรายละเอียด
    if (detectedCode === 'BAY' && c.tran && BAY_TRAN_MAP[c.tran]) return BAY_TRAN_MAP[c.tran].dir;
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

    if (c.balanceOnly) {
      balanceOnlyIndices.add(transactions.length);
    } else if (c.amounts.length >= 3) {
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

    let finalMne = c.mne;
    let description = c.description;
    if (detectedCode === 'BAY') {
      const resolved = resolveBayTranInfo(c.tran, c.mne, credit > 0 ? 'credit' : 'debit');
      finalMne = resolved.mne;
      description = resolved.desc;
    } else if (!description) {
      description =
        (finalMne && MNE_DESC_MAP[finalMne]?.desc) ||
        (credit > 0 ? 'รับโอน / เงินฝากเข้า' : 'ถอนเงิน / โอนเงินออก');
    }

    transactions.push({
      bank: detectedCode,
      page: c.page,
      date: c.date,
      time: c.time || undefined,
      tran: c.tran || undefined,
      mne: finalMne || undefined,
      reference: c.reference || undefined,
      tlr: c.tlr || undefined,
      branch: c.branch || undefined,
      debit: debit > 0 ? round2(debit) : null,
      credit: credit > 0 ? round2(credit) : null,
      balance: round2(balance),
      description,
    });

    prevBalance = balance;
  }

  // ซ่อมวันที่/ปี-เดือนที่ OCR อ่านเพี้ยน (เช่น 2005 แทน 2025, เดือน 08 แทรกกลางเดือน 03) ด้วย LNDS Monotonicity
  repairStatementDates(transactions);

  // คำนวณยอดยกมาต้นงวดเริ่มต้นก่อนรันการซ่อมตัวเลข OCR (เพื่อให้แถวแรกตรวจกระทบยอดได้ด้วย)
  let beginningBalance = acct.explicitBeginningBalance ?? 0;
  if (acct.explicitBeginningBalance === null && transactions.length > 0) {
    const first = transactions[0];
    beginningBalance = round2(first.balance - (first.credit || 0) + (first.debit || 0));
  }

  // ซ่อมยอดคงเหลือและยอดรายการที่ OCR อ่านเพี้ยน 1 หลัก หรือเลขนำหน้าจางเป็น 00.00- (ปลอดภัย 100% ไม่มั่วโปะยอดแถวที่หาย)
  transactions = reconcileOcrAmountAndBalanceTypos(
    transactions,
    acct.explicitBeginningBalance,
    detectedCode,
    balanceOnlyIndices
  );

  // คำนวณยอดยกมาต้นงวดอีกครั้งเผื่อแถวแรกได้รับการซ่อมยอด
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

/** จัดกลุ่ม cell ที่อยู่ในพิกัด PDF pt เป็นแถว + เชื่อมแถวเอียงจากการสแกน (Skewed-Row Stitching) */
function clusterAndStitchCellsToPageRows(cells: TextCell[], pageNum: number): PageRow[] {
  if (cells.length === 0) return [];

  // เรียงจากบนลงล่าง แล้วจัดกลุ่มแถวด้วยความต่าง Y <= 4.6 pt
  // ป้องกันการดูดคำจากบรรทัดข้างเคียง (เช่น ตารางดอตเมทริกซ์ระยะบรรทัด 8pt) ด้วยการตรวจ X-Overlap
  cells.sort((a, b) => a.y - b.y || a.x - b.x);
  const rowGroups: TextCell[][] = [];
  for (const cell of cells) {
    let matched: TextCell[] | null = null;
    const cellW = Math.max(1, cell.xEnd - cell.x);
    for (let i = rowGroups.length - 1; i >= Math.max(0, rowGroups.length - 6); i--) {
      const grp = rowGroups[i];
      const avgY = grp.reduce((s, c) => s + c.y, 0) / grp.length;
      if (Math.abs(cell.y - avgY) <= 4.6) {
        // ห้ามรวมเข้ากลุ่มเดิมหากมีคำอื่นในกลุ่มที่ทับช่วง X เดียวกัน (>40%) และอยู่คนละบรรทัด (|dy| > 2.5pt)
        const hasVerticalCollision = grp.some(other => {
          if (Math.abs(cell.y - other.y) <= 2.5) return false;
          const overlap = Math.min(cell.xEnd, other.xEnd) - Math.max(cell.x, other.x);
          const minW = Math.min(cellW, Math.max(1, other.xEnd - other.x));
          return overlap > minW * 0.4;
        });
        if (hasVerticalCollision) continue;
        matched = grp;
        break;
      }
      if (cell.y - avgY > 14) break;
    }
    if (matched) matched.push(cell);
    else rowGroups.push([cell]);
  }

  // เชื่อมแถวเอียง/กระดาษโค้งจากการสแกน (Skewed-Row Stitching): หากแถวที่มีวันที่ทางซ้ายมีจำนวนเงินไม่ครบ 2 ตัว (0 หรือ 1 ตัว)
  // และแถวข้างเคียง (±12pt) มีคอลัมน์ด้านขวาที่ไม่ทับช่วง X กันและมีตัวเลขเงิน/คงเหลือ → รวมกลับเป็นแถวเดียวกัน
  const stitchedGroups: TextCell[][] = [];
  const stitchedSrcIndices: number[] = [];
  const consumed = new Set<number>();
  const rowTextOf = (grp: TextCell[]) => [...grp].sort((a, b) => a.x - b.x).map(c => c.text).join(' ');
  const rowAvgY = (grp: TextCell[]) => grp.reduce((s, c) => s + c.y, 0) / grp.length;
  const countDecimalAmts = (s: string) => (s.match(/\d+[.,]\d{2}/g) || []).length;

  for (let i = 0; i < rowGroups.length; i++) {
    if (consumed.has(i)) continue;
    const grp = [...rowGroups[i]];
    const txt = rowTextOf(grp);
    if (extractDateFromRow(txt) && countDecimalAmts(txt) < 2) {
      const gY = rowAvgY(grp);
      let gMaxX = Math.max(...grp.map(c => c.xEnd));
      for (const offset of [-1, 1, -2, 2]) {
        if (countDecimalAmts(rowTextOf(grp)) >= 2) break;
        const j = i + offset;
        if (j < 0 || j >= rowGroups.length || consumed.has(j)) continue;
        const other = rowGroups[j];
        const maxDy = Math.abs(offset) === 1 ? 12 : 11;
        if (Math.abs(rowAvgY(other) - gY) > maxDy) continue;
        const oMinX = Math.min(...other.map(c => c.x));
        const oTxt = rowTextOf(other);
        if (oMinX >= gMaxX - 12 && !extractDateFromRow(oTxt) && countDecimalAmts(oTxt) >= 1) {
          grp.push(...other);
          gMaxX = Math.max(gMaxX, ...other.map(c => c.xEnd));
          consumed.add(j);
          if (offset < 0) {
            const pos = stitchedSrcIndices.lastIndexOf(j);
            if (pos >= 0) {
              stitchedGroups.splice(pos, 1);
              stitchedSrcIndices.splice(pos, 1);
            }
          }
        }
      }
    }
    stitchedGroups.push(grp);
    stitchedSrcIndices.push(i);
  }

  return stitchedGroups.map(grp => {
    grp.sort((a, b) => a.x - b.x);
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
      } else if (gap <= 7 && /\d[,.]$/.test(prev.text) && /^\d/.test(cur.text)) {
        // รวมเลขที่ถูกแบ่งตรงจุลภาค/จุดทศนิยมจากฟอนต์ดอตเมทริกซ์ เช่น "1," + "017,935.34" → "1,017,935.34"
        prev.text += cur.text;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (gap <= 7 && /\d$/.test(prev.text) && /^[,.]\d/.test(cur.text)) {
        prev.text += cur.text;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (
        gap <= 5 &&
        /^[+\-–—]?\d{1,3}(?:,\d{3})*$/.test(prev.text) &&
        /^\d{3}(?:,\d{3})*[.,]\d{2}[+\-–—]?$/.test(cur.text)
      ) {
        // รวมตัวเลขหลักพัน/หลักล้านที่จุลภาคจางหายจนถูกแบ่งเป็น 2 ก้อน เช่น "500" + "000.00-" หรือ "1" + "017,935.34"
        prev.text = `${prev.text},${cur.text}`;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (
        gap <= 10 &&
        /^[+\-–—]?\d{1,3}(?:,\d{3})*$/.test(prev.text) &&
        /^\d{2}[+\-–—]$/.test(cur.text)
      ) {
        // รวมตัวเลขที่จุดทศนิยมจางหายจนถูกแบ่งเป็น 2 ก้อนพร้อมเครื่องหมาย +/- เช่น "846" + "00-" → "846.00-", "1,750" + "00-" → "1,750.00-"
        prev.text = `${prev.text}.${cur.text}`;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (
        gap <= 10 &&
        /^[+\-–—]?\d{1,3}(?:,\d{3})+$/.test(prev.text) &&
        /^\d{2}[+\-–—]?$/.test(cur.text)
      ) {
        // รวมตัวเลขหลักพันขึ้นไปที่จุดทศนิยมจางหาย เช่น "589,511" + "76" → "589,511.76"
        prev.text = `${prev.text}.${cur.text}`;
        prev.xEnd = Math.max(prev.xEnd, cur.xEnd);
      } else if (gap <= 6 && /\.\d{2}$/.test(prev.text) && /^[+\-–—]$/.test(cur.text)) {
        // รวมเครื่องหมาย +/- ท้ายยอดเงินของ BAY เช่น "35,000.00" + "+" → "35,000.00+"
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

  return clusterAndStitchCellsToPageRows(cells, pageNum);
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

    // ถ้าเป็น PDF สแกน (ไม่มี Text Layer เลย) → รัน Parallel OCR Pool (เร็วขึ้น 10–20 เท่า!)
    if (allRows.length < 5) {
      onProgress?.('ตรวจพบสเตทเมนต์ภาพสแกน กำลังเริ่มอ่านแบบขนานหลายคอร์…');
      const ocrRows = await ocrScannedPdfPagesToRows(doc, totalPages, bankCode, onProgress);
      return parseStatementRows(ocrRows, file.name, totalPages, bankCode);
    }

    onProgress?.('กำลังตรวจสอบกระทบยอดและสรุปรายเดือน…');
    return parseStatementRows(allRows, file.name, totalPages, bankCode);
  } finally {
    try { doc.destroy(); } catch { /* ignore */ }
  }
}

async function ocrCanvasToPageRows(
  canvas: HTMLCanvasElement,
  worker: any,
  pageNum: number,
  scale = 1
): Promise<PageRow[]> {
  const res: any = await Promise.race([
    worker.recognize(canvas, {}, { blocks: true }),
    new Promise<null>(resolve => setTimeout(() => resolve(null), 30000)),
  ]);
  if (!res?.data) return [];

  const invScale = 1 / Math.max(0.5, scale);
  const cells: TextCell[] = [];
  const lineSlopes: number[] = [];

  const pushWord = (wd: any): TextCell | null => {
    const txt = String(wd?.text || '').replace(/\s+/g, ' ').trim();
    const b = wd?.bbox;
    if (!txt || !b || b.x1 <= b.x0 || b.y1 <= b.y0) return null;
    const c: TextCell = {
      x: b.x0 * invScale,
      xEnd: b.x1 * invScale,
      y: ((b.y0 + b.y1) / 2) * invScale,
      text: txt,
    };
    cells.push(c);
    return c;
  };

  if (Array.isArray(res.data.blocks)) {
    for (const block of res.data.blocks) {
      for (const para of block?.paragraphs || []) {
        for (const line of para?.lines || []) {
          if (Array.isArray(line?.words) && line.words.length > 0) {
            const lineCells: TextCell[] = [];
            for (const wd of line.words) {
              const c = pushWord(wd);
              if (c) lineCells.push(c);
            }
            // คำนวณความเอียงของบรรทัด (slope = dy/dx) จากบรรทัดที่มีข้อความกว้าง >= 140pt และมีอย่างน้อย 4 คำ
            if (lineCells.length >= 4) {
              lineCells.sort((a, b) => a.x - b.x);
              const first = lineCells[0];
              const last = lineCells[lineCells.length - 1];
              const dx = last.x - first.x;
              if (dx >= 140) {
                const slope = (last.y - first.y) / dx;
                if (Math.abs(slope) <= 0.08) lineSlopes.push(slope);
              }
            }
          } else {
            pushWord(line);
          }
        }
      }
    }
  }

  // Coordinate Deskew: หากหน้ากระดาษถ่ายรูปเอียง (>= 0.15°) ปรับพิกัด Y ให้ขนานแนวนอน 0° ก่อนจัดกลุ่มแถว
  if (lineSlopes.length >= 3) {
    lineSlopes.sort((a, b) => a - b);
    const medianSlope = lineSlopes[Math.floor(lineSlopes.length / 2)];
    if (Math.abs(medianSlope) >= 0.0025) {
      for (const c of cells) {
        c.y = c.y - medianSlope * c.x;
      }
    }
  }

  return clusterAndStitchCellsToPageRows(cells, pageNum);
}

/** หมุน Canvas 90° / 180° / 270° (สำหรับหน้าสแกนที่ถูกเซฟตะแคง เช่น หน้า 49 แนวนอน) */
function rotateCanvas(src: HTMLCanvasElement, degrees: 90 | 180 | 270): HTMLCanvasElement {
  const dst = document.createElement('canvas');
  const swap = degrees === 90 || degrees === 270;
  dst.width = swap ? src.height : src.width;
  dst.height = swap ? src.width : src.height;
  const ctx = dst.getContext('2d');
  if (!ctx) return src;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, dst.width, dst.height);
  ctx.translate(dst.width / 2, dst.height / 2);
  ctx.rotate((degrees * Math.PI) / 180);
  ctx.drawImage(src, -src.width / 2, -src.height / 2);
  return dst;
}

/**
 * ปรับแสงพื้นหลังเฉพาะหน้าภาพถ่ายกล้องที่มีพื้นหลังสีเทา/เงามืด (avgLum < 225) ด้วย Soft Flat-Field Illumination Normalization
 * หมายเหตุ: หน้าสแกนขาวสะอาด (avgLum >= 225) จะไม่ถูกแตะต้องเลย เพื่อคงความคมชัด anti-aliasing ของฟอนต์ดอตเมทริกซ์ 100%
 */
function normalizeDarkPhotoCanvas(canvas: HTMLCanvasElement): void {
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return;
  const w = canvas.width;
  const h = canvas.height;
  if (w < 120 || h < 120) return;

  const imgData = ctx.getImageData(0, 0, w, h);
  const d = imgData.data;

  // 1) สุ่มตรวจความสว่างเฉลี่ยบริเวณกลางหน้ากระดาษ (15%..85%) — ใช้เวลา < 1ms
  let lumSum = 0;
  let lumCnt = 0;
  const yStart = Math.floor(h * 0.15);
  const yEnd = Math.floor(h * 0.85);
  const xStart = Math.floor(w * 0.15);
  const xEnd = Math.floor(w * 0.85);
  const step = Math.max(12, Math.floor(Math.min(w, h) / 45));
  for (let y = yStart; y < yEnd; y += step) {
    const rowOff = y * w * 4;
    for (let x = xStart; x < xEnd; x += step) {
      const i = rowOff + x * 4;
      lumSum += 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      lumCnt++;
    }
  }
  const avgLum = lumCnt > 0 ? lumSum / lumCnt : 255;
  if (avgLum >= 225) return; // หน้าสแกนขาวสะอาดอยู่แล้ว → ไม่ต้องปรับ!

  // 2) ประมาณพื้นหลังท้องถิ่นแบบบล็อก 48×48px (85th percentile) แล้วหารปรับแสงแบบนุ่มนวล (คง anti-aliasing เต็มที่)
  const bs = 48;
  const gx = Math.ceil(w / bs);
  const gy = Math.ceil(h / bs);
  const bgGrid = new Float32Array(gx * gy);
  const sampleBuf = new Float32Array(256);

  for (let by = 0; by < gy; by++) {
    const y0 = by * bs;
    const y1 = Math.min(h, y0 + bs);
    for (let bx = 0; bx < gx; bx++) {
      const x0 = bx * bs;
      const x1 = Math.min(w, x0 + bs);
      let n = 0;
      for (let y = y0; y < y1; y += 4) {
        const ro = y * w * 4;
        for (let x = x0; x < x1; x += 4) {
          const i = ro + x * 4;
          sampleBuf[n++] = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
        }
      }
      const sub = sampleBuf.subarray(0, n);
      sub.sort();
      const p85 = n > 0 ? sub[Math.min(n - 1, Math.floor(n * 0.85))] : avgLum;
      bgGrid[by * gx + bx] = Math.max(40, p85);
    }
  }

  const edgeX = Math.floor(w * 0.018);
  const edgeY = Math.floor(h * 0.015);
  for (let y = 0; y < h; y++) {
    const fy = (y + 0.5) / bs - 0.5;
    const by0 = Math.max(0, Math.min(gy - 1, Math.floor(fy)));
    const by1 = Math.min(gy - 1, by0 + 1);
    const wy = Math.max(0, Math.min(1, fy - by0));
    const ro = y * w * 4;
    const isTopBottomEdge = y < edgeY || y >= h - edgeY;
    for (let x = 0; x < w; x++) {
      const i = ro + x * 4;
      // ตัดขอบเงาดำนอกกระดาษของภาพถ่ายมือถือ (เช่น แถบดำด้านซ้ายของหน้า 8 / หน้า 21) เพื่อไม่ให้ Tesseract แบ่งบรรทัดเพี้ยน
      if (isTopBottomEdge || x < edgeX || x >= w - edgeX) {
        d[i] = 255;
        d[i + 1] = 255;
        d[i + 2] = 255;
        continue;
      }
      const fx = (x + 0.5) / bs - 0.5;
      const bx0 = Math.max(0, Math.min(gx - 1, Math.floor(fx)));
      const bx1 = Math.min(gx - 1, bx0 + 1);
      const wx = Math.max(0, Math.min(1, fx - bx0));
      const bg =
        (bgGrid[by0 * gx + bx0] * (1 - wx) + bgGrid[by0 * gx + bx1] * wx) * (1 - wy) +
        (bgGrid[by1 * gx + bx0] * (1 - wx) + bgGrid[by1 * gx + bx1] * wx) * wy;
      const lum = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
      const r = lum / bg;
      let v = Math.round(((r - 0.48) / 0.40) * 255);
      if (v < 0) v = 0;
      else if (v > 255) v = 255;
      d[i] = v;
      d[i + 1] = v;
      d[i + 2] = v;
    }
  }

  ctx.putImageData(imgData, 0, 0);
}

/** อ่าน OCR พร้อมตรวจจับและหมุนอัตโนมัติหากหน้าถูกสแกนตะแคง 90°/270° (เช่น หน้าแนวนอนในเอกสารแนวตั้ง) */
async function ocrCanvasWithAutoOrientation(
  canvas: HTMLCanvasElement,
  worker: any,
  pageNum: number,
  scale: number
): Promise<PageRow[]> {
  const countDateRows = (rows: PageRow[]) => rows.filter(r => Boolean(extractDateFromRow(r.text))).length;
  const isSidewaysLandscape = canvas.width > canvas.height * 1.15;

  if (isSidewaysLandscape) {
    // สแกนเนอร์มักบันทึกหน้าตะแคงหมุนตามเข็ม 90° → ลองหมุนทวนเข็ม 270° (-90°) ก่อนเป็นอันดับแรก
    const rot270 = rotateCanvas(canvas, 270);
    const rows270 = await ocrCanvasToPageRows(rot270, worker, pageNum, scale);
    rot270.width = 0;
    rot270.height = 0;
    const score270 = countDateRows(rows270);
    if (score270 >= 2) return rows270;

    // ลองหมุน 90° และ 0° (กรณีเป็นสเตทเมนต์แนวนอนจริง) แล้วเลือกทิศทางที่อ่านวันที่ได้มากที่สุด
    const rot90 = rotateCanvas(canvas, 90);
    const rows90 = await ocrCanvasToPageRows(rot90, worker, pageNum, scale);
    rot90.width = 0;
    rot90.height = 0;
    const score90 = countDateRows(rows90);
    if (score90 > score270 && score90 >= 2) return rows90;

    const rows0 = await ocrCanvasToPageRows(canvas, worker, pageNum, scale);
    const score0 = countDateRows(rows0);
    if (score0 >= score270 && score0 >= score90) return rows0;
    return score270 >= score90 ? rows270 : rows90;
  }

  const rows0 = await ocrCanvasToPageRows(canvas, worker, pageNum, scale);
  if (countDateRows(rows0) >= 1 || rows0.length < 3) return rows0;

  // Safety fallback: กรณีหน้าแนวตั้งแต่เนื้อหาข้างในตะแคง 90°/270° จนไม่เจอวันที่เลย
  let bestRows = rows0;
  let bestScore = 0;
  for (const deg of [270, 90] as const) {
    const rot = rotateCanvas(canvas, deg);
    const candidate = await ocrCanvasToPageRows(rot, worker, pageNum, scale);
    rot.width = 0;
    rot.height = 0;
    const sc = countDateRows(candidate);
    if (sc > bestScore) {
      bestScore = sc;
      bestRows = candidate;
      if (sc >= 3) break;
    }
  }
  return bestRows;
}

/** เรนเดอร์หน้า PDF แบบคมชัด (ปรับแสงอัตโนมัติเฉพาะหน้าถ่ายรูปมืด/เทา โดยคงเส้น anti-aliasing ของหน้าสแกนขาวเดิมไว้ 100%) */
async function renderPageForFastOcr(doc: any, pageNum: number, scale: number): Promise<HTMLCanvasElement | null> {
  const page = await doc.getPage(pageNum);
  const vp = page.getViewport({ scale });
  const canvas = document.createElement('canvas');
  canvas.width = Math.max(1, Math.ceil(vp.width));
  canvas.height = Math.max(1, Math.ceil(vp.height));
  const ctx = canvas.getContext('2d', { willReadFrequently: true });
  if (!ctx) return null;
  ctx.fillStyle = '#FFFFFF';
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  normalizeDarkPhotoCanvas(canvas);
  return canvas;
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
    const ctx = canvas.getContext('2d', { willReadFrequently: true })!;
    ctx.drawImage(img, 0, 0);
    normalizeDarkPhotoCanvas(canvas);
    const tesseractMod: any = await import('tesseract.js');
    const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
    if (!createWorker) return [];
    try {
      worker = await createWorker('tha+eng', 1, {
        workerPath: '/tesseract/worker.min.js',
        corePath: '/tesseract/',
        langPath: '/tesseract/lang-data',
        errorHandler: () => { /* ignore */ },
      });
    } catch {
      worker = await createWorker('tha+eng', 1, {
        workerPath: '/tesseract/worker.min.js',
        corePath: '/tesseract/',
        errorHandler: () => { /* ignore */ },
      });
    }
    try { await worker.setParameters({ tessedit_pageseg_mode: '6' }); } catch { /* ignore */ }
    return await ocrCanvasWithAutoOrientation(canvas, worker, 1, 1.5);
  } finally {
    if (worker) { try { await worker.terminate(); } catch { /* ignore */ } }
    URL.revokeObjectURL(url);
  }
}

/**
 * ตรวจหาเลขหน้าที่มีรายการตกหล่น (หน้า 0 แถว, หน้าที่มีส่วนต่างยอดคงเหลือภายใน, หรือรอยต่อข้ามหน้าไม่ตรงกัน)
 * เพื่อส่งกลับไปอ่านซ้ำเฉพาะหน้าที่มีปัญหาด้วย PSM 4 + ความละเอียดสูงขึ้น (หน้าปกติที่ดุล 0.00 จะไม่ถูกอ่านซ้ำเลย)
 */
export function findGapPagesToReOcr(
  rowsByPage: PageRow[][],
  totalPages: number,
  bankOverride = 'AUTO',
  maxPages = 28
): number[] {
  const flatRows = rowsByPage.flat();
  if (flatRows.length === 0) return [];

  const probe = parseStatementRows(flatRows, 'probe.pdf', totalPages, bankOverride);
  const countByPage = new Map<number, number>();
  for (const tx of probe.transactions) {
    countByPage.set(tx.page, (countByPage.get(tx.page) || 0) + 1);
  }

  const severity = new Map<number, number>();
  const addFlag = (pageNum: number, weight: number) => {
    if (pageNum < 1 || pageNum > totalPages) return;
    severity.set(pageNum, (severity.get(pageNum) || 0) + weight);
  };

  for (let p = 1; p <= totalPages; p++) {
    if ((countByPage.get(p) || 0) === 0) {
      addFlag(p, 1_000_000);
    }
  }

  let prevBal = probe.summary.beginning_balance;
  for (let i = 0; i < probe.transactions.length; i++) {
    const tx = probe.transactions[i];
    const exp = round2(prevBal + (tx.credit || 0) - (tx.debit || 0));
    const diff = Math.abs(exp - tx.balance);
    if (diff > 0.05) {
      addFlag(tx.page, diff + 10);
      // หากรอยต่อระหว่างหน้า (p-1 -> p) กระโดด ให้ตรวจซ้ำทั้งหน้าก่อนหน้า (อาจตกแถวสุดท้าย) และหน้าปัจจุบัน (อาจตกแถวแรก)
      if (i > 0 && probe.transactions[i - 1].page !== tx.page) {
        addFlag(probe.transactions[i - 1].page, diff + 10);
      }
    }
    prevBal = tx.balance;
  }

  return Array.from(severity.entries())
    .sort((a, b) => b[1] - a[1] || a[0] - b[0])
    .slice(0, maxPages)
    .map(([p]) => p)
    .sort((a, b) => a - b);
}

/**
 * ผสานแถวรายการเดินบัญชีจาก 2 รอบ OCR (PSM 6 และ PSM 4) บนหน้าเดียวกันด้วยพิกัด Y (pt)
 * โดยเก็บแถวที่อีกโหมดหนึ่งพลาด (เช่น 1902 BD ที่มีช่องว่างกว้าง หรือแถวบนสุด/ล่างสุดใกล้ตราปั๊ม) โดยไม่ทำให้เกิดแถวซ้ำ
 */
export function mergeComplementaryPageRows(pass1Rows: PageRow[], pass2Rows: PageRow[]): PageRow[] {
  if (pass2Rows.length === 0) return pass1Rows;
  if (pass1Rows.length === 0) return pass2Rows;

  const isTxLikeRow = (r: PageRow): { bal: number } | null => {
    if (isSummaryOrHeaderRow(r.text)) return null;
    const amts = extractAmountsFromRow(r, 0);
    if (amts.length < 2) return null;
    const hasDate = Boolean(extractDateFromRow(r.text));
    const hasSig = /\b(?:1601|1602|1603|1604|1610|1611|1612|1613|1614|1615|1616|1618|1619|1701|1702|1710|1711|1712|1901|1902|TW|WN|TN|BD|WD|DP|DN)\b/i.test(r.text);
    if (!hasDate && !hasSig) return null;
    return { bal: amts[amts.length - 1].absValue };
  };

  const tx1 = pass1Rows.map(r => ({ r, info: isTxLikeRow(r) })).filter(x => x.info !== null);
  const tx2 = pass2Rows.map(r => ({ r, info: isTxLikeRow(r) })).filter(x => x.info !== null);

  const primary = tx2.length > tx1.length ? pass2Rows : pass1Rows;
  const secondaryTx = tx2.length > tx1.length ? tx1 : tx2;
  const existingTx = (tx2.length > tx1.length ? tx2 : tx1).map(x => ({ y: x.r.y, bal: x.info!.bal }));

  const merged: PageRow[] = [...primary];
  for (const cand of secondaryTx) {
    const cy = cand.r.y;
    const cBal = cand.info!.bal;
    const isDuplicate = existingTx.some(
      ex => Math.abs(ex.y - cy) <= 4.8 || (Math.abs(ex.y - cy) <= 14 && Math.abs(ex.bal - cBal) <= 0.05)
    );
    if (!isDuplicate) {
      merged.push(cand.r);
      existingTx.push({ y: cy, bal: cBal });
    }
  }

  merged.sort((a, b) => a.y - b.y);
  return merged;
}

async function ocrScannedPdfPagesToRows(
  doc: any,
  totalPages: number,
  bankOverride: string,
  onProgress?: (msg: string) => void
): Promise<PageRow[]> {
  const tesseractMod: any = await import('tesseract.js');
  const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
  if (!createWorker) return [];

  const ocrScale = 2.2;
  const retryScale = 2.8;
  const hwCores = typeof navigator !== 'undefined' && navigator.hardwareConcurrency ? navigator.hardwareConcurrency : 4;
  const poolSize = Math.min(totalPages, Math.min(4, Math.max(2, hwCores - 1)));
  const workers: any[] = [];
  const rowsByPage: PageRow[][] = Array.from({ length: totalPages }, () => []);

  const spawnWorker = async (lang: 'eng' | 'tha+eng') => {
    let w: any;
    try {
      w = await createWorker(lang, 1, {
        workerPath: '/tesseract/worker.min.js',
        corePath: '/tesseract/',
        langPath: '/tesseract/lang-data',
        errorHandler: () => { /* ignore */ },
      });
    } catch {
      w = await createWorker(lang, 1, {
        workerPath: '/tesseract/worker.min.js',
        corePath: '/tesseract/',
        errorHandler: () => { /* ignore */ },
      });
    }
    try { await w.setParameters({ tessedit_pageseg_mode: '6' }); } catch { /* ignore */ }
    return w;
  };

  try {
    // ขั้นที่ 1: ทดสอบอ่านหน้า 1 ด้วยโหมดเร็ว (eng) ก่อน เพื่อตรวจว่าเป็นสเตทเมนต์ภาษาอังกฤษล้วน (เช่น กรุงศรี BAY) หรือไม่
    // หากเป็น BAY / อังกฤษล้วน การใช้ eng อย่างเดียวจะเร็วกว่า tha+eng ถึง 3-4 เท่า และไม่มีอักษรไทยเพี้ยน ("ซ พ้ พ")!
    onProgress?.(`กำลังตรวจสอบรูปแบบธนาคาร หน้า 1/${totalPages}…`);
    const p1Canvas = await renderPageForFastOcr(doc, 1, ocrScale);
    let chosenLang: 'eng' | 'tha+eng' = bankOverride === 'BAY' ? 'eng' : 'tha+eng';
    let firstWorker: any = null;
    let startPage = 1;

    if (p1Canvas) {
      firstWorker = await spawnWorker('eng');
      workers.push(firstWorker);
      const p1Rows = await ocrCanvasWithAutoOrientation(p1Canvas, firstWorker, 1, ocrScale);
      const p1Text = p1Rows.map(r => r.text).join('\n');
      const detected = detectBankCode(p1Text, bankOverride);
      const hasBayPattern = detected === 'BAY' || /\b(?:BANK\s*OF\s*AYUDHYA|KRUNGSRI|TLR\.?ID|FRBR|1612|1712|1602)\b/i.test(p1Text);
      const hasEnglishTable = /\b(?:DATE|BALANCE|WITHDRAWAL|DEPOSIT|STATEMENT)\b/i.test(p1Text) && p1Rows.some(r => extractDateFromRow(r.text));

      if (hasBayPattern || (bankOverride === 'AUTO' && hasEnglishTable && !/KBANK|SCB|KTB|GSB/.test(detected))) {
        chosenLang = 'eng';
        rowsByPage[0] = p1Rows;
        startPage = 2;
      } else {
        // เอกสารมีภาษาไทย (เช่น KBANK/SCB/KTB ภาษาไทย) → สลับไปใช้ tha+eng
        chosenLang = 'tha+eng';
        try { await firstWorker.terminate(); } catch { /* ignore */ }
        workers.length = 0;
        firstWorker = await spawnWorker('tha+eng');
        workers.push(firstWorker);
        rowsByPage[0] = await ocrCanvasWithAutoOrientation(p1Canvas, firstWorker, 1, ocrScale);
        startPage = 2;
      }
      p1Canvas.width = 0;
      p1Canvas.height = 0;
    }

    if (totalPages < startPage) {
      return rowsByPage.flat();
    }

    // ขั้นที่ 2: เปิด Worker Pool ขนานกัน (2–4 คอร์พร้อมกัน) อ่านหน้าที่เหลือทั้งหมด
    const modeLabel = chosenLang === 'eng' ? 'โหมดเร็ว ENG' : 'ไทย+อังกฤษ';
    onProgress?.(`กำลังเตรียมเอนจิน OCR ${poolSize} คอร์พร้อมกัน (${modeLabel})…`);
    const extraCount = Math.max(0, Math.min(poolSize, totalPages - startPage + 1) - workers.length);
    if (extraCount > 0) {
      const extras = await Promise.all(Array.from({ length: extraCount }, () => spawnWorker(chosenLang)));
      workers.push(...extras);
    }

    // คิวงานอ่านหน้า PDF แบบขนาน (เรนเดอร์ทีละหน้าตามคิวเพื่อไม่กิน RAM)
    let nextPage = startPage;
    let completed = startPage - 1;
    let renderChain: Promise<void> = Promise.resolve();

    const renderPageSerialized = (pageNum: number, scale: number): Promise<HTMLCanvasElement | null> => {
      let result: HTMLCanvasElement | null = null;
      const job = renderChain.then(async () => {
        result = await renderPageForFastOcr(doc, pageNum, scale);
      });
      renderChain = job.catch(() => { /* continue */ });
      return job.then(() => result);
    };

    const runWorkerLoop = async (worker: any) => {
      while (true) {
        const p = nextPage++;
        if (p > totalPages) break;
        const canvas = await renderPageSerialized(p, ocrScale);
        if (canvas) {
          rowsByPage[p - 1] = await ocrCanvasWithAutoOrientation(canvas, worker, p, ocrScale);
          canvas.width = 0;
          canvas.height = 0;
        }
        completed++;
        onProgress?.(`กำลังอ่านสเตทเมนต์ (${workers.length} คอร์ • ${modeLabel}): เสร็จแล้ว ${completed}/${totalPages} หน้า…`);
      }
    };

    await Promise.all(workers.map(w => runWorkerLoop(w)));

    // ขั้นที่ 3 (Targeted Gap-Page Recovery): ตรวจหาเฉพาะหน้าที่ยอดไม่ต่อเนื่องหรือตกแถว (เช่น หน้าถ่ายรูปมืด, แถวท้ายหน้าใกล้ตราปั๊ม, 1902 BD)
    // แล้วอ่านซ้ำเฉพาะหน้าเหล่านั้นด้วย PSM 4 + ความละเอียดสูงขึ้น (2.8x) และผสานแถวที่เคยหายกลับเข้ามา
    const gapPages = findGapPagesToReOcr(rowsByPage, totalPages, bankOverride);
    if (gapPages.length > 0 && workers.length > 0) {
      await Promise.all(
        workers.map(w => w.setParameters({ tessedit_pageseg_mode: '4' }).catch(() => { /* ignore */ }))
      );
      let gapCursor = 0;
      let gapDone = 0;
      const runGapWorkerLoop = async (worker: any) => {
        while (true) {
          const idx = gapCursor++;
          if (idx >= gapPages.length) break;
          const p = gapPages[idx];
          const canvas = await renderPageSerialized(p, retryScale);
          if (canvas) {
            const retryRows = await ocrCanvasWithAutoOrientation(canvas, worker, p, retryScale);
            canvas.width = 0;
            canvas.height = 0;
            rowsByPage[p - 1] = mergeComplementaryPageRows(rowsByPage[p - 1], retryRows);
          }
          gapDone++;
          onProgress?.(`กำลังตรวจซ่อมหน้าที่พบช่องว่าง (${gapDone}/${gapPages.length} หน้า • โหมดความละเอียดสูง)…`);
        }
      };
      await Promise.all(workers.map(w => runGapWorkerLoop(w)));
    }

    return rowsByPage.flat();
  } finally {
    await Promise.all(workers.map(w => w.terminate().catch(() => { /* ignore */ })));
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
