/**
 * แบบฟอร์มสร้างใบเสนอราคา (โทนสีฟ้า) — กรอกครบทุกช่องตามแบบใบเสนอราคา แล้วสร้าง PDF
 * ข้อมูลบริษัทและบัญชีรับชำระเงินเป็นค่าคงที่ (DEFAULT_COMPANY / DEFAULT_PAYMENT) ส่วนอื่นเว้นว่างให้กรอกทุกใบ
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import QRCode from 'qrcode';
import PdfPreviewModal from './PdfPreviewModal';
import type React from 'react';
import { Download, Plus, RefreshCw, Trash2, ImagePlus, RotateCcw, Eye, X } from 'lucide-react';
import { buildPromptPayPayload, computeQuotationTotals, type QuotationData, type QuotationItem } from '../services/quotationPdf';
import defaultLogoUrl from '../../../assets/brand/qisheng-logo-little.jpg';

/** ข้อมูลในฟอร์ม = ข้อมูลใบเสนอราคา (ยกเว้นไฟล์โลโก้) + โลโก้ที่ผู้ใช้เลือกเอง (data URL) */
export type QuotationFormValue = Omit<QuotationData, 'logoBytes'> & { logoDataUrl?: string };

export const DEFAULT_LOGO_URL = defaultLogoUrl;

const PROFILE_KEY = 'qs.quotation.profile';

const today = () => new Date().toISOString().slice(0, 10);
const addDays = (iso: string, n: number) => {
  const d = new Date(`${iso}T00:00:00`);
  d.setDate(d.getDate() + n);
  return d.toISOString().slice(0, 10);
};

// ---------------- เลขที่ใบเสนอราคาอัตโนมัติ ----------------
const LAST_NO_KEY = 'qs.quotation.lastNo';
const FIRST_QUOTE_NO = 'EST00001';

/** เลขถัดไป: เพิ่มตัวเลขท้ายสุด 1 คงจำนวนหลักเดิม — "EST00009" → "EST00010", "QT2569-0001" → "QT2569-0002" */
export function nextQuoteNo(no: string): string {
  const m = /^(.*?)(\d+)(\D*)$/.exec((no || '').trim());
  if (!m) return FIRST_QUOTE_NO;
  const n = String(Number(m[2]) + 1).padStart(m[2].length, '0');
  return `${m[1]}${n}${m[3]}`;
}

/** เลขที่ออกล่าสุด (จำไว้ในเบราว์เซอร์) */
export function getLastIssuedQuoteNo(): string | null {
  try { return localStorage.getItem(LAST_NO_KEY); } catch { return null; }
}

/** บันทึกว่าออกเลขนี้แล้ว — คืนเลขถัดไปสำหรับใบต่อไป */
export function markQuoteNoIssued(no: string): string {
  try { if (no.trim()) localStorage.setItem(LAST_NO_KEY, no.trim()); } catch { /* ไม่จำก็ยังใช้งานได้ */ }
  return nextQuoteNo(no);
}

// ---------------- ข้อมูลบริษัทค่าเริ่มต้น ----------------
/** ธนาคารในประเทศไทย — ชื่อทางการ (ในเอกสารพิมพ์ตามชื่อนี้) */
export const THAI_BANKS = [
  'ธนาคารกรุงเทพ จำกัด (มหาชน)',
  'ธนาคารกสิกรไทย จำกัด (มหาชน)',
  'ธนาคารกรุงไทย จำกัด (มหาชน)',
  'ธนาคารไทยพาณิชย์ จำกัด (มหาชน)',
  'ธนาคารกรุงศรีอยุธยา จำกัด (มหาชน)',
  'ธนาคารทหารไทยธนชาต จำกัด (มหาชน)',
  'ธนาคารออมสิน',
  'ธนาคารเพื่อการเกษตรและสหกรณ์การเกษตร',
  'ธนาคารอาคารสงเคราะห์',
  'ธนาคารยูโอบี จำกัด (มหาชน)',
  'ธนาคารซีไอเอ็มบี ไทย จำกัด (มหาชน)',
  'ธนาคารแลนด์ แอนด์ เฮ้าส์ จำกัด (มหาชน)',
  'ธนาคารเกียรตินาคินภัทร จำกัด (มหาชน)',
  'ธนาคารทิสโก้ จำกัด (มหาชน)',
  'ธนาคารไอซีบีซี (ไทย) จำกัด (มหาชน)',
  'ธนาคารไทยเครดิต จำกัด (มหาชน)',
  'ธนาคารอิสลามแห่งประเทศไทย',
  'ธนาคารสแตนดาร์ดชาร์เตอร์ด (ไทย) จำกัด (มหาชน)',
  'ธนาคารพัฒนาวิสาหกิจขนาดกลางและขนาดย่อมแห่งประเทศไทย',
  'ธนาคารเพื่อการส่งออกและนำเข้าแห่งประเทศไทย',
];

/** ชื่อย่อเดิม (ที่อาจจำไว้ในเบราว์เซอร์) → ชื่อทางการ */
const LEGACY_BANK_NAMES: Record<string, string> = {
  'กรุงเทพ': THAI_BANKS[0], 'กสิกรไทย': THAI_BANKS[1], 'กรุงไทย': THAI_BANKS[2], 'ไทยพาณิชย์': THAI_BANKS[3],
  'กรุงศรีอยุธยา': THAI_BANKS[4], 'ทหารไทยธนชาต (ttb)': THAI_BANKS[5], 'ออมสิน': THAI_BANKS[6],
  'เพื่อการเกษตรและสหกรณ์การเกษตร (ธ.ก.ส.)': THAI_BANKS[7], 'อาคารสงเคราะห์ (ธอส.)': THAI_BANKS[8],
  'ยูโอบี': THAI_BANKS[9], 'ซีไอเอ็มบี ไทย': THAI_BANKS[10], 'แลนด์ แอนด์ เฮ้าส์': THAI_BANKS[11],
  'เกียรตินาคินภัทร': THAI_BANKS[12], 'ทิสโก้': THAI_BANKS[13], 'ไอซีบีซี (ไทย)': THAI_BANKS[14],
  'ไทยเครดิต': THAI_BANKS[15], 'อิสลามแห่งประเทศไทย': THAI_BANKS[16], 'สแตนดาร์ดชาร์เตอร์ด (ไทย)': THAI_BANKS[17],
  'พัฒนาวิสาหกิจขนาดกลางและขนาดย่อมแห่งประเทศไทย (SME D Bank)': THAI_BANKS[18],
  'เพื่อการส่งออกและนำเข้าแห่งประเทศไทย (EXIM Bank)': THAI_BANKS[19],
};
const officialBankName = (name?: string) => (name ? LEGACY_BANK_NAMES[name.trim()] ?? name : name);

/** เงื่อนไขชำระค่าเริ่มต้น (ค่าคงที่ของบริษัท) */
export const DEFAULT_PAYMENT_TERMS = 'โอนชำระก่อนส่งสินค้า';

export const DEFAULT_COMPANY: QuotationFormValue['company'] = {
  name: 'บริษัท ฉี่ เชิง คอนซัลติ้ง จำกัด',
  address: '888/11 หมู่ที่ 4 ตำบลมาบยางพร อำเภอปลวกแดง จังหวัดระยอง 21140',
  taxId: '0215560005884',
  phone: '',
  line: '',
  email: '',
  website: '',
};

/**
 * บัญชีรับชำระเงินค่าเริ่มต้นของบริษัท — ใส่ข้อมูลบัญชีจริงที่นี่ (ยังรอข้อมูลจากผู้ใช้)
 * promptPayId: เบอร์มือถือ 10 หลัก หรือเลขประจำตัวผู้เสียภาษี 13 หลัก → ใช้สร้าง QR ในเอกสาร
 */
export const DEFAULT_PAYMENT: NonNullable<QuotationFormValue['payment']> = {
  promptPayId: '',
  bank: '',
  accountNo: '',
  accountName: '',
};

/**
 * ค่าคงที่ของบริษัท: ช่องที่มีค่าเริ่มต้น ใช้ค่าเริ่มต้นเสมอทุกครั้งที่เปิดฟอร์ม (แก้ได้เฉพาะใบนั้น)
 * ช่องที่ค่าเริ่มต้นว่าง ใช้ค่าที่เคยกรอกไว้ในเบราว์เซอร์
 */
const mergePreferDefaults = <T extends Record<string, any>>(base: T, saved: unknown): T => {
  const out: Record<string, any> = { ...base };
  if (saved && typeof saved === 'object') {
    for (const [k, val] of Object.entries(saved as Record<string, any>)) {
      const def = base[k];
      if ((def === '' || def === undefined || def === null) && val !== '' && val !== undefined && val !== null) out[k] = val;
    }
  }
  return out as T;
};

const emptyItem = (): QuotationItem => ({ name: '', details: '', qty: 1, unit: '', price: 0, discount: 0 });

export function createDefaultQuotation(): QuotationFormValue {
  const date = today();
  const last = getLastIssuedQuoteNo();
  const base: QuotationFormValue = {
    quoteNo: last ? nextQuoteNo(last) : FIRST_QUOTE_NO,
    date,
    dueDate: addDays(date, 7),
    copyLabel: 'ต้นฉบับ',
    // ค่าคงที่ของบริษัท: ข้อมูลบริษัท + บัญชีรับชำระเงิน — ส่วนอื่นเว้นว่างให้กรอกทีหลัง
    company: { ...DEFAULT_COMPANY },
    payment: { ...DEFAULT_PAYMENT },
    paymentTerms: DEFAULT_PAYMENT_TERMS,
    customer: { name: '', company: '', companyPhone: '', address: '', taxId: '', phone: '', email: '' },
    seller: { name: '', phone: '', email: '', line: '' },
    projectName: '',
    reference: '',
    items: [emptyItem()],
    vatRate: 7,
    notes: '',
    approverName: '',
  };
  // ช่องของบริษัท/บัญชีที่ค่าเริ่มต้นยังว่าง (เช่น เบอร์โทร, LINE) ใช้ค่าที่เคยกรอกไว้ + โลโก้ที่เลือกเอง
  try {
    const saved = JSON.parse(localStorage.getItem(PROFILE_KEY) || 'null');
    if (saved && typeof saved === 'object') {
      return {
        ...base,
        company: mergePreferDefaults(base.company, saved.company),
        payment: (() => { const p = mergePreferDefaults(base.payment!, saved.payment); return { ...p, bank: officialBankName(p.bank) }; })(),
        logoDataUrl: saved.logoDataUrl || undefined,
      };
    }
  } catch { /* ไม่มี/อ่านไม่ได้ → ใช้ค่าเริ่มต้น */ }
  return base;
}

interface QuotationFormProps {
  value: QuotationFormValue;
  onChange: (next: QuotationFormValue) => void;
  /** สร้างไฟล์ PDF จากข้อมูลในฟอร์ม (สำหรับดูตัวอย่าง) */
  onBuildPdf: () => Promise<Uint8Array>;
  /** ดาวน์โหลดไฟล์ที่ดูตัวอย่างอยู่ — เลขที่ใบนี้ถูกนับว่าออกแล้ว */
  onDownloadPdf: (bytes: Uint8Array, quoteNo: string) => void;
}

const fmt = (satang: number) => (satang / 100).toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

const inputCls = 'w-full box-border px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:border-sky-500 focus:ring-2 focus:ring-sky-100 outline-none';

function Field({ label, children, className = '' }: { label: string; children: React.ReactNode; className?: string }) {
  return (
    <label className={`block ${className}`}>
      <span className="block text-[11px] font-bold text-slate-600 mb-1">{label}</span>
      {children}
    </label>
  );
}

function Section({ title, children, aside }: { title: string; children: React.ReactNode; aside?: React.ReactNode }) {
  return (
    <section className="border border-sky-100 rounded-2xl p-4 bg-white">
      <div className="flex items-center justify-between gap-2 mb-3">
        <h4 className="text-xs font-extrabold text-sky-900 flex items-center gap-2">
          <span className="w-1.5 h-4 rounded-full bg-sky-500" />{title}
        </h4>
        {aside}
      </div>
      {children}
    </section>
  );
}

export default function QuotationForm({ value: v, onChange, onBuildPdf, onDownloadPdf }: QuotationFormProps) {
  // ---------------- ตัวอย่างก่อนดาวน์โหลด & ดาวน์โหลดทันที ----------------
  const [building, setBuilding] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [buildError, setBuildError] = useState<string | null>(null);
  const [preview, setPreview] = useState<{ bytes: Uint8Array; quoteNo: string } | null>(null);
  const closePreview = useCallback(() => setPreview(null), []);
  const openPreview = async () => {
    setBuilding(true);
    setBuildError(null);
    try {
      setPreview({ bytes: await onBuildPdf(), quoteNo: v.quoteNo });
    } catch (err: any) {
      setBuildError(String(err?.message || err));
    } finally { setBuilding(false); }
  };
  const downloadDirect = async () => {
    setDownloading(true);
    setBuildError(null);
    try {
      const bytes = await onBuildPdf();
      onDownloadPdf(bytes, v.quoteNo);
    } catch (err: any) {
      setBuildError(String(err?.message || err));
    } finally { setDownloading(false); }
  };
  const downloadFromPreview = () => {
    if (!preview) return;
    onDownloadPdf(preview.bytes, preview.quoteNo);
    closePreview();
  };

  const logoInputRef = useRef<HTMLInputElement>(null);
  const set = (patch: Partial<QuotationFormValue>) => onChange({ ...v, ...patch });
  const setCompany = (patch: Partial<QuotationFormValue['company']>) => set({ company: { ...v.company, ...patch } });
  const setCustomer = (patch: Partial<QuotationFormValue['customer']>) => set({ customer: { ...v.customer, ...patch } });
  const setSeller = (patch: Partial<NonNullable<QuotationFormValue['seller']>>) => set({ seller: { ...v.seller, ...patch } });
  const setPayment = (patch: Partial<NonNullable<QuotationFormValue['payment']>>) => set({ payment: { ...v.payment, ...patch } });
  const setItem = (idx: number, patch: Partial<QuotationItem>) => set({ items: v.items.map((it, i) => (i === idx ? { ...it, ...patch } : it)) });

  // จำเฉพาะข้อมูลบริษัท/บัญชีรับชำระเงิน/โลโก้ไว้ในเบราว์เซอร์ (ใช้กับช่องที่ค่าคงที่ยังว่าง)
  useEffect(() => {
    try {
      localStorage.setItem(PROFILE_KEY, JSON.stringify({ company: v.company, payment: v.payment, logoDataUrl: v.logoDataUrl }));
    } catch { /* พื้นที่เต็ม/ปิดไว้ → ไม่จำ */ }
  }, [v.company, v.payment, v.logoDataUrl]);

  const totals = computeQuotationTotals(v.items, v.vatRate ?? 7);
  // อ่านใหม่ทุกครั้งที่เลขเปลี่ยน (หลังสร้าง เลขในฟอร์มเลื่อน → ข้อความใบล่าสุดอัปเดตตาม)
  const lastIssued = useMemo(() => getLastIssuedQuoteNo(), [v.quoteNo]);

  // ตัวอย่าง QR พร้อมเพย์ (ใช้ข้อมูลเดียวกับที่ใส่ใน PDF — ยอดสุทธิ)
  const promptPayDigits = (v.payment?.promptPayId || '').replace(/\D/g, '');
  const promptPayPayload = promptPayDigits ? buildPromptPayPayload(promptPayDigits, totals.netSatang / 100) : null;
  const [qrUrl, setQrUrl] = useState<string | null>(null);
  useEffect(() => {
    let cancelled = false;
    if (!promptPayPayload) { setQrUrl(null); return; }
    QRCode.toDataURL(promptPayPayload, { errorCorrectionLevel: 'M', margin: 1, width: 192, color: { dark: '#0F2A3A', light: '#FFFFFF' } })
      .then(url => { if (!cancelled) setQrUrl(url); })
      .catch(() => { if (!cancelled) setQrUrl(null); });
    return () => { cancelled = true; };
  }, [promptPayPayload]);

  const pickLogo = (file?: File) => {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => set({ logoDataUrl: String(reader.result || '') || undefined });
    reader.readAsDataURL(file);
  };

  return (
    <div className="bg-white border border-sky-200/80 rounded-3xl p-5 md:p-7 shadow-sm space-y-5" data-testid="quotation-form">
      {/* หัว: โลโก้ + บริษัท | เลขที่/วันที่ */}
      <div className="flex flex-col lg:flex-row gap-5 pb-5 border-b border-sky-100">
        <div className="flex gap-4 flex-1 min-w-0">
          <div className="shrink-0 flex flex-col items-center gap-1.5">
            <div className="w-20 h-20 rounded-xl border border-sky-100 bg-white flex items-center justify-center overflow-hidden">
              <img src={v.logoDataUrl || DEFAULT_LOGO_URL} alt="โลโก้บริษัท" className="max-w-full max-h-full object-contain" />
            </div>
            <div className="flex gap-1">
              <button type="button" onClick={() => logoInputRef.current?.click()} title="เปลี่ยนโลโก้ (PNG/JPG)"
                className="p-1 rounded-md border border-sky-200 text-sky-700 hover:bg-sky-50 cursor-pointer"><ImagePlus size={13} /></button>
              {v.logoDataUrl && (
                <button type="button" onClick={() => set({ logoDataUrl: undefined })} title="ใช้โลโก้ QISHENG เดิม"
                  className="p-1 rounded-md border border-slate-200 text-slate-500 hover:bg-slate-50 cursor-pointer"><RotateCcw size={13} /></button>
              )}
            </div>
            <input ref={logoInputRef} type="file" accept="image/png,image/jpeg" className="hidden"
              onChange={e => { pickLogo(e.target.files?.[0]); e.target.value = ''; }} />
          </div>
          <div className="flex-1 min-w-0 grid grid-cols-1 sm:grid-cols-2 gap-2">
            <Field label="ชื่อบริษัท (ผู้ออกใบเสนอราคา)" className="sm:col-span-2">
              <input className={`${inputCls} font-bold`} value={v.company.name} onChange={e => setCompany({ name: e.target.value })} placeholder="ชื่อบริษัทของคุณ" />
            </Field>
            <Field label="ที่อยู่ (ขึ้นบรรทัดใหม่ได้)" className="sm:col-span-2">
              <textarea className={`${inputCls} resize-y`} rows={2} value={v.company.address || ''} onChange={e => setCompany({ address: e.target.value })} placeholder="เลขที่ อาคาร ถนน แขวง เขต จังหวัด รหัสไปรษณีย์" />
            </Field>
            <Field label="เลขประจำตัวผู้เสียภาษี (และสาขา)" className="sm:col-span-2">
              <input className={`${inputCls} font-mono`} value={v.company.taxId || ''} onChange={e => setCompany({ taxId: e.target.value })} placeholder="0-0000-00000-00-0 (สำนักงานใหญ่)" />
            </Field>
            <Field label="เบอร์โทร"><input className={inputCls} value={v.company.phone || ''} onChange={e => setCompany({ phone: e.target.value })} /></Field>
            <Field label="LINE"><input className={inputCls} value={v.company.line || ''} onChange={e => setCompany({ line: e.target.value })} placeholder="@yourshop" /></Field>
            <Field label="อีเมล"><input className={inputCls} value={v.company.email || ''} onChange={e => setCompany({ email: e.target.value })} /></Field>
            <Field label="เว็บไซต์"><input className={inputCls} value={v.company.website || ''} onChange={e => setCompany({ website: e.target.value })} /></Field>
          </div>
        </div>
        <div className="lg:w-64 shrink-0 space-y-2">
          <div className="text-right">
            <div className="text-[11px] text-slate-500">{v.copyLabel}</div>
            <div className="text-2xl font-black text-sky-600 leading-tight">ใบเสนอราคา</div>
          </div>
          <Field label="เลขที่ใบเสนอราคา (รันอัตโนมัติ)">
            <input className={`${inputCls} font-mono font-bold text-sky-700`} value={v.quoteNo} onChange={e => set({ quoteNo: e.target.value })} data-testid="quote-no" />
          </Field>
          <p className="-mt-1 text-[10px] text-slate-500" data-testid="quote-no-hint">
            {lastIssued ? <>ใบล่าสุดที่ออก: <span className="font-mono">{lastIssued}</span> — สร้างแล้วเลื่อนเป็นเลขถัดไปให้เอง</> : 'สร้างแล้วเลื่อนเป็นเลขถัดไปให้เอง (แก้เองได้)'}
          </p>
          <div className="grid grid-cols-2 gap-2">
            <Field label="วันที่ออก"><input type="date" className={inputCls} value={v.date} onChange={e => set({ date: e.target.value })} /></Field>
            <Field label="ยืนราคาถึง"><input type="date" className={inputCls} value={v.dueDate || ''} onChange={e => set({ dueDate: e.target.value })} /></Field>
          </div>
          <Field label="เงื่อนไขชำระ"><input className={inputCls} value={v.paymentTerms || ''} onChange={e => set({ paymentTerms: e.target.value })} placeholder="เช่น โอนชำระก่อนส่งสินค้า" /></Field>
          <Field label="ข้อความมุมขวาบน"><input className={inputCls} value={v.copyLabel || ''} onChange={e => set({ copyLabel: e.target.value })} /></Field>
        </div>
      </div>

      {/* ลูกค้า | ผู้ขาย */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <Section title="ข้อมูลลูกค้า">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <Field label="ชื่อบริษัท"><input className={inputCls} value={v.customer.company || ''} onChange={e => setCustomer({ company: e.target.value })} placeholder="เช่น บริษัท ลูกค้า จำกัด" /></Field>
            <Field label="เบอร์โทรบริษัท"><input className={inputCls} value={v.customer.companyPhone || ''} onChange={e => setCustomer({ companyPhone: e.target.value })} placeholder="เช่น 02-123-4567" /></Field>
            <Field label="ที่อยู่" className="sm:col-span-2"><textarea className={`${inputCls} resize-y`} rows={2} value={v.customer.address || ''} onChange={e => setCustomer({ address: e.target.value })} /></Field>
            <Field label="เลขประจำตัวผู้เสียภาษี" className="sm:col-span-2"><input className={`${inputCls} font-mono`} value={v.customer.taxId || ''} onChange={e => setCustomer({ taxId: e.target.value })} /></Field>
            <Field label="ชื่อลูกค้า (ผู้ติดต่อ)"><input className={inputCls} value={v.customer.name} onChange={e => setCustomer({ name: e.target.value })} placeholder="เช่น คุณสมศรี" /></Field>
            <Field label="เบอร์โทรผู้ติดต่อ"><input className={inputCls} value={v.customer.phone || ''} onChange={e => setCustomer({ phone: e.target.value })} placeholder="เช่น 081-234-5678" /></Field>
            <Field label="อีเมล" className="sm:col-span-2"><input type="email" className={inputCls} value={v.customer.email || ''} onChange={e => setCustomer({ email: e.target.value })} placeholder="เช่น customer@company.co.th" /></Field>
          </div>
        </Section>
        <Section title="ผู้ขาย / ผู้ทำใบเสนอราคา (ข้อมูลติดต่อ)">
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <Field label="ชื่อผู้ขาย / ผู้ทำใบเสนอราคา"><input className={inputCls} value={v.seller?.name || ''} onChange={e => setSeller({ name: e.target.value })} placeholder="เช่น นายสมชาย ใจดี" /></Field>
            <Field label="เบอร์ติดต่อ"><input className={inputCls} value={v.seller?.phone || ''} onChange={e => setSeller({ phone: e.target.value })} placeholder="เช่น 081-234-5678" /></Field>
            <Field label="อีเมล"><input className={inputCls} value={v.seller?.email || ''} onChange={e => setSeller({ email: e.target.value })} placeholder="เช่น sales@company.co.th" /></Field>
            <Field label="LINE ID"><input className={inputCls} value={v.seller?.line || ''} onChange={e => setSeller({ line: e.target.value })} placeholder="เช่น @sales_qs" /></Field>
            <Field label="เลขที่อ้างอิง" className="sm:col-span-2"><input className={inputCls} value={v.reference || ''} onChange={e => set({ reference: e.target.value })} placeholder={v.quoteNo} /></Field>
          </div>
        </Section>
      </div>

      {/* รายการ */}
      <div className="border border-sky-100 rounded-2xl overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full min-w-[720px] text-left border-collapse text-xs">
            <thead>
              <tr className="bg-sky-600 text-white font-bold">
                <th className="py-2.5 px-2 w-10 text-center">ลำดับ</th>
                <th className="py-2.5 px-2">รายการสินค้า / รายละเอียด</th>
                <th className="py-2.5 px-2 w-16 text-center">จำนวน</th>
                <th className="py-2.5 px-2 w-16 text-center">หน่วย</th>
                <th className="py-2.5 px-2 w-24 text-right">ราคา/หน่วย</th>
                <th className="py-2.5 px-2 w-20 text-right">ส่วนลด</th>
                <th className="py-2.5 px-2 w-28 text-right">ยอดรวม</th>
                <th className="py-2.5 px-1 w-8" />
              </tr>
            </thead>
            <tbody className="divide-y divide-sky-50">
              {v.items.map((it, idx) => (
                <tr key={idx} className="align-top hover:bg-sky-50/40" data-testid="quote-item">
                  <td className="py-2 px-2 text-center text-slate-400 font-mono pt-3.5">{idx + 1}</td>
                  <td className="py-2 px-2 space-y-1">
                    <input className={`${inputCls} font-semibold`} value={it.name} onChange={e => setItem(idx, { name: e.target.value })} placeholder="ชื่อสินค้าหรือบริการ" />
                    <textarea className={`${inputCls} resize-y text-slate-600`} rows={Math.min(5, Math.max(1, (it.details || '').split('\n').length))}
                      value={it.details || ''} onChange={e => setItem(idx, { details: e.target.value })} placeholder="รายละเอียด (ขึ้นบรรทัดใหม่ได้) เช่น วัสดุ, สี, การรับประกัน" />
                  </td>
                  <td className="py-2 px-2"><input type="number" min="0" className={`${inputCls} text-center font-mono`} value={it.qty} onChange={e => setItem(idx, { qty: Number(e.target.value) })} /></td>
                  <td className="py-2 px-2"><input className={`${inputCls} text-center`} value={it.unit || ''} onChange={e => setItem(idx, { unit: e.target.value })} placeholder="ชิ้น" /></td>
                  <td className="py-2 px-2"><input type="number" min="0" step="0.01" className={`${inputCls} text-right font-mono`} value={it.price} onChange={e => setItem(idx, { price: Number(e.target.value) })} /></td>
                  <td className="py-2 px-2"><input type="number" min="0" step="0.01" className={`${inputCls} text-right font-mono`} value={it.discount ?? 0} onChange={e => setItem(idx, { discount: Number(e.target.value) })} /></td>
                  <td className="py-2 px-2 text-right font-mono font-bold text-slate-800 pt-3.5">{fmt(totals.lines[idx]?.lineSatang ?? 0)}</td>
                  <td className="py-2 px-1 pt-3">
                    {v.items.length > 1 && (
                      <button type="button" onClick={() => set({ items: v.items.filter((_, i) => i !== idx) })} title="ลบรายการนี้"
                        className="p-1 text-slate-400 hover:text-rose-500 rounded cursor-pointer"><Trash2 size={14} /></button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div className="p-2.5 bg-sky-50/50 border-t border-sky-100">
          <button type="button" data-testid="quote-add-item"
            onClick={() => set({ items: [...v.items, emptyItem()] })}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-sky-50 text-sky-700 border border-sky-300 rounded-xl text-xs font-bold cursor-pointer">
            <Plus size={14} /> เพิ่มรายการสินค้า / บริการ
          </button>
        </div>
      </div>

      {/* ชำระเงิน | สรุปยอด */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <Section title="ช่องทางการชำระเงิน">
          {/* พร้อมเพย์ → QR ชำระเงิน (ใส่ยอดสุทธิให้อัตโนมัติ) แสดงตัวอย่างทันที */}
          <div className="flex gap-3 p-3 mb-3 rounded-xl bg-sky-50/70 border border-sky-200" data-testid="promptpay-box">
            <div className="flex-1 min-w-0 space-y-1.5">
              <Field label="พร้อมเพย์ (เบอร์มือถือ 10 หลัก / เลขผู้เสียภาษี 13 หลัก)">
                <input className={`${inputCls} font-mono`} value={v.payment?.promptPayId || ''} onChange={e => setPayment({ promptPayId: e.target.value })}
                  placeholder="เช่น 0812345678" data-testid="promptpay-input" />
              </Field>
              {!promptPayDigits ? (
                <p className="text-[11px] text-slate-500 leading-relaxed">ใส่เลขพร้อมเพย์เพื่อสร้าง QR Code ชำระเงินในใบเสนอราคา (เว้นว่าง = ไม่มี QR)</p>
              ) : qrUrl ? (
                <p className="text-[11px] text-sky-800 leading-relaxed" data-testid="promptpay-ok">✓ QR พร้อมเพย์ ยอด <b className="font-mono">{fmt(totals.netSatang)}</b> บาท — จะแสดงในช่องทางการชำระเงินของเอกสาร</p>
              ) : (
                <p className="text-[11px] text-rose-600 leading-relaxed" data-testid="promptpay-invalid">✕ รูปแบบไม่ถูกต้อง — ต้องเป็นเบอร์มือถือ 10 หลัก (ขึ้นต้นด้วย 0) หรือเลขประจำตัวผู้เสียภาษี/บัตรประชาชน 13 หลัก</p>
              )}
            </div>
            <div className="shrink-0 w-24 h-24 rounded-lg bg-white border border-sky-200 flex items-center justify-center overflow-hidden">
              {qrUrl
                ? <img src={qrUrl} alt="QR พร้อมเพย์" className="w-full h-full" data-testid="promptpay-qr" />
                : <span className="text-[10px] text-slate-400 text-center px-1">ตัวอย่าง QR</span>}
            </div>
          </div>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
            <Field label="ธนาคาร">
              <select className={`${inputCls} cursor-pointer`} value={v.payment?.bank || ''} onChange={e => setPayment({ bank: e.target.value })} data-testid="bank-select">
                <option value="">— เลือกธนาคาร —</option>
                {/* ค่าที่เคยกรอกเองแต่ไม่มีในรายการ ยังเลือกค้างไว้ได้ */}
                {v.payment?.bank && !THAI_BANKS.includes(v.payment.bank) && <option value={v.payment.bank}>{v.payment.bank}</option>}
                {THAI_BANKS.map(b => <option key={b} value={b}>{b}</option>)}
              </select>
            </Field>
            <Field label="เลขบัญชี"><input className={`${inputCls} font-mono`} value={v.payment?.accountNo || ''} onChange={e => setPayment({ accountNo: e.target.value })} /></Field>
            <Field label="ชื่อบัญชี" className="sm:col-span-2"><input className={inputCls} value={v.payment?.accountName || ''} onChange={e => setPayment({ accountName: e.target.value })} /></Field>
          </div>
        </Section>
        <Section title="สรุปยอด">
          <div className="space-y-1.5 text-xs" data-testid="quote-totals">
            <div className="flex justify-between text-slate-600"><span>ยอดรวม</span><span className="font-mono font-bold">{fmt(totals.subtotalSatang)}</span></div>
            <div className="flex justify-between items-center text-slate-600">
              <span className="flex items-center gap-1">ภาษีมูลค่าเพิ่ม
                <input type="number" min="0" max="100" step="0.01" value={v.vatRate ?? 7} onChange={e => set({ vatRate: Number(e.target.value) })}
                  className="w-14 px-1.5 py-0.5 border border-slate-300 rounded-md text-right font-mono" />%</span>
              <span className="font-mono font-bold">{fmt(totals.vatSatang)}</span>
            </div>
            <div className="flex justify-between text-slate-600"><span>จำนวนเงินรวมทั้งสิ้น</span><span className="font-mono font-bold">{fmt(totals.grandTotalSatang)}</span></div>
            <div className="flex justify-between items-center px-2.5 py-2 rounded-lg bg-sky-50 text-sky-900 font-extrabold">
              <span>ยอดรวมสุทธิ</span><span className="font-mono text-base">{fmt(totals.netSatang)} บาท</span>
            </div>
          </div>
        </Section>
      </div>

      {/* หมายเหตุ | ผู้อนุมัติ */}
      <div className="grid grid-cols-1 lg:grid-cols-3 gap-4">
        <Field label="หมายเหตุ" className="lg:col-span-2">
          <textarea className={`${inputCls} resize-y`} rows={2} value={v.notes || ''} onChange={e => set({ notes: e.target.value })} />
        </Field>
        <Field label="ชื่อผู้อนุมัติ (ลงนามท้ายเอกสาร)">
          <input className={inputCls} value={v.approverName || ''} onChange={e => set({ approverName: e.target.value })} />
        </Field>
      </div>

      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
        <button type="button" onClick={openPreview} disabled={building || downloading} data-testid="quote-preview"
          className="w-full font-bold text-sm py-3.5 px-6 rounded-2xl bg-white hover:bg-sky-50 disabled:opacity-60 text-sky-700 border-2 border-sky-500 shadow-sm flex items-center justify-center gap-2 cursor-pointer transition-colors">
          {building
            ? <><RefreshCw size={17} className="animate-spin" /><span>กำลังสร้างตัวอย่าง...</span></>
            : <><Eye size={17} /><span>ดูตัวอย่างใบเสนอราคา</span></>}
        </button>
        <button type="button" onClick={downloadDirect} disabled={building || downloading} data-testid="quote-download"
          className="w-full font-bold text-sm py-3.5 px-6 rounded-2xl bg-gradient-to-r from-sky-500 to-blue-600 hover:from-sky-600 hover:to-blue-700 disabled:opacity-60 text-white shadow-md flex items-center justify-center gap-2 cursor-pointer transition-all">
          {downloading
            ? <><RefreshCw size={17} className="animate-spin" /><span>กำลังสร้าง PDF...</span></>
            : <><Download size={17} /><span>ดาวน์โหลดใบเสนอราคา (PDF)</span></>}
        </button>
      </div>
      {buildError && <p className="text-xs text-rose-600" data-testid="quote-preview-error">สร้างไฟล์ไม่สำเร็จ: {buildError}</p>}

      {/* หน้าต่างตัวอย่าง: ดูเอกสารจริงก่อน แล้วค่อยดาวน์โหลด */}
      {preview && (
        <PdfPreviewModal bytes={preview.bytes} title="ตัวอย่างใบเสนอราคา" fileName={`${preview.quoteNo}.pdf`}
          onDownload={downloadFromPreview} onClose={closePreview} />
      )}
    </div>
  );
}
