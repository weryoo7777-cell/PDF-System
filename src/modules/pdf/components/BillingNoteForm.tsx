/**
 * แบบฟอร์มกรอก "ใบแจ้งหนี้ (Payment statement)" — ค่าที่กรอกพิมพ์ลง PDF, ช่อง/แถวที่ว่างเหลือไว้ให้เขียนเอง
 * เลขที่รันอัตโนมัติ (INV00001…) นับว่าออกแล้วเมื่อดาวน์โหลด, หัวเอกสาร (ชื่อ/ที่อยู่ ไทย-อังกฤษ, เลขผู้เสียภาษี, โทร) แก้ได้และจำไว้ในเบราว์เซอร์
 */
import type React from 'react';
import { Plus, Trash2, AlertTriangle } from 'lucide-react';
import {
  BILLING_MAX_ITEMS, DEFAULT_BILLING_HEADER, billingTotalSatang,
  type BillingHeader, type BillingItem, type BillingNoteData,
} from '../services/templates/billingNotePdf';
import { thaiBahtText } from '../services/thaiBahtText';
import { DEFAULT_COMPANY, nextQuoteNo } from './QuotationForm';

// ---------------- เลขที่เอกสารอัตโนมัติ ----------------
const FIRST_NO = 'INV00001';
const LAST_KEY = 'qs.billing.lastNo';
const HEADER_KEY = 'qs.billing.header';

export function nextBillingNo(): string {
  try { const last = localStorage.getItem(LAST_KEY); if (last) return nextQuoteNo(last); } catch { /* ใช้เลขแรก */ }
  return FIRST_NO;
}
/** บันทึกว่าออกเลขนี้แล้ว — คืนเลขถัดไป */
export function markBillingNoIssued(no: string): string {
  try { if (no.trim()) localStorage.setItem(LAST_KEY, no.trim()); } catch { /* ไม่จำก็ได้ */ }
  return nextQuoteNo(no);
}

/** ค่าเริ่มต้นหัวเอกสาร: ชื่อ/ที่อยู่ไทย/เลขผู้เสียภาษี จากข้อมูลบริษัทชุดเดียวกับใบเสนอราคา + ภาษาอังกฤษ/เบอร์โทร */
export function defaultBillingHeader(): Required<BillingHeader> {
  return { name: DEFAULT_COMPANY.name, address: DEFAULT_COMPANY.address ?? '', taxId: DEFAULT_COMPANY.taxId ?? '', ...DEFAULT_BILLING_HEADER };
}

export function loadBillingHeader(): Required<BillingHeader> {
  const def = defaultBillingHeader();
  try {
    const raw = localStorage.getItem(HEADER_KEY);
    if (raw) {
      const saved = JSON.parse(raw) as BillingHeader;
      // ช่องที่บันทึกไว้ว่าง → ใช้ค่าเริ่มต้น
      const out = { ...def };
      for (const key of Object.keys(def) as (keyof BillingHeader)[]) if (saved[key]?.trim()) out[key] = saved[key]!;
      return out;
    }
  } catch { /* ใช้ค่าเริ่มต้น */ }
  return def;
}
export function saveBillingHeader(h: BillingHeader) {
  try { localStorage.setItem(HEADER_KEY, JSON.stringify(h)); } catch { /* ไม่จำก็ได้ */ }
}

const emptyItem = (): BillingItem => ({ desc: '', amount: 0 });

export function createDefaultBillingNote(): BillingNoteData {
  return {
    docNo: nextBillingNo(),
    date: new Date().toISOString().slice(0, 10),
    dueDate: '',
    customer: { name: '', address: '', taxId: '' },
    items: [emptyItem()],
    note: '',
  };
}

interface BillingNoteFormProps {
  value: BillingNoteData;
  onChange: (v: BillingNoteData) => void;
  header: Required<BillingHeader>;
  onHeaderChange: (h: Required<BillingHeader>) => void;
}

const inputCls = 'w-full box-border px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:border-sky-500 focus:ring-2 focus:ring-sky-100 outline-none';
const fmt = (satang: number) => (satang / 100).toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

function Field({ label, children, className = '' }: { label: string; children: React.ReactNode; className?: string }) {
  return (
    <label className={`block min-w-0 ${className}`}>
      <span className="block text-[11px] font-bold text-slate-600 mb-1">{label}</span>
      {children}
    </label>
  );
}

export default function BillingNoteForm({ value: v, onChange, header, onHeaderChange }: BillingNoteFormProps) {
  const set = (patch: Partial<BillingNoteData>) => onChange({ ...v, ...patch });
  const setCustomer = (patch: Partial<NonNullable<BillingNoteData['customer']>>) => set({ customer: { ...v.customer, ...patch } });
  const items = v.items ?? [];
  const setItem = (i: number, patch: Partial<BillingItem>) => set({ items: items.map((it, k) => (k === i ? { ...it, ...patch } : it)) });
  const total = billingTotalSatang(items);
  const setHeader = (patch: Partial<BillingHeader>) => {
    const next = { ...header, ...patch };
    onHeaderChange(next);
    saveBillingHeader(next);
  };

  return (
    <div className="border border-sky-200 rounded-2xl p-4 space-y-4 bg-white" data-testid="billing-form">
      {/* หัวเอกสาร (ข้อมูลบริษัท ไทย/อังกฤษ) */}
      <details className="text-xs" data-testid="billing-header">
        <summary className="cursor-pointer font-bold text-slate-600 select-none">หัวเอกสาร (ข้อมูลบริษัท ไทย / อังกฤษ, เบอร์โทร)</summary>
        <div className="grid grid-cols-1 md:grid-cols-4 gap-2 mt-2">
          <Field label="ชื่อบริษัท (ไทย)"><input className={inputCls} value={header.name} onChange={e => setHeader({ name: e.target.value })} data-testid="billing-co-name" /></Field>
          <Field label="ที่อยู่ (ไทย)" className="md:col-span-2"><input className={inputCls} value={header.address} onChange={e => setHeader({ address: e.target.value })} /></Field>
          <Field label="เลขประจำตัวผู้เสียภาษี"><input className={`${inputCls} font-mono`} value={header.taxId} onChange={e => setHeader({ taxId: e.target.value })} /></Field>
          <Field label="ชื่อบริษัท (อังกฤษ)"><input className={inputCls} value={header.nameEn} onChange={e => setHeader({ nameEn: e.target.value })} /></Field>
          <Field label="ที่อยู่ (อังกฤษ)" className="md:col-span-2"><input className={inputCls} value={header.addressEn} onChange={e => setHeader({ addressEn: e.target.value })} /></Field>
          <Field label="เบอร์โทร"><input className={inputCls} value={header.phone} onChange={e => setHeader({ phone: e.target.value })} /></Field>
        </div>
        <button type="button" onClick={() => { const d = defaultBillingHeader(); onHeaderChange(d); saveBillingHeader(d); }}
          className="mt-2 text-[11px] text-sky-700 hover:underline cursor-pointer">คืนค่าเริ่มต้นของบริษัท</button>
      </details>

      {/* เลขที่ / วันที่ */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
        <Field label="เลขที่ (รันอัตโนมัติ)"><input className={`${inputCls} font-mono font-bold text-sky-700`} value={v.docNo ?? ''} onChange={e => set({ docNo: e.target.value })} data-testid="billing-no" /></Field>
        <Field label="วันที่"><input type="date" className={inputCls} value={v.date ?? ''} onChange={e => set({ date: e.target.value })} /></Field>
        <Field label="ครบกำหนดชำระ (ไม่บังคับ)"><input type="date" className={inputCls} value={v.dueDate ?? ''} onChange={e => set({ dueDate: e.target.value })} /></Field>
      </div>

      {/* ลูกค้า */}
      <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
        <Field label="ลูกค้า" className="md:col-span-2"><input className={inputCls} value={v.customer?.name ?? ''} onChange={e => setCustomer({ name: e.target.value })} data-testid="billing-customer" /></Field>
        <Field label="เลขประจำตัวผู้เสียภาษี (ไม่บังคับ)"><input className={`${inputCls} font-mono`} value={v.customer?.taxId ?? ''} onChange={e => setCustomer({ taxId: e.target.value })} /></Field>
        <Field label="ที่อยู่ (ไม่บังคับ, ไม่เกิน 2 บรรทัด)" className="md:col-span-3">
          <textarea className={`${inputCls} resize-y`} rows={2} value={v.customer?.address ?? ''} onChange={e => setCustomer({ address: e.target.value })} />
        </Field>
      </div>

      {/* รายการ */}
      <div className="border border-sky-100 rounded-xl overflow-hidden">
        <table className="w-full text-xs">
          <thead>
            <tr className="bg-sky-600 text-white font-bold">
              <th className="py-2 px-2 w-12 text-center">NO.</th>
              <th className="py-2 px-2 text-left">รายการ (list)</th>
              <th className="py-2 px-2 w-36 text-right">จำนวนเงิน (amount)</th>
              <th className="w-8" />
            </tr>
          </thead>
          <tbody className="divide-y divide-sky-50">
            {items.map((it, i) => (
              <tr key={i} data-testid="billing-item">
                <td className="py-1.5 px-2 text-center text-slate-400 font-mono">{i + 1}</td>
                <td className="py-1.5 px-2"><input className={inputCls} value={it.desc} onChange={e => setItem(i, { desc: e.target.value })} placeholder="เช่น ภ.ง.ด.53 (8/69)" /></td>
                <td className="py-1.5 px-2"><input type="number" min="0" step="0.01" className={`${inputCls} text-right font-mono`} value={it.amount} onChange={e => setItem(i, { amount: Number(e.target.value) })} /></td>
                <td className="py-1.5 px-1">
                  {items.length > 1 && (
                    <button type="button" onClick={() => set({ items: items.filter((_, k) => k !== i) })} title="ลบรายการ"
                      className="p-1 text-slate-400 hover:text-rose-500 cursor-pointer"><Trash2 size={13} /></button>
                  )}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        <div className="p-2 bg-sky-50/50 border-t border-sky-100 flex flex-wrap items-center gap-3">
          <button type="button" onClick={() => set({ items: [...items, emptyItem()] })} data-testid="billing-add-item"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-sky-50 text-sky-700 border border-sky-300 rounded-xl text-xs font-bold cursor-pointer">
            <Plus size={14} /> เพิ่มรายการ
          </button>
          {items.length > BILLING_MAX_ITEMS && (
            <span className="flex items-center gap-1 text-[11px] text-amber-700">
              <AlertTriangle size={13} /> แบบฟอร์มมีที่ {BILLING_MAX_ITEMS} แถว — รายการที่ {BILLING_MAX_ITEMS + 1} ขึ้นไปจะไม่แสดงใน PDF (ยอดรวมยังนับครบ)
            </span>
          )}
          <div className="ml-auto flex items-center gap-3 px-3 py-1.5 rounded-lg bg-sky-50 text-sky-900 font-extrabold" data-testid="billing-total">
            <span>รวมทั้งสิ้น TOTAL</span><span className="font-mono text-sm">{fmt(total)} บาท</span>
          </div>
        </div>
        {total > 0 && <div className="px-3 pb-2 text-[11px] text-sky-800 text-right">({thaiBahtText(total)})</div>}
      </div>

      <Field label="หมายเหตุ (ไม่บังคับ)">
        <input className={inputCls} value={v.note ?? ''} onChange={e => set({ note: e.target.value })} placeholder="เช่น กรุณาชำระภายในวันที่ ..." />
      </Field>
    </div>
  );
}
