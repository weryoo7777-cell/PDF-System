/**
 * แบบฟอร์มกรอก "ใบเสร็จรับเงิน / ใบสำคัญรับเงิน" — ค่าที่กรอกพิมพ์ลงแบบฟอร์ม PDF, ช่องที่ว่างยังเป็นเส้นจุดให้เขียนเอง
 * เลขที่เอกสารรันอัตโนมัติแยกตามประเภท (RC… / RV…) นับว่าออกแล้วเมื่อดาวน์โหลด
 */
import type React from 'react';
import { Plus, Trash2, AlertTriangle } from 'lucide-react';
import { computeReceiptTotals, RECEIPT_MAX_ITEMS, type ReceiptData, type ReceiptItem, type ReceiptKind } from '../services/templates/receiptPdf';
import { thaiBahtText } from '../services/thaiBahtText';
import { THAI_BANKS, nextQuoteNo } from './QuotationForm';

// ---------------- เลขที่เอกสารอัตโนมัติ (แยกตามประเภท) ----------------
const FIRST_NO: Record<ReceiptKind, string> = { receipt: 'RC00001', voucher: 'RV00001' };
const lastKey = (kind: ReceiptKind) => `qs.receipt.lastNo.${kind}`;

/** เลขถัดไปของประเภทนี้ (ต่อจากเลขที่ออกล่าสุดในเบราว์เซอร์) */
export function nextReceiptNo(kind: ReceiptKind): string {
  try { const last = localStorage.getItem(lastKey(kind)); if (last) return nextQuoteNo(last); } catch { /* ใช้เลขแรก */ }
  return FIRST_NO[kind];
}
/** บันทึกว่าออกเลขนี้แล้ว — คืนเลขถัดไป */
export function markReceiptNoIssued(kind: ReceiptKind, no: string): string {
  try { if (no.trim()) localStorage.setItem(lastKey(kind), no.trim()); } catch { /* ไม่จำก็ได้ */ }
  return nextQuoteNo(no);
}

const emptyItem = (): ReceiptItem => ({ desc: '', qty: 1, unit: '', price: 0, discount: 0 });

export function createDefaultReceipt(kind: ReceiptKind = 'receipt'): ReceiptData {
  return {
    docNo: nextReceiptNo(kind),
    date: new Date().toISOString().slice(0, 10),
    customer: { code: '', name: '', address: '', phone: '', fax: '', deliveryTo: '' },
    info: { poNo: '', terms: '', dueDate: '', customerLevel: '', salesRep: '' },
    items: [emptyItem()],
    deposit: 0,
    vatRate: 7,
    payment: { method: '', bank: '', branch: '', chequeNo: '', chequeDate: '', amount: '' },
  };
}

interface ReceiptFormProps {
  kind: ReceiptKind;
  onKindChange: (k: ReceiptKind) => void;
  copy: 'original' | 'copy';
  onCopyChange: (c: 'original' | 'copy') => void;
  value: ReceiptData;
  onChange: (v: ReceiptData) => void;
}

const inputCls = 'w-full box-border px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:border-sky-500 focus:ring-2 focus:ring-sky-100 outline-none';
const fmt = (satang: number) => (satang / 100).toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

function Field({ label, children, className = '' }: { label: string; children: React.ReactNode; className?: string }) {
  return (
    <label className={`block ${className}`}>
      <span className="block text-[11px] font-bold text-slate-600 mb-1">{label}</span>
      {children}
    </label>
  );
}

function Toggle<T extends string>({ value, options, onChange, testId }: { value: T; options: readonly (readonly [T, string])[]; onChange: (v: T) => void; testId: string }) {
  return (
    <div className="flex gap-1.5">
      {options.map(([v, label]) => (
        <button key={v} type="button" onClick={() => onChange(v)} data-testid={`${testId}-${v}`}
          className={`px-3 py-1.5 rounded-xl border text-xs font-bold cursor-pointer ${value === v ? 'bg-sky-600 border-sky-600 text-white' : 'bg-white border-slate-300 text-slate-700 hover:bg-slate-50'}`}>
          {label}
        </button>
      ))}
    </div>
  );
}

export default function ReceiptForm({ kind, onKindChange, copy, onCopyChange, value: v, onChange }: ReceiptFormProps) {
  const set = (patch: Partial<ReceiptData>) => onChange({ ...v, ...patch });
  const setCustomer = (patch: Partial<NonNullable<ReceiptData['customer']>>) => set({ customer: { ...v.customer, ...patch } });
  const setInfo = (patch: Partial<NonNullable<ReceiptData['info']>>) => set({ info: { ...v.info, ...patch } });
  const setPay = (patch: Partial<NonNullable<ReceiptData['payment']>>) => set({ payment: { ...v.payment, ...patch } });
  const items = v.items ?? [];
  const setItem = (i: number, patch: Partial<ReceiptItem>) => set({ items: items.map((it, k) => (k === i ? { ...it, ...patch } : it)) });
  const t = computeReceiptTotals(items, v.deposit, v.vatRate);
  const hasItems = items.some(it => it.desc.trim() || Number(it.price));
  const pm = v.payment ?? {};

  return (
    <div className="border border-sky-200 rounded-2xl p-4 space-y-4 bg-white" data-testid="receipt-form">
      {/* ประเภท / ฉบับ / เลขที่ / วันที่ */}
      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
        <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className="w-20 font-bold text-slate-700">ประเภทเอกสาร</span>
            <Toggle value={kind} onChange={onKindChange} testId="receipt-kind" options={[['receipt', 'ใบเสร็จรับเงิน'], ['voucher', 'ใบสำคัญรับเงิน']] as const} />
          </div>
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <span className="w-20 font-bold text-slate-700">ฉบับ</span>
            <Toggle value={copy} onChange={onCopyChange} testId="receipt-copy" options={[['original', 'ต้นฉบับ'], ['copy', 'สำเนา']] as const} />
          </div>
        </div>
        <div className="grid grid-cols-2 gap-2">
          <Field label="เลขที่ (รันอัตโนมัติ)"><input className={`${inputCls} font-mono font-bold text-sky-700`} value={v.docNo ?? ''} onChange={e => set({ docNo: e.target.value })} data-testid="receipt-no" /></Field>
          <Field label="วันที่"><input type="date" className={inputCls} value={v.date ?? ''} onChange={e => set({ date: e.target.value })} /></Field>
        </div>
      </div>

      {/* ลูกค้า */}
      <div className="grid grid-cols-2 md:grid-cols-4 gap-2">
        <Field label="รหัสลูกค้า"><input className={inputCls} value={v.customer?.code ?? ''} onChange={e => setCustomer({ code: e.target.value })} /></Field>
        <Field label="ชื่อลูกค้า" className="col-span-1 md:col-span-3"><input className={inputCls} value={v.customer?.name ?? ''} onChange={e => setCustomer({ name: e.target.value })} data-testid="receipt-customer-name" /></Field>
        <Field label="ที่อยู่ (ไม่เกิน 2 บรรทัด)" className="col-span-2 md:col-span-4">
          <textarea className={`${inputCls} resize-y`} rows={2} value={v.customer?.address ?? ''} onChange={e => setCustomer({ address: e.target.value })} />
        </Field>
        <Field label="โทรศัพท์"><input className={inputCls} value={v.customer?.phone ?? ''} onChange={e => setCustomer({ phone: e.target.value })} /></Field>
        <Field label="แฟกซ์"><input className={inputCls} value={v.customer?.fax ?? ''} onChange={e => setCustomer({ fax: e.target.value })} /></Field>
        <Field label="สถานที่ส่งของ" className="col-span-2"><input className={inputCls} value={v.customer?.deliveryTo ?? ''} onChange={e => setCustomer({ deliveryTo: e.target.value })} /></Field>
      </div>

      {/* ข้อมูลการขาย */}
      <div className="grid grid-cols-2 md:grid-cols-5 gap-2">
        <Field label="เลขที่ใบสั่งซื้อ"><input className={inputCls} value={v.info?.poNo ?? ''} onChange={e => setInfo({ poNo: e.target.value })} /></Field>
        <Field label="เงื่อนไขการชำระเงิน"><input className={inputCls} value={v.info?.terms ?? ''} onChange={e => setInfo({ terms: e.target.value })} /></Field>
        <Field label="วันครบกำหนด"><input type="date" className={inputCls} value={v.info?.dueDate ?? ''} onChange={e => setInfo({ dueDate: e.target.value })} /></Field>
        <Field label="ระดับลูกค้า"><input className={inputCls} value={v.info?.customerLevel ?? ''} onChange={e => setInfo({ customerLevel: e.target.value })} /></Field>
        <Field label="พนักงานขาย"><input className={inputCls} value={v.info?.salesRep ?? ''} onChange={e => setInfo({ salesRep: e.target.value })} /></Field>
      </div>

      {/* รายการ */}
      <div className="border border-sky-100 rounded-xl overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full min-w-[640px] text-xs">
            <thead>
              <tr className="bg-sky-600 text-white font-bold">
                <th className="py-2 px-2 w-10 text-center">ลำดับ</th>
                <th className="py-2 px-2 text-left">รายละเอียด</th>
                <th className="py-2 px-2 w-16">จำนวน</th>
                <th className="py-2 px-2 w-16">หน่วย</th>
                <th className="py-2 px-2 w-24 text-right">ราคา/หน่วย</th>
                <th className="py-2 px-2 w-20 text-right">ส่วนลด</th>
                <th className="py-2 px-2 w-24 text-right">จำนวนเงิน</th>
                <th className="w-8" />
              </tr>
            </thead>
            <tbody className="divide-y divide-sky-50">
              {items.map((it, i) => (
                <tr key={i} data-testid="receipt-item">
                  <td className="py-1.5 px-2 text-center text-slate-400 font-mono">{i + 1}</td>
                  <td className="py-1.5 px-2"><input className={inputCls} value={it.desc} onChange={e => setItem(i, { desc: e.target.value })} placeholder="สินค้า / บริการ" /></td>
                  <td className="py-1.5 px-2"><input type="number" min="0" className={`${inputCls} text-center font-mono`} value={it.qty} onChange={e => setItem(i, { qty: Number(e.target.value) })} /></td>
                  <td className="py-1.5 px-2"><input className={`${inputCls} text-center`} value={it.unit ?? ''} onChange={e => setItem(i, { unit: e.target.value })} /></td>
                  <td className="py-1.5 px-2"><input type="number" min="0" step="0.01" className={`${inputCls} text-right font-mono`} value={it.price} onChange={e => setItem(i, { price: Number(e.target.value) })} /></td>
                  <td className="py-1.5 px-2"><input type="number" min="0" step="0.01" className={`${inputCls} text-right font-mono`} value={it.discount ?? 0} onChange={e => setItem(i, { discount: Number(e.target.value) })} /></td>
                  <td className="py-1.5 px-2 text-right font-mono font-bold text-slate-800">{fmt(t.lines[i] ?? 0)}</td>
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
        </div>
        <div className="p-2 bg-sky-50/50 border-t border-sky-100 flex flex-wrap items-center gap-3">
          <button type="button" onClick={() => set({ items: [...items, emptyItem()] })} data-testid="receipt-add-item"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-sky-50 text-sky-700 border border-sky-300 rounded-xl text-xs font-bold cursor-pointer">
            <Plus size={14} /> เพิ่มรายการ
          </button>
          {items.length > RECEIPT_MAX_ITEMS && (
            <span className="flex items-center gap-1 text-[11px] text-amber-700" data-testid="receipt-too-many">
              <AlertTriangle size={13} /> แบบฟอร์มมีที่ {RECEIPT_MAX_ITEMS} แถว — รายการที่ {RECEIPT_MAX_ITEMS + 1} ขึ้นไปจะไม่แสดงใน PDF (ยอดรวมยังนับครบ)
            </span>
          )}
        </div>
      </div>

      {/* ยอดรวม | การชำระเงิน */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="space-y-1.5 text-xs border border-sky-100 rounded-xl p-3" data-testid="receipt-totals">
          <div className="flex justify-between text-slate-600"><span>หัก ส่วนลด</span><span className="font-mono">{fmt(t.discountSatang)}</span></div>
          <div className="flex justify-between text-slate-600"><span>รวมเงินสุทธิ</span><span className="font-mono">{fmt(t.totalSatang)}</span></div>
          <div className="flex justify-between items-center text-slate-600">
            <span>หัก เงินมัดจำ</span>
            <input type="number" min="0" step="0.01" value={v.deposit ?? 0} onChange={e => set({ deposit: Number(e.target.value) })}
              className="w-28 px-2 py-0.5 border border-slate-300 rounded-md text-right font-mono" />
          </div>
          <div className="flex justify-between items-center text-slate-600">
            <span className="flex items-center gap-1">ภาษีมูลค่าเพิ่ม
              <input type="number" min="0" max="100" step="0.01" value={v.vatRate ?? 0} onChange={e => set({ vatRate: Number(e.target.value) })}
                className="w-14 px-1.5 py-0.5 border border-slate-300 rounded-md text-right font-mono" />% <span className="text-[10px] text-slate-400">(0 = ไม่คิด)</span></span>
            <span className="font-mono">{fmt(t.vatSatang)}</span>
          </div>
          <div className="flex justify-between items-center px-2.5 py-2 rounded-lg bg-sky-50 text-sky-900 font-extrabold">
            <span>รวมทั้งสิ้น</span><span className="font-mono text-base">{fmt(t.netSatang)} บาท</span>
          </div>
          {hasItems && <div className="text-[11px] text-sky-800 text-right" data-testid="receipt-baht-text">({thaiBahtText(t.netSatang)})</div>}
        </div>

        <div className="space-y-2 text-xs border border-sky-100 rounded-xl p-3">
          <div className="flex flex-wrap items-center gap-2">
            <span className="font-bold text-slate-700">ได้รับชำระโดย</span>
            <Toggle value={(pm.method || '') as '' | 'cash' | 'transfer' | 'cheque'} onChange={m => setPay({ method: m })} testId="receipt-pay"
              options={[['cash', 'เงินสด'], ['transfer', 'โอนเงิน'], ['cheque', 'เช็ค'], ['', 'ไม่ระบุ']] as const} />
          </div>
          {pm.method === 'cheque' && (
            <div className="grid grid-cols-2 gap-2">
              <Field label="ธนาคาร" className="col-span-2">
                <select className={`${inputCls} cursor-pointer`} value={pm.bank ?? ''} onChange={e => setPay({ bank: e.target.value })}>
                  <option value="">— เลือกธนาคาร —</option>
                  {THAI_BANKS.map(b => <option key={b} value={b}>{b}</option>)}
                </select>
              </Field>
              <Field label="สาขา"><input className={inputCls} value={pm.branch ?? ''} onChange={e => setPay({ branch: e.target.value })} /></Field>
              <Field label="เลขที่เช็ค"><input className={`${inputCls} font-mono`} value={pm.chequeNo ?? ''} onChange={e => setPay({ chequeNo: e.target.value })} /></Field>
              <Field label="ลงวันที่"><input type="date" className={inputCls} value={pm.chequeDate ?? ''} onChange={e => setPay({ chequeDate: e.target.value })} /></Field>
            </div>
          )}
          <Field label="จำนวนเงินที่รับ (บาท)">
            <input className={`${inputCls} font-mono text-right`} value={pm.amount ?? ''} onChange={e => setPay({ amount: e.target.value })}
              placeholder={hasItems ? `เว้นว่าง = ${fmt(t.netSatang)} (ยอดรวมทั้งสิ้น)` : ''} />
          </Field>
        </div>
      </div>
    </div>
  );
}
