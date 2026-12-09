/**
 * แก้ไขแม่แบบเอกสารทางการ (สเปกของ generateFormalDocPdf) — ไล่ตามลำดับบล็อกในเอกสาร:
 * กรอกช่อง (เขียนที่/วันที่/เลขที่/ช่องในบรรทัด/ตาราง/ชื่อผู้ลงนาม), ติ๊กช่องเลือก, แก้ข้อความย่อหน้า,
 * แก้/เพิ่ม/ลบ/สลับข้อสัญญาและรายการย่อย — ค่าที่กรอกพิมพ์สีน้ำเงินเข้มทับเส้นจุด, ช่องที่ว่างยังเป็นเส้นจุดให้เขียนเอง
 * จำไว้ในเบราว์เซอร์แยกตามแม่แบบ (ถ้าแม่แบบตั้งต้นเปลี่ยน ค่าที่จำไว้จะถูกล้างอัตโนมัติ)
 */
import type React from 'react';
import { ArrowDown, ArrowUp, Plus, RotateCcw, Trash2 } from 'lucide-react';
import type { Block, FormalDocSpec } from '../services/templates/formalDocPdf';
import { BLANK_RE, type Seg } from '../services/templates/formKit';
import { FORMAL_SPECS } from '../services/templates/formalSpecs';

/** แม่แบบทางการที่แก้ไข/กรอกได้ในหน้าแม่แบบเอกสาร */
export const EDITABLE_FORMAL_TEMPLATES = new Set([
  'service_agreement', 'mou_agreement', 'pdpa_consent', 'temp_receipt',
  'payment_voucher', 'settlement_contract', 'leave_request', 'loan_agreement',
]);

/** แม่แบบที่แก้ไขได้เฉพาะ "ข้อสัญญา" (แก้ถ้อยคำ/เพิ่ม/ลบ/สลับ) — ส่วนอื่นคงตามแบบฟอร์มมาตรฐาน มีเส้นจุดให้เขียนเอง */
export const CLAUSES_ONLY_TEMPLATES = new Set([
  'service_agreement', 'mou_agreement', 'pdpa_consent', 'settlement_contract', 'loan_agreement',
]);

/** บล็อกที่นับเป็น "ข้อสัญญา" (ข้อเลขเรียง / รายการย่อยของหนังสือยินยอม) */
const isClauseBlock = (b: Block) => b.type === 'clauses' || b.type === 'list';

/**
 * สเปกที่ใช้สร้าง PDF ของแม่แบบแบบ "แก้ได้เฉพาะข้อสัญญา": แม่แบบตั้งต้นทุกส่วน + ถ้อยคำข้อสัญญาที่ผู้ใช้แก้
 * (ไม่ใช้ค่ากรอกใด ๆ — ช่องจุดยังเป็นเส้นจุดให้เขียนเอง)
 */
export function clausesOnlySpec(base: FormalDocSpec, edited: FormalDocSpec | null): FormalDocSpec {
  const out = cloneSpec(base);
  out.blocks = out.blocks.map((b, i) => {
    const e = edited?.blocks[i];
    if (isClauseBlock(b) && e && e.type === b.type && Array.isArray(e.items)) return { ...b, items: [...e.items] } as Block;
    return b;
  });
  return out;
}

// ---------------- จำค่าในเบราว์เซอร์ ----------------
const storeKey = (id: string) => `qs.template.${id}.spec`;
/** ลายนิ้วมือของแม่แบบตั้งต้น — ใช้ตรวจว่าค่าที่จำไว้สร้างจากแม่แบบรุ่นเดียวกัน */
function baseHash(spec: FormalDocSpec): string {
  const s = JSON.stringify(spec);
  let h = 5381;
  for (let i = 0; i < s.length; i++) h = ((h << 5) + h + s.charCodeAt(i)) | 0;
  return `${s.length}.${h >>> 0}`;
}
export const cloneSpec = (spec: FormalDocSpec): FormalDocSpec => JSON.parse(JSON.stringify(spec));

export function loadFormalSpec(id: string): FormalDocSpec | null {
  const base = FORMAL_SPECS[id];
  if (!base) return null;
  try {
    const raw = localStorage.getItem(storeKey(id));
    if (raw) {
      const saved = JSON.parse(raw) as { base: string; spec: FormalDocSpec };
      if (saved?.base === baseHash(base) && Array.isArray(saved.spec?.blocks) && saved.spec.blocks.length === base.blocks.length) return saved.spec;
    }
  } catch { /* ใช้แม่แบบตั้งต้น */ }
  return cloneSpec(base);
}
export function saveFormalSpec(id: string, spec: FormalDocSpec) {
  const base = FORMAL_SPECS[id];
  if (!base) return;
  try { localStorage.setItem(storeKey(id), JSON.stringify({ base: baseHash(base), spec })); } catch { /* ไม่จำก็ได้ */ }
}
export function clearFormalSpec(id: string) {
  try { localStorage.removeItem(storeKey(id)); } catch { /* ข้าม */ }
}

// ---------------- UI ----------------
const inputCls = 'w-full box-border px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:border-sky-500 focus:ring-2 focus:ring-sky-100 outline-none';
const areaCls = `${inputCls} resize-y leading-relaxed`;
const rowsFor = (s: string) => Math.min(8, Math.max(2, Math.ceil(s.length / 95)));

function Field({ label, children, className = '' }: { label: string; children: React.ReactNode; className?: string }) {
  return (
    <label className={`block min-w-0 ${className}`}>
      <span className="block text-[11px] font-bold text-slate-600 mb-1">{label}</span>
      {children}
    </label>
  );
}

function Card({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <div className="border border-slate-200 rounded-xl p-3 bg-white space-y-2" data-testid="formal-block">
      <div className="text-[11px] font-extrabold text-sky-700 uppercase tracking-wide">{title}</div>
      {children}
    </div>
  );
}

/** คำไทยท้าย ๆ ของข้อความ (ตัดตามคำ) รวมไม่เกิน max ตัวอักษร — เช่น "...จากผู้ให้กู้เป็นจำนวนเงิน" → "เป็นจำนวนเงิน" */
function lastThaiWords(s: string, max: number): string {
  let words: string[];
  try { words = [...new (Intl as any).Segmenter('th', { granularity: 'word' }).segment(s)].map((x: any) => x.segment); }
  catch { return s.slice(-max); }
  let out = '';
  for (let i = words.length - 1; i >= 0; i--) {
    if (out && (words[i] + out).length > max) break;
    out = words[i] + out;
  }
  return out.trim();
}

/** ป้ายของช่องจุดแต่ละช่องในข้อความ = คำก่อนหน้าช่องนั้น (สูงสุด ~3 คำ) */
export function blankLabels(text: string): string[] {
  const parts = text.split(BLANK_RE);
  const out: string[] = [];
  let prev = '';
  for (const p of parts) {
    if (!p) continue;
    if (BLANK_RE.test(p)) {
      let lab = prev.trim();
      const paren = lab.endsWith('(');
      // คำท้าย ๆ ก่อนช่อง รวมไม่เกิน ~22 ตัวอักษร (เช่น "อายุ", "ตำบล/แขวง", "ข้าพเจ้า")
      const words = lab.replace(/[(\s/]+$/, '').split(/\s+/).filter(Boolean);
      const picked: string[] = [];
      for (let w = words.length - 1; w >= 0; w--) {
        if (picked.length && picked.join(' ').length + words[w].length > 22) break;
        picked.unshift(words[w]);
      }
      lab = picked.join(' ');
      if (lab.length > 22) lab = lastThaiWords(lab, 16);
      lab = lab.replace(/^[\s/.,:;)–-]+/, '');
      out.push(paren ? `${lab || 'จำนวน'} (ตัวอักษร)` : lab || `ช่องที่ ${out.length + 1}`);
      prev = '';
    } else prev = p;
  }
  return out;
}

/** ช่องกรอกแทนเส้นจุดในข้อความ (พิมพ์สีน้ำเงินบนเส้นจุด — เว้นว่าง = เขียนด้วยมือ) */
function BlankFields({ text, fills, onChange }: { text: string; fills?: string[]; onChange: (next: string[]) => void }) {
  const labels = blankLabels(text);
  if (!labels.length) return null;
  const vals = labels.map((_, i) => fills?.[i] ?? '');
  return (
    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2" data-testid="formal-blanks">
      {labels.map((lab, i) => (
        <Field key={i} label={lab}>
          <input className={inputCls} value={vals[i]} onChange={e => onChange(vals.map((x, k) => (k === i ? e.target.value : x)))} />
        </Field>
      ))}
    </div>
  );
}

/** รายการข้อความที่แก้/เพิ่ม/ลบ/สลับลำดับได้ (ข้อสัญญา, รายการย่อย) พร้อมช่องกรอกของแต่ละข้อ */
function ItemsEditor({ items, fills, label, onChange, textOnly = false }: {
  items: string[]; fills?: string[][]; label: (i: number) => string; onChange: (items: string[], fills: string[][]) => void;
  /** แก้เฉพาะถ้อยคำ ไม่มีช่องกรอก */
  textOnly?: boolean;
}) {
  const fl = items.map((_, i) => fills?.[i] ?? []);
  const move = (i: number, d: -1 | 1) => {
    const j = i + d;
    if (j < 0 || j >= items.length) return;
    const next = [...items], nf = [...fl];
    [next[i], next[j]] = [next[j], next[i]];
    [nf[i], nf[j]] = [nf[j], nf[i]];
    onChange(next, nf);
  };
  return (
    <div className="space-y-2">
      <ol className="space-y-3">
        {items.map((c, i) => (
          <li key={i} className="flex gap-2 items-start" data-testid="formal-item">
            <span className="shrink-0 w-12 pt-2 text-xs font-bold text-slate-700">{label(i)}</span>
            <div className="flex-1 min-w-0 space-y-1.5">
              <textarea value={c} onChange={e => onChange(items.map((x, k) => (k === i ? e.target.value : x)), fl)} rows={rowsFor(c)} className={areaCls} />
              {!textOnly && <BlankFields text={c} fills={fl[i]} onChange={nf => onChange(items, fl.map((x, k) => (k === i ? nf : x)))} />}
            </div>
            <div className="shrink-0 flex flex-col gap-1 pt-0.5">
              <button type="button" onClick={() => move(i, -1)} disabled={i === 0} title="เลื่อนขึ้น"
                className="p-1 rounded-md border border-slate-200 text-slate-500 hover:bg-slate-50 disabled:opacity-30 cursor-pointer"><ArrowUp size={12} /></button>
              <button type="button" onClick={() => move(i, 1)} disabled={i === items.length - 1} title="เลื่อนลง"
                className="p-1 rounded-md border border-slate-200 text-slate-500 hover:bg-slate-50 disabled:opacity-30 cursor-pointer"><ArrowDown size={12} /></button>
              <button type="button" onClick={() => onChange(items.filter((_, k) => k !== i), fl.filter((_, k) => k !== i))} disabled={items.length <= 1} title="ลบ"
                className="p-1 rounded-md border border-slate-200 text-slate-400 hover:text-rose-500 hover:bg-slate-50 disabled:opacity-30 cursor-pointer"><Trash2 size={12} /></button>
            </div>
          </li>
        ))}
      </ol>
      <button type="button" onClick={() => onChange([...items, ''], [...fl, []])} data-testid="formal-item-add"
        className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-sky-50 text-sky-700 border border-sky-300 rounded-xl text-xs font-bold cursor-pointer">
        <Plus size={14} /> เพิ่มข้อ
      </button>
    </div>
  );
}

/** ป้ายของช่องกรอกในบรรทัด = ข้อความก่อนหน้าช่องนั้น */
function rowFields(segs: Seg[]): { idx: number; label: string }[] {
  const out: { idx: number; label: string }[] = [];
  let last = '';
  segs.forEach((g, i) => {
    if ('t' in g) last = g.t;
    else { out.push({ idx: i, label: last || 'ข้อความ' }); last = ''; }
  });
  return out;
}

function BlockEditor({ b, base, onChange }: { b: Block; base?: Block; onChange: (next: Block) => void }) {
  switch (b.type) {
    case 'title':
      return (
        <Card title="หัวเรื่อง">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
            <Field label="ชื่อเอกสาร"><input className={inputCls} value={b.text} onChange={e => onChange({ ...b, text: e.target.value })} /></Field>
            {b.subtitle !== undefined && <Field label="บรรทัดรอง"><input className={inputCls} value={b.subtitle} onChange={e => onChange({ ...b, subtitle: e.target.value })} /></Field>}
          </div>
        </Card>
      );
    case 'placeDate': {
      const v = b.vals ?? {};
      const set = (p: Partial<typeof v>) => onChange({ ...b, vals: { ...v, ...p } });
      return (
        <Card title="สถานที่ / วันที่">
          <div className="grid grid-cols-2 md:grid-cols-4 gap-2">
            {b.place !== false && <Field label="เขียนที่"><input className={inputCls} value={v.place ?? ''} onChange={e => set({ place: e.target.value })} /></Field>}
            <Field label="วันที่"><input className={inputCls} value={v.day ?? ''} onChange={e => set({ day: e.target.value })} placeholder="เช่น 27" /></Field>
            <Field label="เดือน"><input className={inputCls} value={v.month ?? ''} onChange={e => set({ month: e.target.value })} placeholder="เช่น พฤศจิกายน" /></Field>
            <Field label="พ.ศ."><input className={inputCls} value={v.year ?? ''} onChange={e => set({ year: e.target.value })} placeholder="เช่น 2569" /></Field>
          </div>
        </Card>
      );
    }
    case 'docNoDate': {
      const v = b.vals ?? {};
      const set = (p: Partial<typeof v>) => onChange({ ...b, vals: { ...v, ...p } });
      return (
        <Card title="เลขที่ / วันที่">
          <div className="grid grid-cols-2 gap-2">
            <Field label={b.label ?? 'เลขที่'}><input className={`${inputCls} font-mono`} value={v.no ?? ''} onChange={e => set({ no: e.target.value })} /></Field>
            <Field label="วันที่"><input className={inputCls} value={v.date ?? ''} onChange={e => set({ date: e.target.value })} placeholder="เช่น 27 พ.ย. 2569" /></Field>
          </div>
        </Card>
      );
    }
    case 'row': {
      const fields = rowFields(b.segs);
      if (!fields.length) return null;
      const setSeg = (idx: number, v: string) => onChange({ ...b, segs: b.segs.map((g, i) => (i === idx && !('t' in g) ? { ...g, v } : g)) });
      return (
        <div className={`grid gap-2 ${fields.length >= 3 ? 'grid-cols-1 md:grid-cols-3' : fields.length === 2 ? 'grid-cols-1 md:grid-cols-2' : 'grid-cols-1'}`} data-testid="formal-row">
          {fields.map(f => {
            const g = b.segs[f.idx] as Extract<Seg, { v?: string }>;
            return <Field key={f.idx} label={f.label}><input className={inputCls} value={g.v ?? ''} onChange={e => setSeg(f.idx, e.target.value)} /></Field>;
          })}
        </div>
      );
    }
    case 'para': {
      const hasBlanks = BLANK_RE.test(b.text);
      const area = <textarea className={areaCls} rows={rowsFor(b.text)} value={b.text} onChange={e => onChange({ ...b, text: e.target.value })} data-testid="formal-para" />;
      return (
        <Card title={hasBlanks ? 'ข้อมูลในย่อหน้า' : 'ย่อหน้า'}>
          <BlankFields text={b.text} fills={b.fills} onChange={fills => onChange({ ...b, fills })} />
          {hasBlanks
            ? (
              <details className="text-xs">
                <summary className="cursor-pointer text-slate-500 select-none">แก้ไขถ้อยคำของย่อหน้านี้</summary>
                <div className="mt-1.5">{area}</div>
              </details>
            )
            : area}
        </Card>
      );
    }
    case 'heading':
      return <Card title="หัวข้อ"><input className={inputCls} value={b.text} onChange={e => onChange({ ...b, text: e.target.value })} /></Card>;
    case 'clauses':
      return (
        <Card title="ข้อสัญญา">
          <ItemsEditor items={b.items} fills={b.fills} label={i => `ข้อ ${(b.start ?? 1) + i}.`} onChange={(items, fills) => onChange({ ...b, items, fills })} />
        </Card>
      );
    case 'list':
      return (
        <Card title="รายการ">
          <ItemsEditor items={b.items} fills={b.fills} label={i => (b.marker === 'dot' ? `${i + 1}.` : `(${i + 1})`)} onChange={(items, fills) => onChange({ ...b, items, fills })} />
        </Card>
      );
    case 'checks': {
      const checked = b.items.map((_, i) => !!b.checked?.[i]);
      const origItems = base?.type === 'checks' ? base.items : b.items;
      return (
        <Card title={b.label ? `ช่องเลือก — ${b.label}` : 'ช่องเลือก'}>
          <div className="flex flex-wrap gap-x-4 gap-y-1.5">
            {b.items.map((it, i) => (
              <label key={i} className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                <input type="checkbox" className="accent-sky-600" checked={checked[i]} data-testid="formal-check"
                  onChange={e => onChange({ ...b, checked: checked.map((c, k) => (k === i ? e.target.checked : c)) })} />
                {it}
              </label>
            ))}
          </div>
          {/* ช่องเลือกที่มีจุดให้ระบุ (เช่น "โอนเงิน ธนาคาร ......") — แก้ข้อความ/พิมพ์ทับจุดได้ */}
          {origItems.some(it => /\.{3,}/.test(it)) && (
            <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
              {b.items.map((it, i) => (/\.{3,}/.test(origItems[i] ?? '') ? (
                <Field key={i} label={`ระบุ: ${origItems[i].replace(/\.{3,}/g, '').trim()}`}>
                  <input className={inputCls} value={it} onChange={e => onChange({ ...b, items: b.items.map((x, k) => (k === i ? e.target.value : x)) })} />
                </Field>
              ) : null))}
            </div>
          )}
        </Card>
      );
    }
    case 'table': {
      const nCols = b.cols.length;
      const preset = b.presetCols ?? 0;
      const data: string[][] = (typeof b.rows === 'number' ? Array.from({ length: b.rows }, () => [] as string[]) : b.rows)
        .map(r => Array.from({ length: nCols }, (_, ci) => r[ci] ?? ''));
      const setCell = (ri: number, ci: number, v: string) =>
        onChange({ ...b, rows: data.map((r, i) => (i === ri ? r.map((c, k) => (k === ci ? v : c)) : r)) });
      const footer = b.footer ?? [];
      const fv = footer.map((_, i) => b.footerVals?.[i] ?? '');
      return (
        <Card title="ตาราง">
          <div className="overflow-x-auto">
            <table className="w-full min-w-[520px] text-xs" data-testid="formal-table">
              <thead>
                <tr className="bg-sky-600 text-white">
                  {b.cols.map((c, ci) => <th key={ci} className="py-1.5 px-2 font-bold text-left" style={{ width: `${c.w}%` }}>{c.label}</th>)}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {data.map((r, ri) => (
                  <tr key={ri}>
                    {r.map((c, ci) => (
                      <td key={ci} className="py-1 px-1">
                        {ci < preset
                          ? <span className="px-1.5 text-slate-700 font-bold">{c}</span>
                          : <input className={`${inputCls} ${b.cols[ci].align === 'right' ? 'text-right font-mono' : b.cols[ci].align === 'center' ? 'text-center' : ''}`}
                              value={c} onChange={e => setCell(ri, ci, e.target.value)} />}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {preset === 0 && (
            <div className="flex gap-2">
              <button type="button" onClick={() => onChange({ ...b, rows: [...data, Array(nCols).fill('')] })}
                className="inline-flex items-center gap-1 px-2.5 py-1 bg-white hover:bg-sky-50 text-sky-700 border border-sky-300 rounded-lg text-[11px] font-bold cursor-pointer"><Plus size={12} /> เพิ่มแถว</button>
              <button type="button" onClick={() => onChange({ ...b, rows: data.slice(0, -1) })} disabled={data.length <= 1}
                className="inline-flex items-center gap-1 px-2.5 py-1 bg-white hover:bg-rose-50 text-slate-500 border border-slate-300 rounded-lg text-[11px] font-bold disabled:opacity-30 cursor-pointer"><Trash2 size={12} /> ลบแถวสุดท้าย</button>
            </div>
          )}
          {footer.length > 0 && (
            <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
              {footer.map((f, i) => (
                <Field key={i} label={f}>
                  <input className={`${inputCls} text-right font-mono`} value={fv[i]} onChange={e => onChange({ ...b, footerVals: fv.map((x, k) => (k === i ? e.target.value : x)) })} />
                </Field>
              ))}
            </div>
          )}
        </Card>
      );
    }
    case 'signatures': {
      const names = b.roles.map((_, i) => b.names?.[i] ?? '');
      return (
        <Card title="ผู้ลงนาม (ชื่อในวงเล็บ — เว้นว่างให้เขียนเองได้)">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
            {b.roles.map((r, i) => (
              <Field key={i} label={r}>
                <input className={inputCls} value={names[i]} onChange={e => onChange({ ...b, names: names.map((x, k) => (k === i ? e.target.value : x)) })} />
              </Field>
            ))}
          </div>
        </Card>
      );
    }
    case 'note':
      return (
        <Card title="หมายเหตุ">
          <textarea className={areaCls} rows={rowsFor(b.text)} value={b.text} onChange={e => onChange({ ...b, text: e.target.value })} />
        </Card>
      );
    default:
      return null; // space, stamp, kv — ไม่ต้องแก้
  }
}

interface FormalDocEditorProps {
  spec: FormalDocSpec;
  /** แก้ได้เฉพาะข้อสัญญา (แก้ถ้อยคำ/เพิ่ม/ลบ/สลับ) */
  clausesOnly?: boolean;
  /** แม่แบบตั้งต้น (ใช้รู้ว่าช่องเลือกใดมีช่องให้ระบุ) */
  base?: FormalDocSpec;
  onChange: (next: FormalDocSpec) => void;
  onReset: () => void;
}

export default function FormalDocEditor({ spec, base, clausesOnly = false, onChange, onReset }: FormalDocEditorProps) {
  const setBlock = (i: number, nb: Block) => onChange({ ...spec, blocks: spec.blocks.map((b, k) => (k === i ? nb : b)) });
  if (clausesOnly) {
    return (
      <div className="border border-slate-200 rounded-2xl p-4 space-y-3 bg-slate-50/50" data-testid="formal-editor">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <div className="text-sm font-extrabold text-slate-900">แก้ไขข้อสัญญา — {spec.title}</div>
            <div className="text-[11px] text-slate-500">พิมพ์จุด <span className="font-mono">......</span> เพื่อเว้นช่องให้เขียนกรอก • เลขข้อเรียงใหม่ให้อัตโนมัติ • จำไว้ในเบราว์เซอร์</div>
          </div>
          <button type="button" onClick={() => { if (confirm('คืนข้อสัญญาเป็นค่าเริ่มต้นทั้งหมด?')) onReset(); }} data-testid="formal-reset"
            className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-300 text-slate-600 hover:bg-white text-xs font-bold cursor-pointer">
            <RotateCcw size={13} /> คืนค่าเริ่มต้น
          </button>
        </div>
        {spec.blocks.map((b, i) => (b.type === 'clauses' || b.type === 'list'
          ? (
            <ItemsEditor key={i} textOnly items={b.items}
              label={k => (b.type === 'clauses' ? `ข้อ ${(b.start ?? 1) + k}.` : b.marker === 'dot' ? `${k + 1}.` : `(${k + 1})`)}
              onChange={items => setBlock(i, { ...b, items, fills: undefined })} />
          )
          : null))}
      </div>
    );
  }
  return (
    <div className="border border-sky-200 rounded-2xl p-4 space-y-3 bg-sky-50/30" data-testid="formal-editor">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <div className="text-sm font-extrabold text-slate-900">แก้ไข / กรอกข้อมูล — {spec.title}</div>
          <div className="text-[11px] text-slate-500">
            ค่าที่กรอกพิมพ์สีน้ำเงินบนเส้นจุด • ในย่อหน้า/ข้อสัญญา พิมพ์ทับจุด <span className="font-mono">......</span> ด้วยข้อมูลจริง หรือเว้นจุดไว้ให้เขียนด้วยมือ • จำไว้ในเบราว์เซอร์
          </div>
        </div>
        <button type="button" onClick={() => { if (confirm('คืนแม่แบบนี้เป็นค่าเริ่มต้นทั้งหมด? (ข้อมูลที่กรอกและแก้ไขจะหายไป)')) onReset(); }} data-testid="formal-reset"
          className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-300 text-slate-600 hover:bg-white text-xs font-bold cursor-pointer">
          <RotateCcw size={13} /> คืนค่าเริ่มต้น
        </button>
      </div>
      {spec.blocks.map((b, i) => <BlockEditor key={i} b={b} base={base?.blocks[i]} onChange={nb => setBlock(i, nb)} />)}
    </div>
  );
}
