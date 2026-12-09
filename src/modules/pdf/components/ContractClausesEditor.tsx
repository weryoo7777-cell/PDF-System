/**
 * แก้ไขข้อสัญญา (ใช้กับแม่แบบสัญญา เช่น สัญญาเช่าอาคาร) — แก้ข้อความ เพิ่ม/ลบ/สลับลำดับ เลขข้อเรียงใหม่อัตโนมัติ
 * พิมพ์จุด "......" หรือ "…" เพื่อเว้นช่องให้เขียนกรอกในเอกสาร
 */
import { ArrowDown, ArrowUp, Plus, RotateCcw, Trash2 } from 'lucide-react';

interface ContractClausesEditorProps {
  title: string;
  clauses: string[];
  onChange: (next: string[]) => void;
  onReset: () => void;
}

export default function ContractClausesEditor({ title, clauses, onChange, onReset }: ContractClausesEditorProps) {
  const set = (i: number, s: string) => onChange(clauses.map((c, k) => (k === i ? s : c)));
  const move = (i: number, d: -1 | 1) => {
    const j = i + d;
    if (j < 0 || j >= clauses.length) return;
    const next = [...clauses];
    [next[i], next[j]] = [next[j], next[i]];
    onChange(next);
  };
  return (
    <div className="border border-slate-200 rounded-2xl p-4 space-y-3 bg-slate-50/50" data-testid="clauses-editor">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <div className="text-sm font-extrabold text-slate-900">แก้ไขข้อสัญญา — {title}</div>
          <div className="text-[11px] text-slate-500">พิมพ์จุด <span className="font-mono">......</span> เพื่อเว้นช่องให้เขียนกรอก • เลขข้อเรียงใหม่ให้อัตโนมัติ • จำไว้ในเบราว์เซอร์</div>
        </div>
        <button type="button" onClick={() => { if (confirm('คืนข้อสัญญาเป็นค่าเริ่มต้นทั้งหมด?')) onReset(); }} data-testid="clauses-reset"
          className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-slate-300 text-slate-600 hover:bg-white text-xs font-bold cursor-pointer">
          <RotateCcw size={13} /> คืนค่าเริ่มต้น
        </button>
      </div>
      <ol className="space-y-2">
        {clauses.map((c, i) => (
          <li key={i} className="flex gap-2 items-start" data-testid="clause-item">
            <span className="shrink-0 w-14 pt-2 text-xs font-bold text-slate-700">ข้อ {i + 1}.</span>
            <textarea value={c} onChange={e => set(i, e.target.value)} rows={Math.min(6, Math.max(2, Math.ceil(c.length / 90)))}
              className="flex-1 px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg focus:border-teal-500 focus:ring-2 focus:ring-teal-100 outline-none resize-y leading-relaxed" />
            <div className="shrink-0 flex flex-col gap-1 pt-0.5">
              <button type="button" onClick={() => move(i, -1)} disabled={i === 0} title="เลื่อนขึ้น"
                className="p-1 rounded-md border border-slate-200 text-slate-500 hover:bg-white disabled:opacity-30 cursor-pointer"><ArrowUp size={12} /></button>
              <button type="button" onClick={() => move(i, 1)} disabled={i === clauses.length - 1} title="เลื่อนลง"
                className="p-1 rounded-md border border-slate-200 text-slate-500 hover:bg-white disabled:opacity-30 cursor-pointer"><ArrowDown size={12} /></button>
              <button type="button" onClick={() => onChange(clauses.filter((_, k) => k !== i))} disabled={clauses.length <= 1} title="ลบข้อนี้"
                className="p-1 rounded-md border border-slate-200 text-slate-400 hover:text-rose-500 hover:bg-white disabled:opacity-30 cursor-pointer"><Trash2 size={12} /></button>
            </div>
          </li>
        ))}
      </ol>
      <button type="button" onClick={() => onChange([...clauses, ''])} data-testid="clause-add"
        className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-teal-50 text-teal-700 border border-teal-300 rounded-xl text-xs font-bold cursor-pointer">
        <Plus size={14} /> เพิ่มข้อสัญญา
      </button>
    </div>
  );
}
