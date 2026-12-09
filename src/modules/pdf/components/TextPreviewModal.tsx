/**
 * หน้าต่างดูตัวอย่างข้อความ (เช่น ข้อความที่ดึงจาก PDF) ก่อนดาวน์โหลด — แสดงข้อความทั้งหมด คัดลอกได้
 * ปิดได้ด้วยปุ่ม "ปิด", Esc หรือคลิกนอกกรอบ
 */
import { useEffect, useState } from 'react';
import { Copy, Download, X } from 'lucide-react';

interface TextPreviewModalProps {
  text: string;
  title: string;
  fileName: string;
  /** บรรทัดสรุปใต้หัวเรื่อง เช่น จำนวนตัวอักษร/หน้า */
  summary?: string;
  onDownload: () => void;
  onCopy: (text: string) => Promise<unknown> | void;
  onClose: () => void;
}

export default function TextPreviewModal({ text, title, fileName, summary, onDownload, onCopy, onClose }: TextPreviewModalProps) {
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div className="fixed inset-0 z-[100] bg-slate-900/60 flex items-center justify-center p-3 md:p-6" data-testid="text-preview-modal"
      onClick={e => { if (e.target === e.currentTarget) onClose(); }} role="dialog" aria-modal="true" aria-label={title}>
      <div className="w-full max-w-4xl h-full max-h-[92vh] bg-white rounded-2xl shadow-2xl flex flex-col overflow-hidden">
        <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-3 border-b border-slate-200">
          <div className="min-w-0">
            <div className="text-sm font-extrabold text-slate-900">{title}</div>
            <div className="text-[11px] text-slate-500 font-mono truncate">{fileName}</div>
            {summary && <div className="text-[11px] text-emerald-700 font-semibold mt-0.5">{summary}</div>}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button type="button" onClick={onClose} data-testid="text-preview-close"
              className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-300 text-slate-700 hover:bg-slate-50 text-xs font-bold cursor-pointer">
              <X size={14} /> ปิด
            </button>
            <button type="button" data-testid="text-preview-copy"
              onClick={async () => { await onCopy(text); setCopied(true); setTimeout(() => setCopied(false), 2000); }}
              className="flex items-center gap-1.5 px-3 py-2 rounded-xl bg-sky-50 hover:bg-sky-100 text-sky-800 border border-sky-200 text-xs font-bold cursor-pointer">
              <Copy size={14} /> {copied ? 'คัดลอกแล้ว!' : 'คัดลอกทั้งหมด'}
            </button>
            <button type="button" onClick={onDownload} data-testid="text-preview-download"
              className="flex items-center gap-1.5 px-4 py-2 rounded-xl bg-gradient-to-r from-teal-500 to-emerald-600 hover:from-teal-600 hover:to-emerald-700 text-white text-xs font-bold shadow cursor-pointer">
              <Download size={14} /> ดาวน์โหลด .txt
            </button>
          </div>
        </div>
        <div className="flex-1 overflow-auto bg-slate-100 p-3 md:p-4">
          <pre className="min-h-full bg-white rounded-xl border border-slate-200 shadow-sm p-4 md:p-6 text-[13px] leading-relaxed text-slate-800 whitespace-pre-wrap break-words font-sans"
            data-testid="text-preview-body">{text || '(ไม่พบข้อความในเอกสาร — ถ้าเป็นภาพสแกน ให้ใช้เครื่องมือ OCR)'}</pre>
        </div>
      </div>
    </div>
  );
}
