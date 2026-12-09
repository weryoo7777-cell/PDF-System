/**
 * หน้าต่างดูตัวอย่าง PDF ก่อนดาวน์โหลด — วาดทุกหน้าด้วย pdf.js (react-pdf) เอง
 * ไม่พึ่งตัวดู PDF ของเบราว์เซอร์ (บางเบราว์เซอร์/มือถือแสดง PDF ใน iframe ไม่ได้)
 * ปิดได้ด้วยปุ่ม "แก้ไขต่อ", Esc หรือคลิกนอกกรอบ
 */
import { useEffect, useMemo, useState } from 'react';
import { Document, Page } from 'react-pdf';
import { Download, X } from 'lucide-react';

interface PdfPreviewModalProps {
  bytes: Uint8Array;
  title: string;
  fileName: string;
  onDownload: () => void;
  onClose: () => void;
  /** สีปุ่มดาวน์โหลด (class ของ Tailwind) */
  accentClass?: string;
  closeLabel?: string;
}

export default function PdfPreviewModal({
  bytes, title, fileName, onDownload, onClose,
  accentClass = 'from-sky-500 to-blue-600 hover:from-sky-600 hover:to-blue-700',
  closeLabel = 'แก้ไขต่อ',
}: PdfPreviewModalProps) {
  // pdf.js อาจย้าย (detach) buffer ที่ส่งให้ — ส่งสำเนา
  const file = useMemo(() => ({ data: bytes.slice() }), [bytes]);
  const [pages, setPages] = useState(0);
  const width = Math.max(280, Math.min(820, (typeof window !== 'undefined' ? window.innerWidth : 900) - 64));

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') onClose(); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [onClose]);

  return (
    <div className="fixed inset-0 z-[100] bg-slate-900/60 flex items-center justify-center p-3 md:p-6" data-testid="pdf-preview-modal"
      onClick={e => { if (e.target === e.currentTarget) onClose(); }} role="dialog" aria-modal="true" aria-label={title}>
      <div className="w-full max-w-4xl h-full max-h-[92vh] bg-white rounded-2xl shadow-2xl flex flex-col overflow-hidden">
        <div className="flex items-center justify-between gap-3 px-4 py-3 border-b border-slate-200">
          <div className="min-w-0">
            <div className="text-sm font-extrabold text-slate-900">{title}</div>
            <div className="text-[11px] text-slate-500 font-mono truncate">{fileName}</div>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            <button type="button" onClick={onClose} data-testid="pdf-preview-close"
              className="flex items-center gap-1.5 px-3 py-2 rounded-xl border border-slate-300 text-slate-700 hover:bg-slate-50 text-xs font-bold cursor-pointer">
              <X size={14} /> {closeLabel}
            </button>
            <button type="button" onClick={onDownload} data-testid="pdf-preview-download"
              className={`flex items-center gap-1.5 px-4 py-2 rounded-xl bg-gradient-to-r ${accentClass} text-white text-xs font-bold shadow cursor-pointer`}>
              <Download size={14} /> ดาวน์โหลด PDF
            </button>
          </div>
        </div>
        <div className="flex-1 overflow-auto bg-slate-200/70 p-4" data-testid="pdf-preview-pages">
          <Document file={file} onLoadSuccess={({ numPages }) => setPages(numPages)}
            loading={<div className="py-16 text-center text-xs text-slate-500">กำลังแสดงตัวอย่าง...</div>}
            error={<div className="py-16 text-center text-xs text-rose-600">แสดงตัวอย่างไม่ได้ — กด "ดาวน์โหลด PDF" เพื่อเปิดไฟล์</div>}>
            {Array.from({ length: pages }, (_, i) => (
              <div key={i} className="mx-auto mb-4 shadow-md bg-white w-fit" data-testid="pdf-preview-page">
                <Page pageNumber={i + 1} width={width} renderTextLayer={false} renderAnnotationLayer={false} />
              </div>
            ))}
          </Document>
        </div>
      </div>
    </div>
  );
}
