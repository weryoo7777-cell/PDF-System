import React, { useState, useEffect } from 'react';
import {
  X,
  UploadCloud,
  FileText,
  Image as ImageIcon,
  CheckCircle2,
  AlertCircle,
  Plus,
  RefreshCw,
  Layers
} from 'lucide-react';
import { documentRegistry } from '../services/pdfDocumentRegistry';
import type { PageModel } from '../services/pdfAssemblyCore';
import { pdfjs } from 'react-pdf';

interface InsertPageModalProps {
  isOpen: boolean;
  mode: 'insert' | 'replace';
  targetSlot: number; // 0-based
  totalCurrentPages: number;
  onClose: () => void;
  onConfirm: (newPages: PageModel[]) => void;
}

export default function InsertPageModal({
  isOpen,
  mode,
  targetSlot,
  totalCurrentPages,
  onClose,
  onConfirm,
}: InsertPageModalProps) {
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [isProcessing, setIsProcessing] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [previewThumbnail, setPreviewThumbnail] = useState<string | null>(null);
  const [detectedPageCount, setDetectedPageCount] = useState<number>(1);
  const [pageRangeMode, setPageRangeMode] = useState<'all' | 'custom'>('all');
  const [customRangeStr, setCustomRangeStr] = useState<string>('1');

  useEffect(() => {
    if (isOpen) {
      setSelectedFile(null);
      setPreviewThumbnail(null);
      setErrorMsg(null);
      setIsProcessing(false);
      setDetectedPageCount(1);
      setPageRangeMode('all');
      setCustomRangeStr('1');
    }
  }, [isOpen]);

  if (!isOpen) return null;

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setErrorMsg(null);
    setIsProcessing(true);
    setSelectedFile(file);

    try {
      const regDoc = await documentRegistry.registerDocument(file, pdfjs);
      setDetectedPageCount(regDoc.pageCount);
      const thumb = await documentRegistry.getThumbnail(regDoc.id, 0, pdfjs);
      setPreviewThumbnail(thumb);
    } catch (err: any) {
      setErrorMsg(err.message || 'ไม่สามารถอ่านไฟล์ได้');
      setSelectedFile(null);
    } finally {
      setIsProcessing(false);
    }
  };

  const handleConfirm = async () => {
    if (!selectedFile) {
      setErrorMsg('กรุณาเลือกไฟล์ PDF หรือรูปภาพก่อนดำเนินการ');
      return;
    }

    setIsProcessing(true);
    try {
      const regDoc = await documentRegistry.registerDocument(selectedFile, pdfjs);

      let pagesToInclude: number[] = [];
      if (regDoc.type === 'image') {
        pagesToInclude = [0];
      } else {
        if (pageRangeMode === 'all') {
          pagesToInclude = Array.from({ length: regDoc.pageCount }, (_, i) => i);
        } else {
          // Parse custom ranges e.g. "1, 3, 5-7"
          const parts = customRangeStr.split(',').map(s => s.trim());
          for (const p of parts) {
            if (p.includes('-')) {
              const [start, end] = p.split('-').map(n => parseInt(n.trim(), 10));
              if (!isNaN(start) && !isNaN(end)) {
                for (let i = Math.max(1, start); i <= Math.min(regDoc.pageCount, end); i++) {
                  pagesToInclude.push(i - 1);
                }
              }
            } else {
              const num = parseInt(p, 10);
              if (!isNaN(num) && num >= 1 && num <= regDoc.pageCount) {
                pagesToInclude.push(num - 1);
              }
            }
          }
          if (pagesToInclude.length === 0) {
            pagesToInclude = [0];
          }
        }
      }

      // Build PageModel items with unique UUIDs
      const newPageModels: PageModel[] = [];
      for (const pIndex of pagesToInclude) {
        const thumb = await documentRegistry.getThumbnail(regDoc.id, pIndex, pdfjs);
        const uniqueId = `page_ins_${Math.random().toString(36).substring(2, 9)}_${Date.now()}`;
        newPageModels.push({
          id: uniqueId,
          sourceDocumentId: regDoc.id,
          sourcePageIndex: pIndex,
          type: regDoc.type === 'image' ? 'inserted_image' : 'inserted_pdf',
          rotationDelta: 0,
          label:
            regDoc.type === 'image'
              ? `ภาพ: ${regDoc.fileName}`
              : `${regDoc.fileName} (หน้า ${pIndex + 1})`,
          thumbnailUrl: thumb || '',
        });
        documentRegistry.addRef(regDoc.id);
      }

      onConfirm(newPageModels);
      onClose();
    } catch (err: any) {
      setErrorMsg(err.message || 'เกิดข้อผิดพลาดในการประมวลผลไฟล์');
    } finally {
      setIsProcessing(false);
    }
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs animate-in fade-in duration-200">
      <div className="relative w-full max-w-lg bg-white rounded-3xl shadow-2xl border border-slate-100 overflow-hidden">
        {/* Header Bar */}
        <div className="flex items-center justify-between px-6 py-4.5 border-b border-slate-100 bg-slate-50/50">
          <div className="flex items-center gap-2.5">
            <div
              className={`w-9 h-9 rounded-2xl flex items-center justify-center ${
                mode === 'insert' ? 'bg-sky-50 text-sky-600 border border-sky-100' : 'bg-amber-50 text-amber-600 border border-amber-100'
              }`}
            >
              {mode === 'insert' ? <Plus size={18} /> : <RefreshCw size={18} />}
            </div>
            <div>
              <h3 className="font-extrabold text-slate-800 text-sm md:text-base">
                {mode === 'insert'
                  ? `แทรกหน้าใหม่ ณ ตำแหน่ง #${targetSlot + 1}`
                  : `แทนที่หน้าเดิม ณ ตำแหน่ง #${targetSlot + 1}`}
              </h3>
              <p className="text-[11px] text-slate-400">
                {mode === 'insert'
                  ? `หน้าเดิมตั้งแต่ลำดับ #${targetSlot + 1} เป็นต้นไปจะถูกเลื่อนถอยไปด้านหลังโดยอัตโนมัติ`
                  : `แทนที่เฉพาะหน้าที่เลือก โดยหน้าอื่นๆ ทั้งหมดคงตำแหน่งเดิม`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-xl text-slate-400 hover:text-slate-600 hover:bg-slate-100 transition-colors cursor-pointer"
          >
            <X size={18} />
          </button>
        </div>

        {/* Content Body */}
        <div className="p-6 space-y-4.5">
          {errorMsg && (
            <div className="flex items-start gap-2 p-3 bg-rose-50 border border-rose-200 rounded-2xl text-xs text-rose-700">
              <AlertCircle size={15} className="shrink-0 mt-0.5 text-rose-500" />
              <span>{errorMsg}</span>
            </div>
          )}

          {/* Upload Dropzone */}
          {!selectedFile ? (
            <label className="group border-2 border-dashed border-sky-200 hover:border-sky-400 hover:bg-sky-50/30 rounded-2xl p-7 flex flex-col items-center justify-center cursor-pointer transition-all duration-200">
              <div className="w-12 h-12 rounded-2xl bg-sky-50 text-sky-600 flex items-center justify-center mb-2.5 group-hover:scale-105 transition-transform">
                <UploadCloud size={24} />
              </div>
              <span className="text-xs font-bold text-slate-700">คลิกหรือลากไฟล์มาวางเพื่อนำเข้า</span>
              <span className="text-[11px] text-slate-400 mt-1">
                รองรับไฟล์ PDF, รูปภาพ PNG, JPG, WEBP
              </span>
              <input
                id="insert-modal-file-input"
                type="file"
                className="hidden"
                accept=".pdf,image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp"
                onChange={handleFileChange}
              />
            </label>
          ) : (
            <div className="flex items-center gap-3.5 p-3.5 bg-slate-50 border border-slate-200/80 rounded-2xl">
              {previewThumbnail ? (
                <div className="w-12 h-16 bg-white border border-slate-200 rounded-lg overflow-hidden shrink-0 shadow-2xs flex items-center justify-center">
                  <img
                    src={previewThumbnail}
                    alt="Preview"
                    className="w-full h-full object-contain"
                  />
                </div>
              ) : (
                <div className="w-12 h-16 bg-white border border-slate-200 rounded-lg flex items-center justify-center shrink-0">
                  <FileText size={20} className="text-sky-500" />
                </div>
              )}

              <div className="flex-1 min-w-0">
                <p className="text-xs font-bold text-slate-800 truncate" title={selectedFile.name}>
                  {selectedFile.name}
                </p>
                <p className="text-[11px] text-slate-400 mt-0.5">
                  {(selectedFile.size / 1024).toFixed(1)} KB • {detectedPageCount} หน้า
                </p>
              </div>

              <button
                type="button"
                onClick={() => {
                  setSelectedFile(null);
                  setPreviewThumbnail(null);
                }}
                className="text-xs text-rose-500 hover:text-rose-700 font-bold px-2 py-1 rounded-lg hover:bg-rose-50 cursor-pointer"
              >
                เปลี่ยนไฟล์
              </button>
            </div>
          )}

          {/* Multiple Page Selection (If imported file is a multi-page PDF) */}
          {selectedFile && detectedPageCount > 1 && (
            <div className="p-3.5 bg-sky-50/60 border border-sky-100 rounded-2xl space-y-2">
              <label className="text-xs font-bold text-sky-950 flex items-center gap-1.5">
                <Layers size={13} className="text-sky-600" />
                <span>ไฟล์นี้มี {detectedPageCount} หน้า — เลือกหน้าที่ต้องการแทรก:</span>
              </label>

              <div className="flex items-center gap-3">
                <label className="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="radio"
                    name="pageRange"
                    checked={pageRangeMode === 'all'}
                    onChange={() => setPageRangeMode('all')}
                    className="text-sky-600"
                  />
                  <span>แทรกทุกหน้า ({detectedPageCount} หน้า)</span>
                </label>
                <label className="flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="radio"
                    name="pageRange"
                    checked={pageRangeMode === 'custom'}
                    onChange={() => setPageRangeMode('custom')}
                    className="text-sky-600"
                  />
                  <span>ระบุเฉพาะหน้า</span>
                </label>
              </div>

              {pageRangeMode === 'custom' && (
                <input
                  type="text"
                  value={customRangeStr}
                  onChange={e => setCustomRangeStr(e.target.value)}
                  placeholder={`เช่น 1, 3, 5-${detectedPageCount}`}
                  className="w-full text-xs px-3 py-1.5 bg-white border border-sky-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-sky-400"
                />
              )}
            </div>
          )}
        </div>

        {/* Footer Actions */}
        <div className="flex items-center justify-end gap-2.5 px-6 py-4 border-t border-slate-100 bg-slate-50/50">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-bold text-slate-600 hover:bg-slate-100 rounded-xl transition-colors cursor-pointer"
          >
            ยกเลิก
          </button>
          <button
            id="insert-modal-confirm-btn"
            type="button"
            disabled={!selectedFile || isProcessing}
            onClick={handleConfirm}
            className={`px-5 py-2 text-xs font-extrabold rounded-xl text-white shadow-md transition-all cursor-pointer flex items-center gap-1.5 disabled:opacity-40 disabled:cursor-not-allowed ${
              mode === 'insert' ? 'bg-sky-600 hover:bg-sky-700 shadow-sky-500/20' : 'bg-amber-600 hover:bg-amber-700 shadow-amber-500/20'
            }`}
          >
            {isProcessing ? (
              <>
                <RefreshCw size={13} className="animate-spin" />
                <span>กำลังประมวลผล...</span>
              </>
            ) : mode === 'insert' ? (
              <>
                <Plus size={14} />
                <span>แทรกหน้าใหม่</span>
              </>
            ) : (
              <>
                <RefreshCw size={14} />
                <span>แทนที่หน้าเดิม</span>
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
}
