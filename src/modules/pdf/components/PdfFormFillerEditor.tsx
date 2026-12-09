import React, { useState, useRef, useEffect } from 'react';
import { Document, Page, pdfjs } from 'react-pdf';
import 'react-pdf/dist/Page/AnnotationLayer.css';
import { 
  Type, Check, X, Calendar, PenTool, Hash, Copy, 
  RotateCcw, RotateCw, Trash2, Download, Eye, AlertTriangle, 
  CheckCircle2, ArrowLeft, ArrowRight, ZoomIn, ZoomOut,
  Sparkles, FileText, Lock, Plus, Minus, ChevronLeft,
  MousePointer, Stamp, EyeOff, Eraser, Search, Wand2, Loader2, FormInput
} from 'lucide-react';
import { 
  detectAcroForm, validateFormBeforeExport, exportFilledPdf,
  type FormEntry, type FormEntryType, type AcroFieldInfo, type ValidationIssue
} from '../services/pdfFormFillerCore';
import { findTextBoxesInPdf, removeScannedWatermarksAuto } from '../services/pdfToolsCore';
import { PdfCoordinateEngine, type NormalizedRect } from '../services/pdfCoordinateEngine';
import SignaturePad from './SignaturePad';

export type StudioEditorMode =
  | 'fill_form'
  | 'e_sign'
  | 'redact'
  | 'edit_pdf'
  | 'edit_scan'
  | 'retouch'
  | 'create_form';

interface PdfFormFillerEditorProps {
  file: File;
  onClose?: () => void;
  onBackToHub?: () => void;
  onDownload?: (blob: Blob, filename: string) => void;
  initialToolMode?: FormEntryType | 'select';
  editorTitle?: string;
  mode?: StudioEditorMode;
}

const COLOR_PRESETS = [
  { label: 'ดำ', rgb: { r: 0, g: 0, b: 0 }, hex: 'bg-black', textClass: 'text-black' },
  { label: 'น้ำเงิน', rgb: { r: 0.1, g: 0.3, b: 0.8 }, hex: 'bg-blue-700', textClass: 'text-blue-700' },
  { label: 'แดง', rgb: { r: 0.8, g: 0.1, b: 0.1 }, hex: 'bg-red-600', textClass: 'text-red-600' }
];

export default function PdfFormFillerEditor({
  file,
  onClose,
  onBackToHub,
  onDownload,
  initialToolMode = 'select',
  editorTitle,
  mode = 'fill_form'
}: PdfFormFillerEditorProps) {
  const [workingFile, setWorkingFile] = useState<File>(file);
  const [numPages, setNumPages] = useState<number>(1);
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [scale, setScale] = useState<number>(1.2);
  
  // Entries & History
  const [entries, setEntries] = useState<FormEntry[]>([]);
  const [history, setHistory] = useState<FormEntry[][]>([]);
  const [historyIndex, setHistoryIndex] = useState<number>(-1);
  const [selectedEntryId, setSelectedEntryId] = useState<string | null>(null);

  // Active Tool Mode ('select' for Pointer/Move, 'text' for freehand text, 'whiteout' for opaque eraser, etc.)
  const [activeTool, setActiveTool] = useState<FormEntryType | 'select'>(initialToolMode);
  const [activeFontSize, setActiveFontSize] = useState<number>(14);
  const [activeColor, setActiveColor] = useState<{ r: number; g: number; b: number }>({ r: 0, g: 0, b: 0 });
  const [showSignaturePad, setShowSignaturePad] = useState<boolean>(initialToolMode === 'signature');
  const stampFileInputRef = useRef<HTMLInputElement>(null);

  // Find & Replace State (for edit_pdf mode)
  const [findQuery, setFindQuery] = useState<string>('');
  const [replaceValue, setReplaceValue] = useState<string>('');
  const [findStatusMsg, setFindStatusMsg] = useState<string | null>(null);
  const [isFindingText, setIsFindingText] = useState<boolean>(false);

  // Auto-bleach Watermark State (for retouch mode)
  const [isAutoBleaching, setIsAutoBleaching] = useState<boolean>(false);
  const [retouchNotice, setRetouchNotice] = useState<string | null>(null);

  // AcroForm State
  const [hasAcroForm, setHasAcroForm] = useState<boolean>(false);
  const [acroFields, setAcroFields] = useState<AcroFieldInfo[]>([]);
  const [highlightAcroForm, setHighlightAcroForm] = useState<boolean>(true);
  const [acroValues, setAcroValues] = useState<Record<string, string | boolean>>({});

  // Pre-Export Preview & Validation Modal
  const [showPreviewModal, setShowPreviewModal] = useState<boolean>(false);
  const [validationIssues, setValidationIssues] = useState<ValidationIssue[]>([]);
  const [previewBlobUrl, setPreviewBlobUrl] = useState<string | null>(null);
  const [isExporting, setIsExporting] = useState<boolean>(false);
  const [exportMode, setExportMode] = useState<'flattened' | 'editable'>(
    mode === 'create_form' ? 'editable' : 'flattened'
  );

  // Dragging / Resizing State
  const pageContainerRef = useRef<HTMLDivElement>(null);
  const [dragState, setDragState] = useState<{
    id: string;
    mode: 'move' | 'resize';
    startX: number;
    startY: number;
    origNorm: NormalizedRect;
  } | null>(null);

  // Input Focus tracking
  const activeInputRef = useRef<HTMLInputElement>(null);

  // File ArrayBuffer cache
  const [fileBuffer, setFileBuffer] = useState<ArrayBuffer | null>(null);

  useEffect(() => {
    setWorkingFile(file);
    setEntries([]);
    setHistory([]);
    setHistoryIndex(-1);
    setSelectedEntryId(null);
    setFindStatusMsg(null);
    setRetouchNotice(null);
    setExportMode(mode === 'create_form' ? 'editable' : 'flattened');
  }, [file, mode]);

  useEffect(() => {
    workingFile.arrayBuffer().then(buf => {
      setFileBuffer(buf);
      detectAcroForm(buf).then(res => {
        setHasAcroForm(res.hasAcroForm);
        setAcroFields(res.fields);
        if (res.hasAcroForm && mode === 'fill_form') {
          setActiveTool('select');
        }
      });
    });
  }, [workingFile, mode]);

  // Record History Snapshot
  const pushHistory = (newEntries: FormEntry[]) => {
    const nextHistory = history.slice(0, historyIndex + 1);
    nextHistory.push(newEntries);
    if (nextHistory.length > 50) nextHistory.shift();
    setHistory(nextHistory);
    setHistoryIndex(nextHistory.length - 1);
    setEntries(newEntries);
  };

  const handleUndo = () => {
    if (historyIndex > 0) {
      setHistoryIndex(historyIndex - 1);
      setEntries(history[historyIndex - 1]);
      setSelectedEntryId(null);
    }
  };

  const handleRedo = () => {
    if (historyIndex < history.length - 1) {
      setHistoryIndex(historyIndex + 1);
      setEntries(history[historyIndex + 1]);
      setSelectedEntryId(null);
    }
  };

  // Keyboard Shortcuts (Undo, Redo, Duplicate, Delete, Tool Selection)
  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (document.activeElement?.tagName === 'INPUT' || document.activeElement?.tagName === 'TEXTAREA') return;

      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        if (e.shiftKey) handleRedo();
        else handleUndo();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'y') {
        e.preventDefault();
        handleRedo();
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'd') {
        e.preventDefault();
        duplicateSelected();
      } else if (e.key === 'Delete' || e.key === 'Backspace') {
        if (selectedEntryId) {
          e.preventDefault();
          deleteSelected();
        }
      } else if (e.key.toLowerCase() === 'v' || e.key === 'Escape') {
        setActiveTool('select');
      } else if (e.key.toLowerCase() === 't') {
        setActiveTool('text');
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [selectedEntryId, entries, historyIndex, history]);

  const deleteSelected = () => {
    if (!selectedEntryId) return;
    const next = entries.filter(e => e.id !== selectedEntryId);
    pushHistory(next);
    setSelectedEntryId(null);
  };

  const duplicateSelected = () => {
    if (!selectedEntryId) return;
    const item = entries.find(e => e.id === selectedEntryId);
    if (!item) return;

    const dup: FormEntry = {
      ...item,
      id: `form_op_${Math.random().toString(36).substring(2, 9)}`,
      norm: {
        ...item.norm,
        u: Math.min(0.9, item.norm.u + 0.02),
        v: Math.min(0.9, item.norm.v + 0.02),
      }
    };
    pushHistory([...entries, dup]);
    setSelectedEntryId(dup.id);
  };

  const updateItemFontSize = (id: string, delta: number) => {
    const item = entries.find(e => e.id === id);
    if (!item) return;
    const newSize = Math.max(8, Math.min(36, (item.fontSize || activeFontSize) + delta));
    setActiveFontSize(newSize);
    const updated = entries.map(e => e.id === id ? { ...e, fontSize: newSize } : e);
    pushHistory(updated);
  };

  const updateItemColor = (id: string, color: { r: number; g: number; b: number }) => {
    setActiveColor(color);
    const updated = entries.map(e => e.id === id ? { ...e, color } : e);
    pushHistory(updated);
  };

  // Handle Canvas Click to Place Object
  const handlePageClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (dragState) return;

    // If clicking inside native AcroForm annotation layer input, let user edit without dropping new elements
    if ((e.target as HTMLElement)?.closest('.annotationLayer')) {
      return;
    }

    // In Select / Pointer Mode: Deselect and do not create text
    if (activeTool === 'select') {
      setSelectedEntryId(null);
      return;
    }

    const rect = e.currentTarget.getBoundingClientRect();
    const clickX = e.clientX - rect.left;
    const clickY = e.clientY - rect.top;

    let defaultWidth = 140;
    let defaultHeight = 28;
    let defaultText = '';

    if (activeTool === 'text') {
      defaultText = '';
      defaultWidth = 160;
      defaultHeight = 28;
    } else if (activeTool === 'checkmark') {
      defaultText = '✓';
      defaultWidth = 24;
      defaultHeight = 24;
    } else if (activeTool === 'cross') {
      defaultText = '✗';
      defaultWidth = 24;
      defaultHeight = 24;
    } else if (activeTool === 'date') {
      const today = new Date();
      defaultText = `${today.getDate()}/${today.getMonth() + 1}/${today.getFullYear() + 543}`;
      defaultWidth = 120;
      defaultHeight = 26;
    } else if (activeTool === 'digits') {
      defaultText = '1234567890123';
      defaultWidth = 240;
      defaultHeight = 28;
    } else if (activeTool === 'signature') {
      setShowSignaturePad(true);
      return;
    } else if (activeTool === 'stamp') {
      stampFileInputRef.current?.click();
      return;
    } else if (activeTool === 'redact') {
      defaultText = '';
      defaultWidth = 150;
      defaultHeight = 26;
    } else if (activeTool === 'whiteout') {
      defaultText = '';
      defaultWidth = 160;
      defaultHeight = 28;
    }

    const norm = PdfCoordinateEngine.screenToNormalized(
      { x: clickX, y: clickY, width: defaultWidth, height: defaultHeight },
      rect.width,
      rect.height
    );

    const newEntry: FormEntry = {
      id: `form_op_${Math.random().toString(36).substring(2, 9)}`,
      page: currentPage,
      type: activeTool,
      norm,
      text: defaultText,
      fontSize: activeFontSize,
      color: activeColor,
    };

    pushHistory([...entries, newEntry]);
    setSelectedEntryId(newEntry.id);

    // Auto-focus the input after placement
    if (activeTool !== 'whiteout' && activeTool !== 'redact') {
      setTimeout(() => {
        if (activeInputRef.current) {
          activeInputRef.current.focus();
          if (defaultText) {
            activeInputRef.current.select();
          }
        }
      }, 50);
    }
  };

  // Real Find & Replace Handler for edit_pdf mode
  const handleFindAndReplace = async () => {
    if (!fileBuffer || !findQuery.trim()) {
      setFindStatusMsg('กรุณาพิมพ์คำที่ต้องการค้นหาในเอกสาร PDF');
      return;
    }
    setIsFindingText(true);
    setFindStatusMsg(null);
    try {
      const matches = await findTextBoxesInPdf(fileBuffer, pdfjs, findQuery);
      if (matches.length === 0) {
        setFindStatusMsg(`ไม่พบคำว่า "${findQuery}" ใน Text Layer ของเอกสาร (หากเป็นภาพสแกน ให้ใช้ปุ่ม ลบปิดสีขาว + พิมพ์ทับ)`);
        return;
      }

      const generated: FormEntry[] = [];
      for (const m of matches) {
        const repLen = replaceValue.trim().length;
        const estRepUw = repLen > 0 ? Math.min(0.88 - m.normRect.u, repLen * (m.fontSize * 0.00105) + 0.02) : 0;
        const whiteoutUw = Math.min(1 - m.normRect.u, Math.max(m.normRect.uw + 0.008, estRepUw));

        const whiteoutEntry: FormEntry = {
          id: `wo_${Math.random().toString(36).substring(2, 9)}`,
          page: m.pageNumber,
          type: 'whiteout',
          norm: {
            u: Math.max(0, m.normRect.u - 0.003),
            v: Math.max(0, m.normRect.v - 0.002),
            uw: whiteoutUw,
            vh: Math.min(1 - m.normRect.v, m.normRect.vh + 0.005),
          },
          text: '',
        };
        generated.push(whiteoutEntry);

        if (repLen > 0) {
          const textEntry: FormEntry = {
            id: `rep_${Math.random().toString(36).substring(2, 9)}`,
            page: m.pageNumber,
            type: 'text',
            norm: {
              u: m.normRect.u,
              v: m.normRect.v,
              uw: whiteoutUw,
              vh: Math.max(m.normRect.vh, 0.028),
            },
            text: replaceValue,
            fontSize: m.fontSize,
            color: activeColor,
          };
          generated.push(textEntry);
        }
      }

      pushHistory([...entries, ...generated]);
      setCurrentPage(matches[0].pageNumber);
      setActiveTool('select');
      setFindStatusMsg(
        replaceValue.trim().length > 0
          ? `พบและแทนที่ "${findQuery}" → "${replaceValue}" สำเร็จ ${matches.length} จุด (ลากปรับตำแหน่งหรือ Ctrl+Z ได้)`
          : `พบและกลบคำว่า "${findQuery}" ด้วยแถบขาวสำเร็จ ${matches.length} จุด`
      );
    } catch (err) {
      console.error(err);
      setFindStatusMsg('ไม่สามารถค้นหาข้อความในเอกสารฉบับนี้ได้');
    } finally {
      setIsFindingText(false);
    }
  };

  // 1-Click Auto-Bleach Faint Watermarks for retouch mode
  const handleAutoBleachWatermarks = async () => {
    setIsAutoBleaching(true);
    setRetouchNotice(null);
    try {
      const cleanedBytes = await removeScannedWatermarksAuto(workingFile, pdfjs, 192);
      const cleanedFile = new File(
        [cleanedBytes as any],
        workingFile.name,
        { type: 'application/pdf' }
      );
      setWorkingFile(cleanedFile);
      setRetouchNotice('ฟอกคราบลายน้ำจางและพื้นหลังสีอ่อนเรียบร้อยแล้ว! สามารถใช้ปุ่ม "ลบปิดสีขาว" เก็บรายละเอียดส่วนที่เหลือต่อได้ทันที');
    } catch (err) {
      console.error(err);
      setRetouchNotice('เกิดข้อผิดพลาดระหว่างฟอกคราบลายน้ำอัตโนมัติ กรุณาใช้เครื่องมือลบปิดสีขาวด้วยตนเอง');
    } finally {
      setIsAutoBleaching(false);
    }
  };

  // 1-Click Quick Standard Form Template for create_form mode
  const handleAddQuickFormTemplate = () => {
    const today = new Date();
    const templateEntries: FormEntry[] = [
      {
        id: `fld_name_${Math.random().toString(36).substring(2, 7)}`,
        page: currentPage,
        type: 'text',
        norm: { u: 0.12, v: 0.18, uw: 0.42, vh: 0.036 },
        text: '',
        fontSize: 13,
        color: { r: 0, g: 0, b: 0 },
      },
      {
        id: `fld_date_${Math.random().toString(36).substring(2, 7)}`,
        page: currentPage,
        type: 'date',
        norm: { u: 0.62, v: 0.18, uw: 0.24, vh: 0.036 },
        text: `${today.getDate()}/${today.getMonth() + 1}/${today.getFullYear() + 543}`,
        fontSize: 13,
        color: { r: 0, g: 0, b: 0 },
      },
      {
        id: `fld_chk_${Math.random().toString(36).substring(2, 7)}`,
        page: currentPage,
        type: 'checkmark',
        norm: { u: 0.12, v: 0.25, uw: 0.035, vh: 0.03 },
        text: '✓',
        fontSize: 16,
        color: { r: 0.1, g: 0.3, b: 0.8 },
      },
    ];
    pushHistory([...entries, ...templateEntries]);
    setSelectedEntryId(templateEntries[0].id);
    setActiveTool('select');
  };

  const handleSignatureConfirmed = (base64: string) => {
    setShowSignaturePad(false);
    const newEntry: FormEntry = {
      id: `sig_${Math.random().toString(36).substring(2, 9)}`,
      page: currentPage,
      type: 'signature',
      norm: { u: 0.35, v: 0.5, uw: 0.22, vh: 0.08 },
      imageBase64: base64,
    };
    pushHistory([...entries, newEntry]);
    setSelectedEntryId(newEntry.id);
  };

  const handleStampUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      const stampFile = e.target.files[0];
      const reader = new FileReader();
      reader.onload = (event) => {
        const base64 = event.target?.result as string;
        if (base64) {
          const newEntry: FormEntry = {
            id: `stamp_${Math.random().toString(36).substring(2, 9)}`,
            page: currentPage,
            type: 'stamp',
            norm: { u: 0.35, v: 0.45, uw: 0.22, vh: 0.12 },
            imageBase64: base64,
          };
          pushHistory([...entries, newEntry]);
          setSelectedEntryId(newEntry.id);
        }
      };
      reader.readAsDataURL(stampFile);
      e.target.value = '';
    }
  };

  // Mouse Drag / Resize logic
  const handleMouseDown = (e: React.MouseEvent, id: string, mode: 'move' | 'resize') => {
    e.stopPropagation();
    setSelectedEntryId(id);
    const item = entries.find(entry => entry.id === id);
    if (!item) return;

    setDragState({
      id,
      mode,
      startX: e.clientX,
      startY: e.clientY,
      origNorm: { ...item.norm }
    });
  };

  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      if (!dragState || !pageContainerRef.current) return;
      const rect = pageContainerRef.current.getBoundingClientRect();
      const deltaX = (e.clientX - dragState.startX) / rect.width;
      const deltaY = (e.clientY - dragState.startY) / rect.height;

      setEntries(prev => prev.map(item => {
        if (item.id !== dragState.id) return item;
        if (dragState.mode === 'move') {
          return {
            ...item,
            norm: {
              ...item.norm,
              u: Math.max(0, Math.min(1 - item.norm.uw, dragState.origNorm.u + deltaX)),
              v: Math.max(0, Math.min(1 - item.norm.vh, dragState.origNorm.v + deltaY)),
            }
          };
        } else {
          return {
            ...item,
            norm: {
              ...item.norm,
              uw: Math.max(0.02, Math.min(1 - item.norm.u, dragState.origNorm.uw + deltaX)),
              vh: Math.max(0.015, Math.min(1 - item.norm.v, dragState.origNorm.vh + deltaY)),
            }
          };
        }
      }));
    };

    const handleMouseUp = () => {
      if (dragState) {
        pushHistory(entries);
        setDragState(null);
      }
    };

    if (dragState) {
      window.addEventListener('mousemove', handleMouseMove);
      window.addEventListener('mouseup', handleMouseUp);
    }
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, [dragState, entries]);

  // Handle Dynamic Width Auto-Expansion on text change
  const handleTextChange = (id: string, text: string) => {
    if (!pageContainerRef.current) return;
    const rect = pageContainerRef.current.getBoundingClientRect();

    setEntries(prev => prev.map(ent => {
      if (ent.id !== id) return ent;

      const fs = ent.fontSize || activeFontSize;
      const estWidthPx = Math.max(120, (text.length + 2) * (fs * 0.65) * scale);
      const estUw = Math.min(0.95 - ent.norm.u, estWidthPx / rect.width);
      const newUw = Math.max(ent.norm.uw, estUw);

      return {
        ...ent,
        text,
        norm: {
          ...ent.norm,
          uw: newUw
        }
      };
    }));
  };

  // Extract all current values directly from DOM annotation layer + state
  const getLatestAcroValues = () => {
    const values: Record<string, any> = { ...acroValues };
    if (pageContainerRef.current) {
      const inputs = pageContainerRef.current.querySelectorAll('.annotationLayer input, .annotationLayer textarea, .annotationLayer select');
      inputs.forEach(el => {
        const input = el as HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement;
        const name = input.name || input.getAttribute('name') || input.id;
        if (!name) return;
        if (input.type === 'checkbox') {
          values[name] = (input as HTMLInputElement).checked;
        } else {
          values[name] = input.value;
        }
      });
    }
    return values;
  };

  // Capture AcroForm inputs directly from annotation layer
  const handleAnnotationInput = (e: React.FormEvent<HTMLDivElement>) => {
    const target = e.target as HTMLInputElement | HTMLTextAreaElement;
    if (!target || !target.name) return;
    const name = target.name;
    const val = target.type === 'checkbox' ? (target as HTMLInputElement).checked : target.value;
    setAcroValues(prev => ({ ...prev, [name]: val }));
  };

  // Handle Pre-Export Validation & Trigger Preview Modal
  const handleOpenPreview = async () => {
    if (!fileBuffer) return;
    setIsExporting(true);

    try {
      const latestAcro = getLatestAcroValues();
      setAcroValues(latestAcro);

      const validation = validateFormBeforeExport(entries, numPages);
      setValidationIssues(validation.issues);

      const effectivePreviewMode =
        mode === 'redact' || mode === 'e_sign' || mode === 'retouch' || mode === 'edit_pdf' || mode === 'edit_scan'
          ? 'flattened'
          : exportMode;

      const exportedBytes = await exportFilledPdf(fileBuffer, entries, {
        mode: effectivePreviewMode,
        acroValues: latestAcro
      });
      const blob = new Blob([exportedBytes as any], { type: 'application/pdf' });
      if (previewBlobUrl) URL.revokeObjectURL(previewBlobUrl);
      const newUrl = URL.createObjectURL(blob);
      setPreviewBlobUrl(newUrl);

      setShowPreviewModal(true);
    } catch (err) {
      console.error(err);
      alert('เกิดข้อผิดพลาดในการประมวลผล PDF');
    } finally {
      setIsExporting(false);
    }
  };

  const handleChangeExportMode = async (mode: 'flattened' | 'editable') => {
    setExportMode(mode);
    if (!fileBuffer) return;
    try {
      const latestAcro = getLatestAcroValues();
      const exportedBytes = await exportFilledPdf(fileBuffer, entries, {
        mode,
        acroValues: latestAcro
      });
      const blob = new Blob([exportedBytes as any], { type: 'application/pdf' });
      if (previewBlobUrl) URL.revokeObjectURL(previewBlobUrl);
      const newUrl = URL.createObjectURL(blob);
      setPreviewBlobUrl(newUrl);
    } catch (err) {
      console.error('Failed to update preview for mode:', mode, err);
    }
  };

  const handleConfirmDownload = async () => {
    if (!fileBuffer) return;
    setIsExporting(true);
    try {
      const latestAcro = getLatestAcroValues();
      setAcroValues(latestAcro);

      const effectiveExportMode =
        mode === 'redact' || mode === 'e_sign' || mode === 'retouch' || mode === 'edit_pdf' || mode === 'edit_scan'
          ? 'flattened'
          : exportMode;

      const exportedBytes = await exportFilledPdf(fileBuffer, entries, {
        mode: effectiveExportMode,
        acroValues: latestAcro
      });
      const blob = new Blob([exportedBytes as any], { type: 'application/pdf' });
      const baseName = file.name.replace(/\.[^/.]+$/, '');
      const filename =
        mode === 'redact'
          ? `redacted_${baseName}.pdf`
          : mode === 'e_sign'
          ? `signed_${baseName}.pdf`
          : mode === 'edit_pdf'
          ? `edited_${baseName}.pdf`
          : mode === 'edit_scan'
          ? `edited_scan_${baseName}.pdf`
          : mode === 'retouch'
          ? `retouched_${baseName}.pdf`
          : mode === 'create_form'
          ? `interactive_form_${baseName}.pdf`
          : `filled_${effectiveExportMode}_${file.name}`;
      
      if (onDownload) {
        onDownload(blob, filename);
      } else {
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      }
      setShowPreviewModal(false);
    } catch (err) {
      console.error(err);
      alert('ดาวน์โหลดไม่สำเร็จ');
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div className="flex flex-col h-full bg-slate-100 select-none">
      {/* Dynamic CSS for crisp rendering & AcroForm blue field highlight */}
      <style>{`
        .react-pdf__Page__canvas {
          display: block;
        }
        /* AcroForm Digital Field Highlight (Matches Image 2) */
        .annotationLayer .textWidgetAnnotation input,
        .annotationLayer .textWidgetAnnotation textarea {
          background-color: rgba(224, 236, 255, 0.7) !important;
          border: 1px solid rgba(147, 197, 253, 0.85) !important;
          color: #0f172a !important;
          font-family: inherit !important;
          font-size: 13px !important;
          border-radius: 2px !important;
          outline: none !important;
          box-sizing: border-box !important;
          transition: all 0.12s ease !important;
        }
        .annotationLayer .textWidgetAnnotation input:focus,
        .annotationLayer .textWidgetAnnotation textarea:focus {
          background-color: #ffffff !important;
          border: 1.5px solid #2563eb !important;
          box-shadow: 0 0 0 2px rgba(37, 99, 235, 0.25) !important;
        }
        .annotationLayer .buttonWidgetAnnotation.checkBox input {
          background-color: rgba(224, 236, 255, 0.7) !important;
          border: 1.5px solid rgba(147, 197, 253, 0.9) !important;
          border-radius: 2px !important;
          cursor: pointer !important;
        }
      `}</style>

      {/* Sleek Studio Header (Single Row, No Wrapping, Optimized for 1280x800) */}
      <header className="bg-white border-b border-slate-200 px-3 md:px-4 py-2 flex items-center justify-between gap-2 shadow-sm z-30 shrink-0 select-none w-full max-w-full overflow-hidden">
        
        {/* Left: Back Button & File Info */}
        <div className="flex items-center gap-1.5 shrink-0 max-w-[200px] sm:max-w-[240px]">
          {onBackToHub && (
            <button
              type="button"
              onClick={onBackToHub}
              className="flex items-center gap-1 text-xs font-bold px-2 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 transition cursor-pointer shrink-0"
              title="ย้อนกลับไปคลังเครื่องมือ PDF ทั้งหมด"
            >
              <ArrowLeft size={13} />
              <span className="hidden md:inline">คลังเครื่องมือ</span>
            </button>
          )}
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              className="flex items-center gap-1 text-xs font-semibold px-2 py-1.5 rounded-xl border border-slate-200 hover:bg-slate-50 text-slate-700 transition cursor-pointer shrink-0"
              title="ปิดหรือเปลี่ยนไฟล์"
            >
              <ChevronLeft size={14} />
              <span className="hidden sm:inline">เปลี่ยนไฟล์</span>
            </button>
          )}
          <div className="flex items-center gap-1.5 min-w-0">
            <span className="w-2 h-2 rounded-full bg-emerald-500 shrink-0" />
            <div className="truncate">
              {editorTitle && <span className="text-[10px] text-indigo-600 font-extrabold block truncate leading-none mb-0.5">{editorTitle}</span>}
              <span className="text-xs font-bold text-slate-800 truncate block leading-tight" title={file.name}>
                {file.name}
              </span>
            </div>
          </div>
        </div>

        {/* Center: Tool Palette & Navigation Controls */}
        <div className="flex items-center gap-1.5 shrink-0">
          {/* Tool Selector Pill */}
          <div className="flex items-center gap-0.5 bg-slate-100 p-1 rounded-xl border border-slate-200 shrink-0">
            {/* 1. Pointer / Move / Select Tool (V) */}
            <button
              type="button"
              onClick={() => setActiveTool('select')}
              className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition shrink-0 ${
                activeTool === 'select' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
              }`}
              title="เมาส์ / เลือกขยับข้อความและวัตถุ (กด V หรือ Esc)"
            >
              <MousePointer size={13} />
              <span className="hidden 2xl:inline">เมาส์</span>
            </button>

            {/* PRIORITY TOOL FOR REDACT MODE */}
            {mode === 'redact' && (
              <button
                type="button"
                onClick={() => setActiveTool('redact')}
                className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-extrabold transition cursor-pointer shrink-0 ${
                  activeTool === 'redact' ? 'bg-slate-900 text-amber-300 ring-2 ring-amber-400 shadow-sm' : 'bg-slate-800 text-white hover:bg-slate-900'
                }`}
                title="คลิกวางแถบดำเซ็นเซอร์ปิดข้อมูลส่วนบุคคล PDPA"
              >
                <EyeOff size={14} className="text-amber-400" />
                <span>คาดดำ (PDPA)</span>
              </button>
            )}

            {/* PRIORITY TOOL FOR EDIT PDF / EDIT SCAN / RETOUCH MODES: WHITEOUT ERASER */}
            {(mode === 'edit_pdf' || mode === 'edit_scan' || mode === 'retouch') && (
              <button
                type="button"
                onClick={() => setActiveTool('whiteout')}
                className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-extrabold transition cursor-pointer shrink-0 ${
                  activeTool === 'whiteout'
                    ? 'bg-sky-600 text-white ring-2 ring-sky-300 shadow-sm'
                    : 'bg-sky-50 text-sky-800 border border-sky-200 hover:bg-sky-100'
                }`}
                title="วางแผ่นสีขาวกลบข้อความเก่าหรือคราบลายน้ำ (Whiteout)"
              >
                <Eraser size={13} />
                <span>ลบปิดสีขาว</span>
              </button>
            )}

            {/* PRIORITY TOOLS FOR E-SIGN MODE */}
            {mode === 'e_sign' && (
              <>
                <button
                  type="button"
                  onClick={() => setShowSignaturePad(true)}
                  className={`flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-bold transition cursor-pointer shrink-0 ${
                    activeTool === 'signature' ? 'bg-indigo-600 text-white shadow-sm' : 'bg-indigo-50 text-indigo-700 hover:bg-indigo-100'
                  }`}
                  title="วาดลายเซ็นดิจิทัล"
                >
                  <PenTool size={13} />
                  <span>ลายเซ็น</span>
                </button>
                <button
                  type="button"
                  onClick={() => stampFileInputRef.current?.click()}
                  className="flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold text-rose-700 hover:bg-white transition cursor-pointer shrink-0"
                  title="อัปโหลดและวางรูปตรายางบริษัท (PNG ใส / JPG)"
                >
                  <Stamp size={13} className="text-rose-500" />
                  <span className="hidden sm:inline">ตรายาง</span>
                </button>
              </>
            )}

            {/* 2. Text Tool (T) */}
            <button
              type="button"
              onClick={() => setActiveTool('text')}
              className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition shrink-0 ${
                activeTool === 'text' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
              }`}
              title="คลิกบนเอกสารเพื่อพิมพ์ข้อความ (กด T)"
            >
              <Type size={13} />
              <span className="hidden sm:inline">พิมพ์</span>
            </button>

            {/* 3. Checkmark */}
            <button
              type="button"
              onClick={() => setActiveTool('checkmark')}
              className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition shrink-0 ${
                activeTool === 'checkmark' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
              }`}
              title="คลิกเพื่อวางเครื่องหมายติ๊กถูก"
            >
              <Check size={13} />
              <span className="hidden 2xl:inline">ติ๊กถูก</span>
            </button>

            {/* 4. Cross */}
            <button
              type="button"
              onClick={() => setActiveTool('cross')}
              className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition shrink-0 ${
                activeTool === 'cross' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
              }`}
              title="คลิกเพื่อวางเครื่องหมายกากบาท"
            >
              <X size={13} />
              <span className="hidden 2xl:inline">กากบาท</span>
            </button>

            {/* 5. Date */}
            <button
              type="button"
              onClick={() => setActiveTool('date')}
              className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition shrink-0 ${
                activeTool === 'date' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
              }`}
              title="คลิกเพื่อวางวันที่ปัจจุบัน"
            >
              <Calendar size={13} />
              <span className="hidden 2xl:inline">วันที่</span>
            </button>

            {/* 6. 13 Digits */}
            <button
              type="button"
              onClick={() => setActiveTool('digits')}
              className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition shrink-0 ${
                activeTool === 'digits' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
              }`}
              title="ช่องใส่เลขบัตรประชาชน 13 หลัก"
            >
              <Hash size={13} />
              <span className="hidden 2xl:inline">13 หลัก</span>
            </button>

            {/* Non-e_sign Signature & Stamp */}
            {mode !== 'e_sign' && (
              <>
                <button
                  type="button"
                  onClick={() => setShowSignaturePad(true)}
                  className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer shrink-0 ${
                    activeTool === 'signature' ? 'bg-indigo-600 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
                  }`}
                  title="วาดลายเซ็นดิจิทัล"
                >
                  <PenTool size={13} />
                  <span className="hidden 2xl:inline">ลายเซ็น</span>
                </button>
                <input
                  ref={stampFileInputRef}
                  type="file"
                  accept="image/png,image/jpeg,image/webp"
                  className="hidden"
                  onChange={handleStampUpload}
                />
                <button
                  type="button"
                  onClick={() => stampFileInputRef.current?.click()}
                  className="flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold text-slate-700 hover:bg-white transition cursor-pointer shrink-0"
                  title="อัปโหลดและวางรูปตรายางบริษัท (PNG ใส / JPG)"
                >
                  <Stamp size={13} className="text-rose-500" />
                  <span className="hidden 2xl:inline">ตรายาง</span>
                </button>
              </>
            )}

            {/* Redact for Non-redact mode */}
            {mode !== 'redact' && (
              <button
                type="button"
                onClick={() => setActiveTool('redact')}
                className={`flex items-center gap-1 px-2 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer shrink-0 ${
                  activeTool === 'redact' ? 'bg-slate-900 text-white shadow-sm' : 'text-slate-700 hover:bg-white'
                }`}
                title="คลิกวางแถบดำเซ็นเซอร์ปิดข้อมูลส่วนบุคคล PDPA"
              >
                <EyeOff size={13} className={activeTool === 'redact' ? 'text-white' : 'text-slate-800'} />
                <span className="hidden 2xl:inline">คาดดำ</span>
              </button>
            )}
          </div>

          {/* Page Navigator */}
          <div className="flex items-center gap-0.5 bg-white border border-slate-200 rounded-xl px-1.5 py-1 shrink-0 text-xs">
            <button
              type="button"
              disabled={currentPage <= 1}
              onClick={() => setCurrentPage(p => Math.max(1, p - 1))}
              className="p-1 rounded hover:bg-slate-100 disabled:opacity-30 text-slate-600"
              title="หน้าก่อนหน้า"
            >
              <ArrowLeft size={12} />
            </button>
            <span className="font-semibold text-slate-700 px-1 text-[11px] whitespace-nowrap">
              {currentPage}/{numPages}
            </span>
            <button
              type="button"
              disabled={currentPage >= numPages}
              onClick={() => setCurrentPage(p => Math.min(numPages, p + 1))}
              className="p-1 rounded hover:bg-slate-100 disabled:opacity-30 text-slate-600"
              title="หน้าถัดไป"
            >
              <ArrowRight size={12} />
            </button>
          </div>

          {/* Zoom Controls */}
          <div className="flex items-center gap-0.5 bg-white border border-slate-200 rounded-xl px-1.5 py-1 shrink-0 text-xs">
            <button
              type="button"
              onClick={() => setScale(s => Math.max(0.8, s - 0.2))}
              className="p-1 rounded hover:bg-slate-100 text-slate-600"
              title="ย่อขนาด"
            >
              <ZoomOut size={12} />
            </button>
            <span className="font-semibold text-slate-700 w-9 text-center text-[11px] whitespace-nowrap">
              {Math.round(scale * 100)}%
            </span>
            <button
              type="button"
              onClick={() => setScale(s => Math.min(2.5, s + 0.2))}
              className="p-1 rounded hover:bg-slate-100 text-slate-600"
              title="ขยายขนาด"
            >
              <ZoomIn size={13} />
            </button>
          </div>
        </div>

        {/* Right: History & Export */}
        <div className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            onClick={handleUndo}
            disabled={historyIndex <= 0}
            title="เลิกทำ (Ctrl+Z)"
            className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-30 text-slate-600"
          >
            <RotateCcw size={14} />
          </button>
          <button
            type="button"
            onClick={handleRedo}
            disabled={historyIndex >= history.length - 1}
            title="ทำซ้ำ (Ctrl+Y)"
            className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-30 text-slate-600"
          >
            <RotateCw size={14} />
          </button>

          {/* Acroform Highlight Toggle (When PDF contains digital fields like WHT 50 Tavi) */}
          {hasAcroForm && (
            <button
              type="button"
              onClick={() => setHighlightAcroForm(prev => !prev)}
              className={`flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl border text-xs font-semibold transition ${
                highlightAcroForm
                  ? 'bg-blue-50 border-blue-300 text-blue-700 shadow-sm'
                  : 'bg-white border-slate-200 text-slate-500 hover:bg-slate-50'
              }`}
              title="เปิด/ปิดไฮไลท์ช่องกรอกฟอร์มดิจิทัล"
            >
              <Sparkles size={13} className="text-blue-600" />
              <span>ช่องฟอร์ม ({acroFields.length})</span>
            </button>
          )}

          {/* Primary Action Button */}
          <button
            type="button"
            onClick={handleOpenPreview}
            disabled={isExporting}
            className="flex items-center gap-1.5 px-3.5 py-1.5 bg-emerald-600 hover:bg-emerald-700 text-white rounded-xl text-xs font-bold shadow-sm transition active:scale-95"
            title="ตรวจสอบความถูกต้องและส่งออก PDF"
          >
            <Eye size={14} />
            <span>ตรวจสอบ & ส่งออก</span>
          </button>
        </div>
      </header>

      {/* Mode-Specific Contextual Action Bar (Slim, Zero Overflow on 1280px) */}
      {mode === 'edit_pdf' && (
        <div className="bg-indigo-50/90 border-b border-indigo-200 px-3 md:px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-xs shrink-0">
          <div className="flex flex-wrap items-center gap-2">
            <span className="font-bold text-indigo-800 flex items-center gap-1 shrink-0">
              <Search size={13} /> ค้นหา & แทนที่ข้อความจริง:
            </span>
            <input
              type="text"
              value={findQuery}
              onChange={(e) => setFindQuery(e.target.value)}
              placeholder="คำเดิมใน PDF (เช่น Invoice)"
              className="px-2.5 py-1 bg-white border border-indigo-200 rounded-lg text-xs text-slate-800 w-44 focus:outline-none focus:ring-2 focus:ring-indigo-400"
            />
            <span className="text-slate-400 font-bold">→</span>
            <input
              type="text"
              value={replaceValue}
              onChange={(e) => setReplaceValue(e.target.value)}
              placeholder="คำใหม่ที่ต้องการแทนที่"
              className="px-2.5 py-1 bg-white border border-indigo-200 rounded-lg text-xs text-slate-800 w-48 focus:outline-none focus:ring-2 focus:ring-indigo-400"
            />
            <button
              type="button"
              onClick={handleFindAndReplace}
              disabled={isFindingText}
              className="px-3 py-1 bg-indigo-600 hover:bg-indigo-700 text-white rounded-lg text-xs font-bold shadow-xs transition flex items-center gap-1 cursor-pointer disabled:opacity-50"
            >
              {isFindingText ? <Loader2 size={12} className="animate-spin" /> : <Search size={12} />}
              <span>ค้นหา & แทนที่</span>
            </button>
          </div>
          {findStatusMsg && (
            <span className="text-[11px] font-semibold text-indigo-900 bg-white/80 px-2.5 py-0.5 rounded-lg border border-indigo-200">
              {findStatusMsg}
            </span>
          )}
        </div>
      )}

      {mode === 'edit_scan' && (
        <div className="bg-sky-50 border-b border-sky-200 px-3 md:px-4 py-1.5 flex items-center justify-between gap-2 text-[11px] text-sky-900 shrink-0">
          <span className="font-semibold">
            💡 โหมดแก้ไขเอกสารสแกน: 1) กด <b>ลบปิดสีขาว</b> แล้วคลิกกลบข้อความเก่าบนภาพสแกน → 2) กด <b>พิมพ์</b> เพื่อวางข้อความใหม่ทับลงตำแหน่งเดิม → 3) กด <b>ตรวจสอบ & ส่งออก</b>
          </span>
        </div>
      )}

      {mode === 'retouch' && (
        <div className="bg-amber-50/90 border-b border-amber-200 px-3 md:px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-xs shrink-0">
          <div className="flex items-center gap-2.5">
            <button
              type="button"
              onClick={handleAutoBleachWatermarks}
              disabled={isAutoBleaching}
              className="px-3 py-1 bg-amber-600 hover:bg-amber-700 text-white rounded-lg text-xs font-bold shadow-xs transition flex items-center gap-1.5 cursor-pointer disabled:opacity-50"
            >
              {isAutoBleaching ? <Loader2 size={13} className="animate-spin" /> : <Wand2 size={13} />}
              <span>✨ ฟอกคราบลายน้ำจางอัตโนมัติ (ทั้งไฟล์)</span>
            </button>
            <span className="text-[11px] text-amber-900 font-medium">
              หรือใช้ปุ่ม <b>ลบปิดสีขาว</b> คลิกแปะกลบจุดที่ต้องการลบเฉพาะตำแหน่งได้เลย
            </span>
          </div>
          {retouchNotice && (
            <span className="text-[11px] font-bold text-emerald-800 bg-emerald-50 px-2.5 py-0.5 rounded-lg border border-emerald-200">
              ✓ {retouchNotice}
            </span>
          )}
        </div>
      )}

      {mode === 'create_form' && (
        <div className="bg-violet-50 border-b border-violet-200 px-3 md:px-4 py-1.5 flex flex-wrap items-center justify-between gap-2 text-xs shrink-0">
          <div className="flex items-center gap-2 text-violet-900">
            <FormInput size={14} className="text-violet-600 shrink-0" />
            <span className="text-[11px] font-semibold">
              โหมดสร้างแบบฟอร์มกรอกได้ (AcroForm): คลิก <b>พิมพ์</b> / <b>ติ๊กถูก</b> / <b>วันที่</b> แล้ววางลงบนกระดาษ ผู้รับจะสามารถเปิดกรอกใน Adobe Reader ได้จริง!
            </span>
          </div>
          <button
            type="button"
            onClick={handleAddQuickFormTemplate}
            className="px-3 py-1 bg-violet-600 hover:bg-violet-700 text-white rounded-lg text-[11px] font-bold shadow-xs transition cursor-pointer shrink-0"
          >
            + วางชุดฟอร์มมาตรฐาน (ชื่อ / วันที่ / ช่องติ๊กถูก)
          </button>
        </div>
      )}

      {/* Main Canvas Scroll Area */}
      <div 
        className="flex-1 overflow-auto p-6 md:p-8 flex flex-col items-center justify-start bg-slate-100"
        onClick={() => setSelectedEntryId(null)}
      >
        {/* PDF Document Canvas */}
        <div 
          ref={pageContainerRef}
          onClick={handlePageClick}
          onInput={handleAnnotationInput}
          className={`relative shadow-xl rounded-sm border border-slate-300 bg-white overflow-visible ${
            activeTool === 'select' ? 'cursor-default' : 'cursor-text'
          }`}
        >
          <Document
            file={workingFile}
            onLoadSuccess={({ numPages }) => setNumPages(numPages)}
            loading={<div className="p-12 text-slate-400 font-medium">กำลังโหลดหน้าเอกสาร PDF...</div>}
          >
            <Page
              pageNumber={currentPage}
              scale={scale}
              devicePixelRatio={Math.max(typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1, 2)}
              renderAnnotationLayer={hasAcroForm && highlightAcroForm}
              renderForms={hasAcroForm && highlightAcroForm}
              renderTextLayer={false}
            />
          </Document>

          {/* Placed Items Overlay on Current Page (Whiteout rendered below Text/Stamps) */}
          {[...entries]
            .filter(e => e.page === currentPage)
            .sort((a, b) => (a.type === 'whiteout' ? 0 : 1) - (b.type === 'whiteout' ? 0 : 1))
            .map(item => {
              const isSelected = item.id === selectedEntryId;
              const rgbStr = item.color 
                ? `rgb(${Math.round(item.color.r * 255)}, ${Math.round(item.color.g * 255)}, ${Math.round(item.color.b * 255)})`
                : 'rgb(0,0,0)';

              return (
                <div
                  key={item.id}
                  onClick={(e) => {
                    e.stopPropagation();
                    setSelectedEntryId(item.id);
                  }}
                  onMouseDown={(e) => handleMouseDown(e, item.id, 'move')}
                  style={{
                    position: 'absolute',
                    left: `${item.norm.u * 100}%`,
                    top: `${item.norm.v * 100}%`,
                    width: `${item.norm.uw * 100}%`,
                    height: `${item.norm.vh * 100}%`,
                    color: rgbStr,
                    zIndex: item.type === 'whiteout' ? 10 : isSelected ? 30 : 20,
                  }}
                  className={`group select-none cursor-move transition-all ${
                    isSelected 
                      ? 'ring-1 ring-blue-500 bg-blue-50/15 shadow-sm rounded-sm' 
                      : 'hover:ring-1 hover:ring-blue-300/60 rounded-sm'
                  }`}
                >
                  {/* Floating Contextual Toolbar (Appears Directly Above Selected Object) */}
                  {isSelected && (
                    <div 
                      className="absolute -top-10 left-0 z-50 bg-white shadow-lg border border-slate-200 rounded-xl px-2 py-1 flex items-center gap-1.5 select-none animate-in fade-in zoom-in-95 duration-150"
                      onClick={(e) => e.stopPropagation()}
                      onMouseDown={(e) => e.stopPropagation()}
                    >
                      {/* Font Size Adjusters */}
                      {item.type !== 'signature' && item.type !== 'checkmark' && item.type !== 'cross' && item.type !== 'whiteout' && item.type !== 'redact' && (
                        <>
                          <div className="flex items-center gap-1 bg-slate-50 px-1.5 py-0.5 rounded-lg border border-slate-200">
                            <button
                              type="button"
                              onClick={() => updateItemFontSize(item.id, -1)}
                              className="p-0.5 hover:bg-slate-200 rounded text-slate-600 transition"
                              title="ลดขนาดตัวอักษร"
                            >
                              <Minus size={11} />
                            </button>
                            <span className="text-[11px] font-bold text-slate-700 min-w-[24px] text-center">
                              {item.fontSize || activeFontSize}
                            </span>
                            <button
                              type="button"
                              onClick={() => updateItemFontSize(item.id, 1)}
                              className="p-0.5 hover:bg-slate-200 rounded text-slate-600 transition"
                              title="เพิ่มขนาดตัวอักษร"
                            >
                              <Plus size={11} />
                            </button>
                          </div>
                          <div className="w-px h-3.5 bg-slate-200" />
                        </>
                      )}

                      {/* Color Presets */}
                      {item.type !== 'whiteout' && item.type !== 'redact' && (
                        <>
                          <div className="flex items-center gap-1">
                            {COLOR_PRESETS.map((cp) => {
                              const isCurrentColor = item.color 
                                && Math.abs(item.color.r - cp.rgb.r) < 0.05 
                                && Math.abs(item.color.g - cp.rgb.g) < 0.05 
                                && Math.abs(item.color.b - cp.rgb.b) < 0.05;

                              return (
                                <button
                                  key={cp.label}
                                  type="button"
                                  onClick={() => updateItemColor(item.id, cp.rgb)}
                                  title={`สี${cp.label}`}
                                  className={`w-3.5 h-3.5 rounded-full ${cp.hex} transition ${
                                    isCurrentColor 
                                      ? 'ring-2 ring-indigo-500 ring-offset-1 scale-110' 
                                      : 'opacity-70 hover:opacity-100 hover:scale-105'
                                  }`}
                                />
                              );
                            })}
                          </div>
                          <div className="w-px h-3.5 bg-slate-200" />
                        </>
                      )}

                      {/* Duplicate Button */}
                      <button
                        type="button"
                        onClick={duplicateSelected}
                        title="คัดลอก (Ctrl+D)"
                        className="p-1 hover:bg-slate-100 rounded text-slate-600 transition"
                      >
                        <Copy size={12} />
                      </button>

                      {/* Delete Button */}
                      <button
                        type="button"
                        onClick={deleteSelected}
                        title="ลบ (Delete)"
                        className="p-1 hover:bg-red-50 hover:text-red-600 rounded text-slate-600 transition"
                      >
                        <Trash2 size={12} />
                      </button>
                    </div>
                  )}

                  {/* Render Object Content by Type */}
                  {item.type === 'signature' || item.type === 'stamp' ? (
                    item.imageBase64 ? (
                      <img
                        src={item.imageBase64}
                        alt={item.type === 'stamp' ? 'Stamp' : 'Signature'}
                        className="w-full h-full object-contain pointer-events-none"
                      />
                    ) : (
                      <div className="w-full h-full border border-dashed border-slate-400 flex items-center justify-center text-xs text-slate-400">
                        {item.type === 'stamp' ? 'ตรายาง' : 'ลายเซ็น'}
                      </div>
                    )
                  ) : item.type === 'whiteout' ? (
                    <div className="w-full h-full bg-white border border-dashed border-sky-300/75 rounded-[1px]" title="แผ่นสีขาวกลบข้อความ (Whiteout)" />
                  ) : item.type === 'redact' ? (
                    <div className="w-full h-full bg-black flex items-center justify-center select-none shadow-sm rounded-[1px] relative overflow-hidden">
                      <span className="text-[9px] font-mono tracking-wider font-extrabold text-white/50 uppercase pointer-events-none select-none">
                        ⬛ REDACTED
                      </span>
                    </div>
                  ) : item.type === 'checkmark' ? (
                    <div 
                      className={`w-full h-full flex items-center justify-center font-bold select-none leading-none ${mode === 'create_form' ? 'bg-indigo-50/80 border border-indigo-400 rounded-[2px]' : ''}`}
                      style={{ 
                        fontSize: `${(item.fontSize || 18) * scale}px`,
                        color: rgbStr 
                      }}
                    >
                      ✓
                    </div>
                  ) : item.type === 'cross' ? (
                    <div 
                      className="w-full h-full flex items-center justify-center font-bold select-none leading-none"
                      style={{ 
                        fontSize: `${(item.fontSize || 18) * scale}px`,
                        color: rgbStr 
                      }}
                    >
                      ✗
                    </div>
                  ) : item.type === 'digits' ? (
                    <div 
                      className={`w-full h-full flex items-center font-mono tracking-widest px-1 overflow-hidden ${mode === 'create_form' ? 'bg-indigo-50/75 border border-dashed border-indigo-400 rounded-[2px]' : ''}`}
                      style={{ fontSize: `${(item.fontSize || 14) * scale}px` }}
                    >
                      <input
                        type="text"
                        ref={isSelected ? activeInputRef : undefined}
                        value={item.text || ''}
                        placeholder="เลข 13 หลัก"
                        onChange={(e) => handleTextChange(item.id, e.target.value)}
                        className="w-full h-full bg-transparent outline-none font-mono placeholder:text-slate-300"
                        style={{ color: rgbStr, letterSpacing: '0.35em' }}
                      />
                    </div>
                  ) : (
                    /* Default: Text / Date Input */
                    <div className={`w-full h-full flex items-center px-1 ${mode === 'create_form' ? 'bg-indigo-50/75 border border-dashed border-indigo-400 rounded-[2px]' : ''}`}>
                      <input
                        type="text"
                        ref={isSelected ? activeInputRef : undefined}
                        value={item.text || ''}
                        placeholder={mode === 'create_form' ? 'ช่องกรอกข้อความ (AcroForm)...' : 'คลิกเพื่อพิมพ์...'}
                        onChange={(e) => handleTextChange(item.id, e.target.value)}
                        className="w-full h-full bg-transparent outline-none font-sans font-medium placeholder:text-slate-400/80"
                        style={{ 
                          fontSize: `${(item.fontSize || 14) * scale}px`,
                          color: rgbStr
                        }}
                      />
                    </div>
                  )}

                  {/* Corner Resize Handle */}
                  {isSelected && (
                    <div
                      onMouseDown={(e) => handleMouseDown(e, item.id, 'resize')}
                      className="absolute -bottom-1 -right-1 w-2.5 h-2.5 bg-blue-600 rounded-full border border-white cursor-se-resize shadow"
                      title="ลากเพื่อปรับขนาด"
                    />
                  )}
                </div>
              );
            })}
        </div>
      </div>

      {/* Signature Pad Modal */}
      {showSignaturePad && (
        <SignaturePad
          onConfirm={handleSignatureConfirmed}
          onCancel={() => setShowSignaturePad(false)}
        />
      )}

      {/* Pre-Export Validation & Live Preview Modal */}
      {showPreviewModal && (
        <div className="fixed inset-0 z-50 bg-slate-900/70 flex items-center justify-center p-4 md:p-8 animate-in fade-in duration-200">
          <div className="bg-white rounded-2xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[92vh] flex flex-col overflow-hidden">
            {/* Modal Header */}
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between bg-slate-50">
              <div className="flex items-center gap-2.5">
                <FileText className="text-indigo-600 w-6 h-6" />
                <div>
                  <h3 className="font-bold text-slate-800 text-base">ตรวจสอบเอกสารก่อนบันทึก (Pre-Export Inspection)</h3>
                  <p className="text-xs text-slate-500">ตรวจสอบความถูกต้อง ตำแหน่งของข้อมูล และเลือกรูปแบบการบันทึก</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowPreviewModal(false)}
                className="p-1.5 rounded-lg hover:bg-slate-200 text-slate-400 hover:text-slate-600 transition"
              >
                ✕
              </button>
            </div>

            {/* Modal Body */}
            <div className="flex-1 overflow-auto p-6 space-y-5">
              {/* Validation Inspection Report */}
              {validationIssues.length > 0 ? (
                <div className="bg-amber-50 border border-amber-200 rounded-xl p-4">
                  <div className="flex items-center gap-2 mb-2 text-amber-800 font-bold text-xs">
                    <AlertTriangle size={16} />
                    <span>แจ้งเตือนการตรวจสอบ ({validationIssues.length} รายการ):</span>
                  </div>
                  <ul className="text-xs text-amber-700 space-y-1 list-disc list-inside">
                    {validationIssues.map((issue, idx) => (
                      <li key={idx}>
                        <span className="font-semibold">หน้า {issue.page}:</span> {issue.message}
                      </li>
                    ))}
                  </ul>
                </div>
              ) : (
                <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-3 flex items-center gap-2 text-emerald-800 text-xs font-semibold">
                  <CheckCircle2 size={16} className="text-emerald-600" />
                  <span>การตรวจสอบสมบูรณ์: ไม่พบข้อความหลุดขอบ และจัดวางตำแหน่งเรียบร้อย</span>
                </div>
              )}

              {/* Dual Export Mode Selection */}
              <div className="space-y-2">
                <label className="block text-xs font-bold text-slate-700">เลือกรูปแบบไฟล์ PDF ปลายทาง:</label>
                {mode === 'redact' ? (
                  <div className="p-3.5 rounded-xl border border-amber-300 bg-amber-50/80 text-amber-950 flex flex-col gap-1.5 shadow-xs">
                    <div className="flex items-center gap-2 font-bold text-xs">
                      <Lock size={15} className="text-amber-700" />
                      <span>🔒 ส่งออกเป็น Flattened PDF ถาวร (มาตรฐานความปลอดภัย PDPA)</span>
                    </div>
                    <p className="text-[11px] text-amber-800 leading-relaxed">
                      ระบบจะหลอมรวมแถบคาดดำเข้าเป็นเนื้อเดียวกับเอกสารอย่างถาวร ป้องกันการเปิดดูหรือคัดลอกข้อมูลส่วนบุคคลที่ถูกเซ็นเซอร์ไว้ ตามข้อกำหนด PDPA 100%
                    </p>
                  </div>
                ) : mode === 'e_sign' ? (
                  <div className="p-3.5 rounded-xl border border-indigo-200 bg-indigo-50/80 text-indigo-950 flex flex-col gap-1.5 shadow-xs">
                    <div className="flex items-center gap-2 font-bold text-xs">
                      <Lock size={15} className="text-indigo-700" />
                      <span>✍️ ส่งออกเป็น Flattened PDF ถาวร (ป้องกันการดึงหรือคัดลอกลายเซ็น)</span>
                    </div>
                    <p className="text-[11px] text-indigo-800 leading-relaxed">
                      หลอมรวมลายเซ็นและตราประทับเป็นเนื้อเดียวกับไฟล์ PDF เพื่อความปลอดภัยทางกฎหมาย ไม่เปิดให้บุคคลภายนอกคัดลอกลายเซ็นไปใช้ต่อได้
                    </p>
                  </div>
                ) : (mode === 'edit_pdf' || mode === 'edit_scan' || mode === 'retouch') ? (
                  <div className="p-3.5 rounded-xl border border-sky-200 bg-sky-50/80 text-sky-950 flex flex-col gap-1.5 shadow-xs">
                    <div className="flex items-center gap-2 font-bold text-xs">
                      <CheckCircle2 size={15} className="text-sky-700" />
                      <span>✨ ส่งออกเป็น Flattened PDF คุณภาพสูง (หลอมรวมการแก้ไข & แถบกลบขาวถาวร)</span>
                    </div>
                    <p className="text-[11px] text-sky-800 leading-relaxed">
                      ระบบจะหลอมรวมแถบกลบสีขาว (Whiteout) และข้อความใหม่ที่แก้ไขเข้ากับหน้าเอกสารอย่างเรียบเนียนพร้อมฟอนต์ภาษาไทย Sarabun
                    </p>
                  </div>
                ) : (
                  <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 text-xs">
                    <label
                      onClick={() => handleChangeExportMode('flattened')}
                      className={`p-3.5 rounded-xl border cursor-pointer transition flex flex-col gap-1 ${
                        exportMode === 'flattened'
                          ? 'bg-indigo-50 border-indigo-600 text-indigo-900 shadow-sm ring-1 ring-indigo-500'
                          : 'bg-white border-slate-200 hover:border-slate-300 text-slate-700'
                      }`}
                    >
                      <div className="flex items-center gap-2 font-bold">
                        <Lock size={15} className="text-indigo-600" />
                        <span>1. Flattened PDF (แนะนำสำหรับความปลอดภัย)</span>
                      </div>
                      <p className="text-[11px] text-slate-500 pl-6">
                        หลอมรวมข้อความ ตราประทับ และลายเซ็นเป็นเนื้อเดียวกับเอกสาร ป้องกันการดับเบิ้ลคลิกแก้ไขหรือคัดลอกลายเซ็น
                      </p>
                    </label>

                    <label
                      onClick={() => handleChangeExportMode('editable')}
                      className={`p-3.5 rounded-xl border cursor-pointer transition flex flex-col gap-1 ${
                        exportMode === 'editable'
                          ? 'bg-indigo-50 border-indigo-600 text-indigo-900 shadow-sm ring-1 ring-indigo-500'
                          : 'bg-white border-slate-200 hover:border-slate-300 text-slate-700'
                      }`}
                    >
                      <div className="flex items-center gap-2 font-bold">
                        <FileText size={15} className="text-indigo-600" />
                        <span>2. Editable PDF (แบบฟอร์มเปิดให้กรอกต่อ)</span>
                      </div>
                      <p className="text-[11px] text-slate-500 pl-6">
                        สร้างเป็น AcroForm Interactive Fields เพื่อให้ผู้รับปลายทางสามารถเปิดใน Adobe Acrobat แล้วคลิกพิมพ์แก้ไขต่อได้
                      </p>
                    </label>
                  </div>
                )}
              </div>

              {/* Real In-Memory Preview using react-pdf */}
              <div className="border border-slate-200 rounded-xl overflow-hidden bg-slate-50 flex flex-col">
                <div className="bg-slate-100 px-3 py-1.5 text-[11px] font-semibold text-slate-600 border-b border-slate-200 flex justify-between">
                  <span>ตัวอย่างไฟล์ PDF ผลลัพธ์จริง (Live Rendered Preview)</span>
                  <span className="text-emerald-700 font-bold">ฟอนต์สารบรรณไทย Sarabun</span>
                </div>
                <div className="h-80 overflow-auto flex justify-center bg-slate-200/50 p-3">
                  {previewBlobUrl && (
                    <div className="shadow-md bg-white border border-slate-300">
                      <Document file={previewBlobUrl} loading={<div className="p-4 text-xs text-slate-500">กำลังโหลดตัวอย่างเอกสาร...</div>}>
                        <Page pageNumber={1} scale={0.65} renderAnnotationLayer={false} renderTextLayer={false} />
                      </Document>
                    </div>
                  )}
                </div>
              </div>
            </div>

            {/* Modal Footer */}
            <div className="px-6 py-4 border-t border-slate-200 bg-slate-50 flex items-center justify-between">
              <button
                type="button"
                onClick={() => setShowPreviewModal(false)}
                className="px-4 py-2 border border-slate-300 rounded-xl text-xs font-semibold text-slate-700 hover:bg-white transition"
              >
                กลับไปแก้ไขเพิ่มเติม
              </button>
              <button
                type="button"
                onClick={handleConfirmDownload}
                disabled={isExporting}
                className="px-5 py-2.5 bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl text-xs font-bold shadow-md transition flex items-center gap-2"
              >
                <Download size={15} /> ยืนยันและดาวน์โหลดเอกสาร
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
