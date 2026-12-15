import React, { useState, useEffect, useMemo, useRef, useCallback } from 'react';
import { useNavigate, useParams } from 'react-router-dom';
import Sortable from 'sortablejs';
import {
  FileText, UploadCloud, Download, Plus, Trash2, ArrowUpDown, Check,
  RotateCw, RotateCcw, Image as ImageIcon, Stamp, Eraser,
  ArrowLeft, Hash, Lock, Unlock, Eye, EyeOff, KeyRound,
  FileImage, Minimize2, CheckCircle2, Archive, FileEdit, Search, Info,
  Layers, Scissors, RefreshCw, FolderOpen, X, Sliders, LayoutGrid, Star, Sparkles, ShieldCheck, ZoomIn,
  FileSpreadsheet, Wrench, AlertTriangle, GripHorizontal, GripVertical, Move,
  PenTool, Undo2, Redo2, Crop,
  QrCode, Barcode, Briefcase, Languages, Scan, FileCheck, Maximize2, FileBox, Contrast, Calculator,
  Link2, Copy, Presentation, GitCompare, ZoomOut
} from 'lucide-react';
import {
  type PageModel,
  type HistoryStack,
  PageReducers,
  createInitialHistory,
  pushHistory,
  undoHistory,
  redoHistory,
  buildCustomOrganizedPdf
} from '../services/pdfAssemblyCore';
import { documentRegistry } from '../services/pdfDocumentRegistry';
import InsertPageModal from '../components/InsertPageModal';
import {
  mergePdfs, splitPdfToZip, splitPdfAdvanced, burstPdfToZip, deletePagesPdf, organizePdf,
  addWatermarkToPdf, removeWatermarkFromPdf, rotatePdfPages, imagesToPdf,
  addPageNumbersToPdf, protectPdf, unlockPdf, isPdfEncrypted, getPdfLockAlgorithm, relockPdfOutput, pdfToImages, compressPdf,
  type PageNumberPosition, type WatermarkPosition,
  detectBlankPagesPdf, removeBlankPagesPdf, cropPdfMargins, multiplePagesPerSheet, pdfToLongImage,
  type CropMargins,
  grayscalePdf, extractTextFromPdf, addHeaderFooterToPdf, stampImageOnPdf,
  readPdfMetadata, removePdfMetadata,
  type HeaderFooterOptions, type StampOptions, type PdfMetadataOptions,
  resizePdfPages, splitPdfBySize,
  generateQrCodeSvg, generateQrCodePng, generateQrVoucherPdf, buildWifiQrPayload, generateBarcodeSvg, generateBarcodePdf,
  generateTemplatePdf,
  pdfToDocx, docxToPdf, excelToPdf, pdfToExcel, pptToPdf, compressImageFile, comparePdfs,
  buildCompareReportPdf, type ComparePageView, type CompareChange, type CompareChangeKind,
  scanEnhancePdf, ocrFileToTextAndSearchablePdf,
  replaceTextOnPdf,
  retouchWatermarkPdf
} from '../services/pdfToolsCore';
import {
  diagnoseAndRepairFile,
  performDeepScanAndCarve,
  type RepairDiagnosis,
  type DeepScanResult
} from '../services/fileRepairCore';
import PdfFormFillerEditor from '../components/PdfFormFillerEditor';
import PdfTextEditor from '../components/PdfTextEditor';
import BankStatementToolView from '../components/BankStatementToolView';
import { ModuleTaskbar } from '../../../components/ModuleTaskbar';
import { Document, Page, pdfjs } from 'react-pdf';
import { blurSensitiveData } from '../services/pdfSensitiveBlur';
import { generateQuotationPdf, buildPromptPayPayload } from '../services/quotationPdf';
import {
  cleanAndUnhideExcel,
  DEFAULT_EXCEL_CLEAN_OPTIONS,
  type ExcelCleanOptions,
  type ExcelCleanResult,
} from '../services/excelCleanCore';
import {
  convertPdfToExcel,
  type PdfToExcelResult,
} from '../services/pdfToExcelCore';
import { generatePowerOfAttorneyPdf } from '../services/templates/powerOfAttorneyPdf';
import { generateSalaryCertPdf } from '../services/templates/salaryCertPdf';
import { generateRentContractPdf, DEFAULT_RENT_CLAUSES } from '../services/templates/rentContractPdf';
import { generateEmploymentContractPdf, DEFAULT_EMPLOYMENT_CLAUSES } from '../services/templates/employmentContractPdf';
import { generateFormalDocPdf } from '../services/templates/formalDocPdf';
import { FORMAL_SPECS } from '../services/templates/formalSpecs';
import { generateReceiptPdf, computeReceiptTotals, type ReceiptKind, type ReceiptData } from '../services/templates/receiptPdf';
import ReceiptForm, { createDefaultReceipt, markReceiptNoIssued, nextReceiptNo } from '../components/ReceiptForm';
import { generateBillingNotePdf, type BillingNoteData } from '../services/templates/billingNotePdf';
import BillingNoteForm, { createDefaultBillingNote, loadBillingHeader, markBillingNoIssued } from '../components/BillingNoteForm';
import ContractClausesEditor from '../components/ContractClausesEditor';
import FormalDocEditor, { CLAUSES_ONLY_TEMPLATES, EDITABLE_FORMAL_TEMPLATES, clausesOnlySpec, clearFormalSpec, cloneSpec, loadFormalSpec, saveFormalSpec } from '../components/FormalDocEditor';
import type { FormalDocSpec } from '../services/templates/formalDocPdf';
import PdfPreviewModal from '../components/PdfPreviewModal';
import TextPreviewModal from '../components/TextPreviewModal';
import { translatePdfFileKeepLayout, type BrowserTranslateResult } from '../services/pdfTranslateOnline';
import type { TargetLang } from '../services/pdfTranslateLayout';
import QuotationForm, { createDefaultQuotation, DEFAULT_LOGO_URL, markQuoteNoIssued, type QuotationFormValue } from '../components/QuotationForm';
import ToolIcon from '../components/ToolIcon';
import 'react-pdf/dist/Page/AnnotationLayer.css';
import 'react-pdf/dist/Page/TextLayer.css';

pdfjs.GlobalWorkerOptions.workerSrc = '/pdf.worker.min.mjs';

type ToolType =
  // 1. Pages (10)
  | 'merge' | 'organize' | 'split' | 'delete' | 'rotate'
  | 'n_up' | 'resize_pages' | 'split_by_size' | 'crop_margins' | 'remove_blank'
  // 2. Convert (17)
  | 'img_to_pdf' | 'pdf_to_img' | 'long_image' | 'extract_text'
  | 'ocr_pdf' | 'compress' | 'grayscale' | 'compress_images'
  | 'compare_pdf' | 'scan_enhance' | 'pdf_to_word' | 'pdf_to_excel' | 'bank_statement'
  | 'word_to_pdf' | 'excel_to_pdf' | 'ppt_to_pdf' | 'translate_pdf'
  // 3. Edit & Sign (11)
  | 'watermark' | 'page_numbers' | 'header_footer'
  | 'edit_pdf_text' | 'remove_watermark' | 'e_sign' | 'stamp_image'
  | 'retouch_watermarks'
  // 4. Security (4)
  | 'unlock' | 'remove_metadata' | 'protect' | 'repair'
  // 5. Business (4)
  | 'quotation_maker' | 'doc_templates' | 'qr_generator' | 'barcode_generator'
  // 6. Excel (1)
  | 'excel_clean'
  // Alias
  | 'burst';

type ToolCategory = 'pages' | 'convert' | 'edit_sign' | 'security' | 'business' | 'excel';
type ToolTheme = 'violet' | 'rose' | 'sky' | 'teal' | 'amber' | 'indigo';

interface ThemePalette {
  gradient: string;
  headerBg: string;
  softBg: string;
  iconBox: string;
  activeNav: string;
  border: string;
  hoverBorder: string;
  text: string;
  btn: string;
  pill: string;
  ring: string;
}

const THEME_PALETTES: Record<ToolTheme, ThemePalette> = {
  violet: {
    gradient: 'from-violet-600 to-purple-600',
    headerBg: 'from-violet-50/90 via-purple-50/50 to-white',
    softBg: 'bg-violet-50/60',
    iconBox: 'bg-gradient-to-br from-violet-500 to-purple-600 text-white shadow-sm shadow-violet-500/25',
    activeNav: 'bg-violet-50 text-violet-900 border-violet-200/90 font-bold shadow-2xs',
    border: 'border-violet-200',
    hoverBorder: 'hover:border-violet-400',
    text: 'text-violet-700',
    btn: 'bg-gradient-to-r from-violet-600 to-purple-600 hover:from-violet-700 hover:to-purple-700 text-white shadow-sm shadow-violet-500/25',
    pill: 'bg-violet-100/90 text-violet-700 border-violet-200',
    ring: 'focus:border-violet-500 focus:ring-violet-500/20',
  },
  rose: {
    gradient: 'from-rose-500 to-pink-600',
    headerBg: 'from-rose-50/90 via-pink-50/50 to-white',
    softBg: 'bg-rose-50/60',
    iconBox: 'bg-gradient-to-br from-rose-500 to-pink-600 text-white shadow-sm shadow-rose-500/25',
    activeNav: 'bg-rose-50 text-rose-900 border-rose-200/90 font-bold shadow-2xs',
    border: 'border-rose-200',
    hoverBorder: 'hover:border-rose-400',
    text: 'text-rose-700',
    btn: 'bg-gradient-to-r from-rose-500 to-pink-600 hover:from-rose-600 hover:to-pink-700 text-white shadow-sm shadow-rose-500/25',
    pill: 'bg-rose-100/90 text-rose-700 border-rose-200',
    ring: 'focus:border-rose-500 focus:ring-rose-500/20',
  },
  sky: {
    gradient: 'from-sky-500 to-blue-600',
    headerBg: 'from-sky-50/90 via-blue-50/50 to-white',
    softBg: 'bg-sky-50/60',
    iconBox: 'bg-gradient-to-br from-sky-500 to-blue-600 text-white shadow-sm shadow-sky-500/25',
    activeNav: 'bg-sky-50 text-sky-950 border-sky-200/90 font-bold shadow-2xs',
    border: 'border-sky-200',
    hoverBorder: 'hover:border-sky-400',
    text: 'text-sky-700',
    btn: 'bg-gradient-to-r from-sky-500 to-blue-600 hover:from-sky-600 hover:to-blue-700 text-white shadow-sm shadow-sky-500/25',
    pill: 'bg-sky-100/90 text-sky-700 border-sky-200',
    ring: 'focus:border-sky-500 focus:ring-sky-500/20',
  },
  teal: {
    gradient: 'from-teal-500 to-emerald-600',
    headerBg: 'from-teal-50/90 via-emerald-50/50 to-white',
    softBg: 'bg-teal-50/60',
    iconBox: 'bg-gradient-to-br from-teal-500 to-emerald-600 text-white shadow-sm shadow-teal-500/25',
    activeNav: 'bg-teal-50 text-teal-950 border-teal-200/90 font-bold shadow-2xs',
    border: 'border-teal-200',
    hoverBorder: 'hover:border-teal-400',
    text: 'text-teal-700',
    btn: 'bg-gradient-to-r from-teal-500 to-emerald-600 hover:from-teal-600 hover:to-emerald-700 text-white shadow-sm shadow-teal-500/25',
    pill: 'bg-teal-100/90 text-teal-700 border-teal-200',
    ring: 'focus:border-teal-500 focus:ring-teal-500/20',
  },
  amber: {
    gradient: 'from-amber-500 to-orange-500',
    headerBg: 'from-amber-50/90 via-orange-50/50 to-white',
    softBg: 'bg-amber-50/60',
    iconBox: 'bg-gradient-to-br from-amber-500 to-orange-500 text-white shadow-sm shadow-amber-500/25',
    activeNav: 'bg-amber-50 text-amber-950 border-amber-200/90 font-bold shadow-2xs',
    border: 'border-amber-200',
    hoverBorder: 'hover:border-amber-400',
    text: 'text-amber-800',
    btn: 'bg-gradient-to-r from-amber-500 to-orange-500 hover:from-amber-600 hover:to-orange-600 text-white shadow-sm shadow-amber-500/25',
    pill: 'bg-amber-100/90 text-amber-800 border-amber-200',
    ring: 'focus:border-amber-500 focus:ring-amber-500/20',
  },
  indigo: {
    gradient: 'from-indigo-500 to-blue-600',
    headerBg: 'from-indigo-50/90 via-blue-50/50 to-white',
    softBg: 'bg-indigo-50/60',
    iconBox: 'bg-gradient-to-br from-indigo-500 to-blue-600 text-white shadow-sm shadow-indigo-500/25',
    activeNav: 'bg-indigo-50 text-indigo-950 border-indigo-200/90 font-bold shadow-2xs',
    border: 'border-indigo-200',
    hoverBorder: 'hover:border-indigo-400',
    text: 'text-indigo-700',
    btn: 'bg-gradient-to-r from-indigo-500 to-blue-600 hover:from-indigo-600 hover:to-blue-700 text-white shadow-sm shadow-indigo-500/25',
    pill: 'bg-indigo-100/90 text-indigo-700 border-indigo-200',
    ring: 'focus:border-indigo-500 focus:ring-indigo-500/20',
  },
};

const UNIFIED_SOFT_PURPLE_THEME: ThemePalette = {
  gradient: 'from-purple-400 to-violet-400',
  headerBg: 'from-purple-50/85 via-violet-50/40 to-white',
  softBg: 'bg-purple-50/55',
  iconBox: 'bg-gradient-to-br from-purple-300 to-violet-400 text-white shadow-sm shadow-purple-200/80',
  activeNav: 'bg-purple-50 text-purple-900 border-purple-200/90 font-bold shadow-2xs',
  border: 'border-purple-200/90',
  hoverBorder: 'hover:border-purple-300',
  text: 'text-purple-700',
  btn: 'bg-gradient-to-r from-purple-400 to-violet-400 hover:from-purple-500 hover:to-violet-500 text-white shadow-sm shadow-purple-200/80',
  pill: 'bg-purple-50/95 text-purple-700 border-purple-200/80',
  ring: 'focus:border-purple-400 focus:ring-purple-400/20',
};

interface ToolMeta {
  id: ToolType;
  category: ToolCategory;
  theme: ToolTheme;
  name: string;
  enName: string;
  title: string;
  description: string;
  uploadLabel: string;
  uploadSubtext: string;
  badge?: string;
  multiFile?: boolean;
  acceptsImages?: boolean;
  icon: React.ComponentType<{ size?: number; className?: string }>;
  step2Label: string;
  ctaLabel: string;
}

const TOOL_CATEGORIES: { id: ToolCategory; label: string }[] = [
  { id: 'pages', label: 'จัดการหน้า' },
  { id: 'convert', label: 'แปลงไฟล์' },
  { id: 'edit_sign', label: 'แก้ไขและเซ็นชื่อ' },
  { id: 'security', label: 'ความปลอดภัย' },
  { id: 'business', label: 'เอกสารและธุรกิจ' },
  { id: 'excel', label: 'Excel' },
];

const TOOL_CATALOG: ToolMeta[] = [
  {
    id: 'merge',
    category: 'pages',
    theme: 'sky',
    name: 'รวมไฟล์ PDF',
    enName: 'Merge & Organize PDF',
    title: 'รวมไฟล์ PDF และจัดเรียงหน้าเอกสารได้ทั้งแบบรายไฟล์หรือรายหน้า',
    description: 'รวมไฟล์ PDF หลายไฟล์เป็นไฟล์เดียว หรือจัดเรียง สลับ ลบ หมุน และแทรกแต่ละหน้าได้อิสระ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการนำมารวมหรือจัดเรียง (เลือกได้หลายไฟล์)',
    uploadSubtext: 'รองรับไฟล์ PDF หลายไฟล์พร้อมกัน • เลือกโหมดรวมเป็นไฟล์ หรือรวมเป็นหน้าได้ที่แท็บขวา',
    badge: 'รวมไฟล์ / เรียงหน้า',
    icon: Layers,
    multiFile: true,
    
    step2Label: 'เลือกโหมดและจัดการเอกสาร',
    ctaLabel: 'รวมไฟล์และดาวน์โหลด PDF',
  },
  {
    id: 'split',
    category: 'pages',
    theme: 'sky',
    name: 'แยก PDF',
    enName: 'Split PDF',
    title: 'สกัดแยกบางหน้า กำหนดช่วงหน้า หรือแยกทุกหน้าเป็นไฟล์เดี่ยว',
    description: 'แยกหน้า PDF ตามช่วงที่ต้องการ หรือแยกทุกหน้าเป็นไฟล์ย่อย',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแยกหน้าเอกสาร',
    uploadSubtext: 'ระบุช่วงหน้า เช่น 1-3, 5 หรือเลือกช่วงหน้าได้ไม่จำกัด',
    badge: 'แยกช่วงหน้า',
    icon: Scissors,
    
    
    step2Label: 'กำหนดช่วงหน้าและแยกไฟล์',
    ctaLabel: 'แยกหน้าและดาวน์โหลด ZIP',
  },
  {
    id: 'delete',
    category: 'pages',
    theme: 'sky',
    name: 'ลบหน้า PDF',
    enName: 'Delete PDF pages',
    title: 'เลือกคลิกหน้าที่ไม่ต้องการทิ้งอย่างรวดเร็ว',
    description: 'คลิกเลือกหน้าที่ไม่ต้องการออกจากไฟล์ PDF แล้วบันทึกใหม่ทันที',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการตัดหน้าที่ไม่ต้องการออก',
    uploadSubtext: 'คลิกเลือกหน้าที่ต้องการลบ แล้วกดบันทึกเป็นไฟล์ใหม่ทันที',
    badge: 'ตัดหน้าทิ้ง',
    icon: Trash2,
    
    
    step2Label: 'เลือกหน้าที่ต้องการลบ',
    ctaLabel: 'ลบหน้าที่เลือกและดาวน์โหลด PDF',
  },
  {
    id: 'rotate',
    category: 'pages',
    theme: 'sky',
    name: 'หมุนหน้า PDF',
    enName: 'Rotate PDF pages',
    title: 'หมุน 90, 180, 270 องศา ทั้งไฟล์หรือเฉพาะบางหน้า',
    description: 'หมุนหน้าเอกสารที่เอียงหรือกลับหัวได้ทีละหน้าหรือทั้งไฟล์',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการหมุนทิศทาง',
    uploadSubtext: 'หมุนตามเข็มหรือทวนเข็มนาฬิกาได้ทีละ 90 องศา',
    badge: 'ปรับทิศทาง',
    icon: RotateCw,
    
    
    step2Label: 'หมุนทิศทางหน้ากระดาษ',
    ctaLabel: 'บันทึกทิศทางและดาวน์โหลด PDF',
  },
  {
    id: 'n_up',
    category: 'pages',
    theme: 'sky',
    name: 'หลายหน้าในแผ่นเดียว',
    enName: 'Multiple pages per sheet (N-Up)',
    title: 'จัดวาง 2, 4 หรือหลายหน้าลงบนกระดาษแผ่นเดียว',
    description: 'จัดวาง 2 หรือ 4 หน้าลงในกระดาษแผ่นเดียว ประหยัดกระดาษพิมพ์',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการจัดพิมพ์แบบ N-Up',
    uploadSubtext: 'รองรับเลย์เอาต์ 2 หน้า (A4 Landscape) และ 4 หน้า (A4 Portrait)',
    badge: '2-Up / 4-Up',
    icon: LayoutGrid,
    
    
    step2Label: 'เลือกเลย์เอาต์ N-Up',
    ctaLabel: 'รวมหน้าและดาวน์โหลด PDF',
  },
  {
    id: 'resize_pages',
    category: 'pages',
    theme: 'sky',
    name: 'เปลี่ยนขนาดหน้า',
    enName: 'Resize pages',
    title: 'แปลงขนาดย่อ/ขยายเป็น A4, Letter, Legal โดยรักษาสัดส่วน',
    description: 'ปรับขนาดหน้าเอกสารเป็นมาตรฐาน A4, Letter หรือ Legal',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการปรับขนาดหน้ากระดาษ',
    uploadSubtext: 'แปลงขนาดหน้ากระดาษเป็น A4, Letter หรือ Legal โดยรักษาสัดส่วนเนื้อหา',
    badge: 'A4 / Letter',
    icon: Maximize2,
    
    
    step2Label: 'เลือกขนาดหน้าเป้าหมาย',
    ctaLabel: 'แปลงขนาดหน้าและดาวน์โหลด PDF',
  },
  {
    id: 'split_by_size',
    category: 'pages',
    theme: 'sky',
    name: 'แบ่งตามขนาดไฟล์',
    enName: 'Split by file size',
    title: 'แบ่งไฟล์ขนาดใหญ่ออกเป็นไฟล์ย่อยตามโควตา MB ที่กำหนด',
    description: 'ตัดแบ่งไฟล์ PDF ขนาดใหญ่เป็นไฟล์ย่อยตามขนาด MB ที่กำหนด',
    uploadLabel: 'เลือกไฟล์ PDF ขนาดใหญ่ที่ต้องการแบ่งย่อยตาม MB',
    uploadSubtext: 'กำหนดขนาด MB สูงสุดต่อไฟล์ ระบบจะตัดแบ่งหน้าออกเป็นชุดๆ ให้อัตโนมัติ',
    badge: 'แบ่งตาม MB',
    icon: Scissors,
    
    
    step2Label: 'กำหนดขนาด MB สูงสุดต่อไฟล์',
    ctaLabel: 'แบ่งไฟล์และดาวน์โหลด ZIP',
  },
  {
    id: 'crop_margins',
    category: 'pages',
    theme: 'sky',
    name: 'ตัดขอบหน้า',
    enName: 'Crop page margins',
    title: 'ตัดระยะขอบขาวส่วนเกินหรือเงาดำของเอกสารออก',
    description: 'ตัดขอบขาวส่วนเกินหรือเงาขอบสแกนออกจากทุกหน้าเท่าๆ กัน',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการตัดขอบกระดาษ',
    uploadSubtext: 'กำหนดระยะขอบหน่วย มม. หรือจุด (pt) เพื่อตัดขอบส่วนเกินออก',
    badge: 'ตัดขอบขาว/เงาดำ',
    icon: Crop,
    
    
    step2Label: 'ตั้งค่าระยะตัดขอบกระดาษ',
    ctaLabel: 'ตัดขอบและดาวน์โหลด PDF',
  },
  {
    id: 'remove_blank',
    category: 'pages',
    theme: 'sky',
    name: 'ลบหน้าว่าง',
    enName: 'Remove blank pages',
    title: 'สแกนตรวจจับหน้ากระดาษสีขาวล้วนแล้วตัดออกอัตโนมัติ',
    description: 'ตรวจจับและลบหน้ากระดาษสีขาวว่างเปล่าออกจากไฟล์อัตโนมัติ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการสแกนลบหน้าว่างเปล่า',
    uploadSubtext: 'ระบบจะสแกนความสว่างพิกเซลและความหนาแน่นข้อความเพื่อตรวจจับหน้าขาว',
    badge: 'ตรวจจับหน้าขาว',
    icon: Eraser,
    
    
    step2Label: 'ตรวจจับและลบหน้าว่าง',
    ctaLabel: 'ลบหน้าว่างและดาวน์โหลด PDF',
  },
  {
    id: 'img_to_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'รูปภาพเป็น PDF',
    enName: 'Images to PDF',
    title: 'รวมรูปภาพ JPG, PNG, WebP เป็นไฟล์ PDF แผ่นเดียวหรือหลายแผ่น',
    description: 'รวมรูปภาพ JPG, PNG หรือ WebP เป็นเอกสาร PDF ในไม่กี่วินาที',
    uploadLabel: 'เลือกรูปภาพ JPG, PNG หรือ WebP ที่ต้องการแปลงเป็น PDF',
    uploadSubtext: 'เลือกได้หลายรูปพร้อมกัน • ปรับขนาดหน้ากระดาษและระยะขอบได้',
    badge: 'รวมรูปเป็น PDF',
    icon: FileImage,
    multiFile: true,
    acceptsImages: true,
    step2Label: 'ตั้งค่าหน้ากระดาษและรูปภาพ',
    ctaLabel: 'แปลงเป็น PDF และดาวน์โหลด',
  },
  {
    id: 'pdf_to_img',
    category: 'convert',
    theme: 'teal',
    name: 'PDF เป็นรูปภาพ',
    enName: 'PDF to images',
    title: 'แปลงทุกหน้าของ PDF ออกมาเป็นภาพ PNG หรือ JPEG คุณภาพสูง',
    description: 'แปลงแต่ละหน้าของ PDF เป็นรูปภาพ PNG หรือ JPG คมชัดสูง',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแปลงเป็นรูปภาพ',
    uploadSubtext: 'แปลงทุกหน้าเป็นภาพ PNG คมชัดสูง หรือ JPG ขนาดกะทัดรัด',
    badge: 'PNG / JPG',
    icon: ImageIcon,
    
    
    step2Label: 'เลือกนามสกุลและความละเอียด',
    ctaLabel: 'แปลงเป็นรูปภาพและดาวน์โหลด ZIP',
  },
  {
    id: 'long_image',
    category: 'convert',
    theme: 'teal',
    name: 'PDF เป็นภาพยาว',
    enName: 'PDF to long image',
    title: 'นำทุกหน้ามาต่อเรียงกันแนวดิ่งเป็นรูปภาพเดียว (Long Image)',
    description: 'ต่อทุกหน้าใน PDF แนวดิ่งเป็นรูปภาพยาวใบเดียว ส่งแชทง่าย',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการต่อเป็นภาพยาว',
    uploadSubtext: 'นำทุกหน้ามาต่อกันในแนวดิ่ง ความละเอียดคมชัดสูง',
    badge: 'ต่อภาพแนวดิ่ง',
    icon: FileImage,
    
    
    step2Label: 'ตั้งค่าความละเอียดภาพยาว',
    ctaLabel: 'แปลงภาพยาวและดาวน์โหลด PNG',
  },
  {
    id: 'extract_text',
    category: 'convert',
    theme: 'teal',
    name: 'ดึงข้อความจาก PDF',
    enName: 'Extract PDF text',
    title: 'ดึง Text ดิบทั้งหมดในเอกสารออกมาเป็นไฟล์ .txt',
    description: 'ดึงข้อความทั้งหมดในไฟล์ PDF ออกมาเป็นไฟล์ข้อความ .txt',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการคัดลอกข้อความออก',
    uploadSubtext: 'ดึงเนื้อหาข้อความทั้งหมดออกมาเป็นไฟล์ Text (.txt) พร้อมใช้งาน',
    badge: 'สกัดข้อความ',
    icon: FileText,
    
    
    step2Label: 'สกัดข้อความทั้งหมด',
    ctaLabel: 'ดาวน์โหลดข้อความ (.txt)',
  },
  {
    id: 'ocr_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'อ่านข้อความจากภาพ (OCR)',
    enName: 'Read image text (OCR)',
    title: 'แปลงภาพสแกนเป็น PDF ที่สามารถค้นหาและ Select ตัวอักษรได้',
    description: 'แปลงภาพสแกนภาษาไทยและอังกฤษเป็น PDF ที่ค้นหาและคัดลอกข้อความได้',
    uploadLabel: 'เลือกไฟล์ PDF หรือภาพสแกนที่ต้องการทำ OCR',
    uploadSubtext: 'ถอดตัวอักษรภาษาไทย/อังกฤษ ด้วยโมเดล OCR ความแม่นยำสูง',
    badge: 'ไทย/Eng OCR',
    icon: Scan,
    
    
    step2Label: 'ตั้งค่าภาษาและเริ่ม OCR',
    ctaLabel: 'สแกน OCR และดาวน์โหลด PDF',
  },
  {
    id: 'compress',
    category: 'convert',
    theme: 'teal',
    name: 'ลดขนาด PDF',
    enName: 'Compress PDF',
    title: 'บีบอัดขนาดไฟล์โดยยังคงความคมชัดของตัวหนังสือและภาพ',
    description: 'บีบอัดขนาดไฟล์ PDF ให้เล็กลง โดยยังคงความคมชัดอ่านง่าย',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการลดขนาดไฟล์',
    uploadSubtext: 'เลือกระดับการบีบอัดได้ (มาตรฐาน หรือ บีบอัดขั้นสูงสำหรับไฟล์สแกน)',
    badge: 'ลดขนาดไฟล์ 80%',
    icon: Minimize2,
    
    
    step2Label: 'เลือกระดับการบีบอัด',
    ctaLabel: 'ลดขนาดและดาวน์โหลด PDF',
  },
  {
    id: 'grayscale',
    category: 'convert',
    theme: 'teal',
    name: 'PDF สีเทาหรือขาวดำ',
    enName: 'Grayscale or B&W PDF',
    title: 'ลดทอนค่าสีเป็นโทนเทา (Grayscale) เพื่อประหยัดหมึกพิมพ์',
    description: 'แปลงไฟล์ PDF สีเป็นโทนสีเทาหรือขาวดำ ช่วยประหยัดหมึกพิมพ์',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแปลงเป็นโทนสีเทาหรือขาวดำ',
    uploadSubtext: 'แปลงสี RGB ทุกพิกเซลเป็น Gray 8-bit ลดขนาดและประหยัดหมึก',
    badge: 'ประหยัดหมึก',
    icon: Contrast,
    
    
    step2Label: 'แปลงเป็นเอกสารขาวดำ',
    ctaLabel: 'แปลงเป็นขาวดำและดาวน์โหลด PDF',
  },
  {
    id: 'compress_images',
    category: 'convert',
    theme: 'teal',
    name: 'ลดขนาดรูปภาพ',
    enName: 'Compress images',
    title: 'ย่อความละเอียดและปรับเปอร์เซ็นต์คุณภาพของไฟล์ภาพ',
    description: 'ย่อขนาดไฟล์ภาพ JPG และ PNG ให้เล็กลงโดยยังคมชัด',
    uploadLabel: 'เลือกไฟล์ภาพ JPG หรือ PNG ที่ต้องการย่อขนาด',
    uploadSubtext: 'ปรับคุณภาพและขนาดภาพเพื่อประหยัดพื้นที่จัดเก็บ',
    badge: 'ย่อภาพเร็ว',
    icon: FileImage,
    
    acceptsImages: true,
    step2Label: 'เลือกระดับคุณภาพของภาพ',
    ctaLabel: 'บีบอัดและดาวน์โหลดภาพ',
  },
  {
    id: 'compare_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'เปรียบเทียบ PDF',
    enName: 'Compare PDFs',
    title: 'วางเอกสาร 2 ฉบับเทียบกันเพื่อหาจุดแตกต่างที่ถูกแก้ไข',
    description: 'เทียบเอกสาร PDF 2 ฉบับพร้อมไฮไลต์จุดที่มีการแก้ไข',
    uploadLabel: 'เลือกไฟล์ PDF ต้นฉบับ และไฟล์ฉบับแก้ไข (2 ไฟล์)',
    uploadSubtext: 'เปรียบเทียบความแตกต่างระหว่างเอกสาร 2 ชุดแบบหน้าต่อหน้า',
    badge: 'เทียบ 2 ฉบับ',
    icon: FileCheck,
    multiFile: true,
    
    step2Label: 'วิเคราะห์ความแตกต่างของเอกสาร',
    ctaLabel: 'เริ่มเปรียบเทียบความแตกต่าง',
  },
  {
    id: 'scan_enhance',
    category: 'convert',
    theme: 'teal',
    name: 'ภาพถ่ายเป็นเอกสารสแกน',
    enName: 'Photos to scanned PDF',
    title: 'สแกนมุมเอกสาร ปรับ Perspective และ Contrast ให้เหมือนเข้าเครื่องสแกน',
    description: 'ปรับภาพถ่ายเอกสารจากมือถือให้ขาวสะอาดคมชัดเหมือนสแกนจริง',
    uploadLabel: 'เลือกภาพถ่ายเอกสารจากกล้องมือถือ',
    uploadSubtext: 'ปรับความคมชัด ตัดมุมเอียง และเพิ่มคอนทราสต์ให้เหมือนเข้าเครื่องสแกนเนอร์',
    badge: 'ปรับภาพสแกน',
    icon: Scan,
    
    acceptsImages: true,
    step2Label: 'ปรับฟิลเตอร์สแกนเอกสาร',
    ctaLabel: 'ปรับภาพและส่งออก PDF สแกน',
  },
  {
    id: 'pdf_to_word',
    category: 'convert',
    theme: 'teal',
    name: 'PDF เป็น Word',
    enName: 'PDF to Word (.docx)',
    title: 'แปลง PDF เป็นไฟล์ Word พร้อมกล่องข้อความและตาราง',
    description: 'แปลงไฟล์ PDF เป็นเอกสาร Word (.docx) เพื่อแก้ไขต่อได้ทันที',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแปลงเป็น Word (.docx)',
    uploadSubtext: 'คงเลย์เอาต์ ย่อหน้า และฟอนต์ภาษาไทยสำหรับการแก้ไขใน Word',
    badge: 'เป็น .docx',
    icon: FileText,
    
    
    step2Label: 'ตั้งค่าการแปลง Word',
    ctaLabel: 'แปลงเป็น Word และดาวน์โหลด',
  },
  {
    id: 'pdf_to_excel',
    category: 'convert',
    theme: 'teal',
    name: 'PDF เป็น Excel',
    enName: 'PDF to Excel (.xlsx)',
    title: 'แปลงตารางและรายงาน PDF เป็นไฟล์ Excel (.xlsx) พร้อมจัดรูปแบบและสูตร SUM',
    description: 'ดึงตาราง รายงานภาษี บิล หรือเอกสารสแกนเป็น Excel (.xlsx) พร้อมจัดคอลัมน์ เส้นกรอบ และสูตรรวมยอดอัตโนมัติ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแปลงเป็น Excel (.xlsx)',
    uploadSubtext: 'รองรับทั้ง PDF ดิจิทัลและ PDF สแกน (ตรวจเส้นตาราง + OCR ไทย/อังกฤษ + สูตร =SUM อัตโนมัติ)',
    badge: 'เป็น .xlsx',
    icon: FileSpreadsheet,
    step2Label: 'ตั้งค่าการแปลง Excel',
    ctaLabel: 'แปลงเป็น Excel (.xlsx) และดาวน์โหลด',
  },
  {
    id: 'bank_statement',
    category: 'convert',
    theme: 'teal',
    name: 'PDF เป็น Excel / สเตทเมนต์',
    enName: 'PDF to Excel / Statement',
    title: 'สกัดตารางใน PDF ออกมาเป็นชีต Excel (.xlsx) และตรวจดุลอัตโนมัติ',
    description: 'ดึงตารางและรายการเดินบัญชีจาก PDF ออกมาเป็นไฟล์ Excel (.xlsx)',
    uploadLabel: 'เลือกไฟล์ PDF หรือสเตทเมนต์ที่ต้องการแปลงเป็น Excel',
    uploadSubtext: 'สกัดตาราง จัดหัวคอลัมน์ ตัวเลขทศนิยม และสูตรคำนวณลงชีต .xlsx ทันที',
    badge: 'OpenXML .xlsx',
    icon: FileSpreadsheet,
    step2Label: 'ตรวจสอบและแปลงเป็น Excel',
    ctaLabel: 'แปลงเป็น Excel (.xlsx) และดาวน์โหลด',
  },
  {
    id: 'word_to_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'Word เป็น PDF',
    enName: 'Word to PDF',
    title: 'แปลงเอกสาร .docx ให้เป็น PDF พร้อมตารางและรูปภาพ',
    description: 'แปลงเอกสาร Word (.docx) เป็นไฟล์ PDF โดยคงรูปแบบหน้าเดิม',
    uploadLabel: 'เลือกไฟล์ Word (.docx) ที่ต้องการแปลงเป็น PDF',
    uploadSubtext: 'แปลงไฟล์ Word เป็นเอกสาร PDF พร้อมระบบรักษาการตัดคำภาษาไทย',
    badge: 'Word → PDF',
    icon: FileText,
    
    
    step2Label: 'แปลง Word เป็น PDF',
    ctaLabel: 'แปลงเป็น PDF และดาวน์โหลด',
  },
  {
    id: 'excel_to_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'Excel เป็น PDF',
    enName: 'Excel to PDF',
    title: 'แปลงตาราง .xlsx เป็น PDF ตามกรอบ Print Layout',
    description: 'แปลงตาราง Excel (.xlsx) เป็นไฟล์ PDF จัดหน้าพอดีกระดาษ',
    uploadLabel: 'เลือกไฟล์ Excel (.xlsx, .ods, .csv) ที่ต้องการแปลงเป็น PDF',
    uploadSubtext: 'แปลงตารางคำนวณเป็นรายงาน PDF จัดหน้าอัตโนมัติ',
    badge: 'Excel → PDF',
    icon: FileSpreadsheet,
    
    
    step2Label: 'ตั้งค่าระยะขอบและกระดาษ',
    ctaLabel: 'แปลงเป็น PDF และดาวน์โหลด',
  },
  {
    id: 'ppt_to_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'PowerPoint เป็น PDF',
    enName: 'PowerPoint to PDF',
    title: 'แปลงสไลด์ .pptx ออกมาเป็นไฟล์ PDF สำหรับนำเสนอ',
    description: 'แปลงสไลด์ PowerPoint (.pptx) เป็นไฟล์ PDF พร้อมนำเสนอ',
    uploadLabel: 'เลือกไฟล์สไลด์ PowerPoint (.pptx) ที่ต้องการแปลง',
    uploadSubtext: 'แปลงทุกสไลด์เป็นหน้า PDF เพื่อพิมพ์หรือแชร์ได้อย่างปลอดภัย',
    badge: 'PPT → PDF',
    icon: FileText,
    
    
    step2Label: 'แปลงสไลด์เป็น PDF',
    ctaLabel: 'แปลงเป็น PDF และดาวน์โหลด',
  },
  {
    id: 'translate_pdf',
    category: 'convert',
    theme: 'teal',
    name: 'แปล PDF บนอุปกรณ์',
    enName: 'Translate PDF on device',
    title: 'แปลภาษาใน PDF โดยรักษารูปแบบฟอร์มเดิม ไทย อังกฤษ จีน ญี่ปุ่น',
    description: 'แปลภาษาในไฟล์ PDF พร้อมคงรูปแบบหน้า ตาราง และรูปภาพเดิม',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแปลภาษา',
    uploadSubtext: 'แปลเอกสารระหว่างไทย อังกฤษ จีน ญี่ปุ่น และภาษาอื่นๆ',
    badge: 'แปล 9 ภาษา',
    icon: Languages,
    
    
    step2Label: 'เลือกคู่ภาษาและเริ่มแปล',
    ctaLabel: 'แปลภาษาและดาวน์โหลด PDF',
  },
  {
    id: 'watermark',
    category: 'edit_sign',
    theme: 'violet',
    name: 'ใส่ลายน้ำ',
    enName: 'Add watermark',
    title: 'เพิ่มข้อความลายน้ำแบบจางๆ พร้อมตั้งค่ามุมเอียง ขนาด และสี',
    description: 'ประทับข้อความลายน้ำบนหน้า PDF ปรับมุมเอียงและสีได้ตามต้องการ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการประทับลายน้ำ',
    uploadSubtext: 'รองรับข้อความภาษาไทย/อังกฤษ ปรับขนาด ความโปร่งใส และมุมเอียงได้',
    badge: 'กันก๊อปปี้',
    icon: Stamp,
    
    
    step2Label: 'ตั้งค่าข้อความและรูปแบบลายน้ำ',
    ctaLabel: 'ประทับลายน้ำและดาวน์โหลด PDF',
  },
  {
    id: 'page_numbers',
    category: 'edit_sign',
    theme: 'violet',
    name: 'ใส่เลขหน้า',
    enName: 'Add page numbers',
    title: 'รันเลขหน้าอัตโนมัติตรงตำแหน่งบนหรือล่างของเอกสาร',
    description: 'ใส่หมายเลขหน้าอัตโนมัติ เลือกตำแหน่งและรูปแบบได้อิสระ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการรันเลขหน้า',
    uploadSubtext: 'เลือกรูปแบบเลขหน้า ตำแหน่ง และกำหนดหน้าที่ต้องการเริ่มนับได้',
    badge: 'รันเลขหน้าไทย/สากล',
    icon: Hash,
    
    
    step2Label: 'เลือกรูปแบบและตำแหน่งเลขหน้า',
    ctaLabel: 'รันเลขหน้าและดาวน์โหลด PDF',
  },
  {
    id: 'header_footer',
    category: 'edit_sign',
    theme: 'violet',
    name: 'หัวกระดาษและท้ายกระดาษ',
    enName: 'Headers and footers',
    title: 'กำหนดหัว/ท้ายกระดาษ พร้อม Placeholder {page} และ {date}',
    description: 'เพิ่มข้อความหัวกระดาษ ท้ายกระดาษ วันที่ หรือเลขหน้าอัตโนมัติ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการใส่หัวและท้ายกระดาษ',
    uploadSubtext: 'รองรับตัวแปรอัตโนมัติ {page}, {pages}, {date} จัดวางซ้าย-กลาง-ขวา',
    badge: 'หัว/ท้ายอัตโนมัติ',
    icon: FileText,
    
    
    step2Label: 'ตั้งค่าข้อความหัวและท้ายกระดาษ',
    ctaLabel: 'ประทับหัว-ท้ายกระดาษและดาวน์โหลด PDF',
  },
  {
    id: 'edit_pdf_text',
    category: 'edit_sign',
    theme: 'violet',
    name: 'แก้ไขข้อความใน PDF',
    enName: 'Edit PDF text',
    title: 'เข้าไปแก้ไขคำผิดหรือข้อความเดิม โดยใช้ฟอนต์เดิมของเอกสาร',
    description: 'คลิกแก้ไขคำผิดหรือข้อความเดิมบนไฟล์ PDF ได้โดยตรง',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการแก้ไขคำผิด',
    uploadSubtext: 'คลิกแก้ข้อความเดิมได้โดยตรง พร้อมระบบจับคู่ฟอนต์อัตโนมัติ',
    badge: 'แก้คำผิด',
    icon: FileEdit,
    
    
    step2Label: 'สตูดิโอแก้ไขข้อความ',
    ctaLabel: 'บันทึกข้อความและดาวน์โหลด PDF',
  },
  {
    id: 'remove_watermark',
    category: 'edit_sign',
    theme: 'violet',
    name: 'ลบลายน้ำ',
    enName: 'Remove watermarks',
    title: 'เลือกวัตถุที่เป็นลายน้ำแล้วค้นหาเพื่อลบออกพร้อมกันทุกหน้า',
    description: 'ตรวจจับและลบลายน้ำที่ฝังอยู่ในไฟล์ PDF ออกพร้อมกันทุกหน้า',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการลบลายน้ำออก',
    uploadSubtext: 'ลบเลเยอร์ลายน้ำ ข้อความโปร่งแสง หรือโลโก้กวนสายตาออก',
    badge: 'ลบลายน้ำกวนตา',
    icon: Eraser,
    
    
    step2Label: 'เลือกตรวจจับและลบลายน้ำ',
    ctaLabel: 'ลบลายน้ำและดาวน์โหลด PDF สะอาด',
  },
  {
    id: 'e_sign',
    category: 'edit_sign',
    theme: 'violet',
    name: 'เซ็นชื่อ PDF',
    enName: 'Sign PDF & Stamp',
    title: 'วาดลายเซ็นสด หรืออัปโหลดรูปลายเซ็นแล้วแปะลงในตำแหน่งที่ต้องการ',
    description: 'วาดลายเซ็นหรืออัปโหลดรูปลายเซ็นวางลงบนเอกสาร PDF ได้ทันที',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการเซ็นชื่อหรือประทับตรายาง',
    uploadSubtext: 'เซ็นสดด้วยเมาส์/ทัชสกรีน หรืออัปโหลดภาพตรายาง PNG ใส',
    badge: 'เซ็นสด/ตรายาง',
    icon: PenTool,
    
    
    step2Label: 'ลงนามและประทับตรายาง',
    ctaLabel: 'เปิดสตูดิโอเซ็นชื่อ & ตรายาง',
  },
  {
    id: 'stamp_image',
    category: 'edit_sign',
    theme: 'violet',
    name: 'ประทับรูปภาพ',
    enName: 'Stamp image',
    title: 'แปะรูปตราประทับบริษัท (Stamp) หรือโลโก้ลงบนเอกสาร',
    description: 'วางตราประทับบริษัทหรือโลโก้ลงบนหน้าเอกสาร PDF ตามตำแหน่งที่ต้องการ',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการประทับรูปภาพหรือตรายาง',
    uploadSubtext: 'รองรับไฟล์ภาพ PNG โปร่งใส ปรับขนาดและความโปร่งแสงได้',
    badge: 'ประทับตราบริษัท',
    icon: Stamp,
    
    
    step2Label: 'เลือกตำแหน่งและขนาดภาพประทับ',
    ctaLabel: 'ประทับรูปภาพและดาวน์โหลด PDF',
  },
  {
    id: 'retouch_watermarks',
    category: 'edit_sign',
    theme: 'violet',
    name: 'ซ่อมลายน้ำในภาพ PDF',
    enName: 'Retouch watermarks',
    title: 'รีทัชลบลายน้ำบนไฟล์เอกสารประเภทภาพสแกน',
    description: 'ระบายลบรอยลายน้ำหรือตรายางบนเอกสาร PDF ประเภทภาพสแกน',
    uploadLabel: 'เลือกไฟล์ PDF ภาพสแกนที่มีลายน้ำบนเนื้อหา',
    uploadSubtext: 'รีทัชลบรอยหมึกและลายน้ำบนภาพสแกน คืนความขาวสะอาดให้เนื้อหา',
    badge: 'รีทัชภาพสแกน',
    icon: Eraser,
    
    
    step2Label: 'ระบายลบลายน้ำบนภาพ',
    ctaLabel: 'บันทึกภาพรีทัชและดาวน์โหลด PDF',
  },
  {
    id: 'unlock',
    category: 'security',
    theme: 'indigo',
    name: 'ปลดล็อกรหัสผ่าน PDF',
    enName: 'Unlock PDF',
    title: 'ปลดล็อกไฟล์ที่ติดรหัสผ่าน หรือปลดการล็อกสิทธิ์ห้ามพิมพ์/ห้ามก็อป',
    description: 'ถอดรหัสผ่านและปลดล็อกสิทธิ์การพิมพ์หรือคัดลอกออกจากไฟล์ PDF',
    uploadLabel: 'เลือกไฟล์ PDF ที่ติดรหัสผ่านเพื่อปลดล็อก',
    uploadSubtext: 'กรอกรหัสผ่านที่ถูกต้องเพื่อถอดการล็อกและบันทึกเป็นไฟล์เปิดได้ทันที',
    badge: 'ปลดล็อกรหัส',
    icon: Unlock,
    
    
    step2Label: 'ยืนยันรหัสผ่านและปลดล็อก',
    ctaLabel: 'ปลดล็อกและดาวน์โหลด PDF',
  },
  {
    id: 'remove_metadata',
    category: 'security',
    theme: 'indigo',
    name: 'ลบข้อมูลเมตา (PDPA)',
    enName: 'Remove metadata',
    title: 'ลบประวัติการสร้าง วันที่ และข้อมูลส่วนบุคคล เพื่อความเป็นส่วนตัวสูงสุด',
    description: 'ล้างข้อมูลผู้สร้างและประวัติเอกสาร เพื่อป้องกันข้อมูลส่วนตัวรั่วไหล',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการล้างประวัติข้อมูลส่วนตัว',
    uploadSubtext: 'ล้างข้อมูลผู้สร้าง ประวัติโปรแกรม และร่องรอยการแก้ไขทั้งหมด',
    badge: 'PDPA Zero Leak',
    icon: ShieldCheck,
    
    
    step2Label: 'ตรวจสอบและล้างข้อมูลเมตา',
    ctaLabel: 'ลบข้อมูลเมตาและดาวน์โหลด PDF สะอาด',
  },
  {
    id: 'protect',
    category: 'security',
    theme: 'indigo',
    name: 'ตั้งรหัสผ่าน PDF',
    enName: 'Password-protect PDF',
    title: 'ล็อกเอกสารด้วยการเข้ารหัสมาตรฐานสูง AES-256',
    description: 'ล็อกไฟล์ PDF ด้วยรหัสผ่านมาตรฐาน AES-256 ป้องกันการเปิดอ่าน',
    uploadLabel: 'เลือกไฟล์ PDF ที่ต้องการตั้งรหัสผ่านป้องกัน',
    uploadSubtext: 'เข้ารหัสไฟล์ด้วยมาตรฐาน AES-256 ป้องกันการเปิดอ่านโดยไม่ได้รับอนุญาต',
    badge: 'เข้ารหัส AES-256',
    icon: Lock,
    
    
    step2Label: 'กำหนดรหัสผ่านเปิดเอกสาร',
    ctaLabel: 'เข้ารหัสและดาวน์โหลด PDF',
  },
  {
    id: 'repair',
    category: 'security',
    theme: 'indigo',
    name: 'ซ่อมโครงสร้าง PDF',
    enName: 'Repair PDF structure',
    title: 'ซ่อมแซมโครงสร้างไฟล์ PDF ที่ชำรุด เสีย หรือเปิดไม่ขึ้น',
    description: 'กู้คืนและซ่อมแซมไฟล์ PDF ที่เสียหายหรือเปิดไม่ได้ให้กลับมาใช้งานได้',
    uploadLabel: 'เลือกไฟล์ PDF ที่ชำรุดหรือเปิดไม่ขึ้น',
    uploadSubtext: 'สร้างโครงสร้างตาราง Cross-Reference ใหม่ และฟื้นฟูเนื้อหาหน้าที่เสียหาย',
    badge: 'กู้คืนอัจฉริยะ',
    icon: Wrench,
    
    
    step2Label: 'วิเคราะห์และซ่อมแซมโครงสร้างไฟล์',
    ctaLabel: 'ซ่อมแซมและดาวน์โหลดไฟล์สมบูรณ์',
  },
  {
    id: 'quotation_maker',
    category: 'business',
    theme: 'sky',
    name: 'สร้างใบเสนอราคา',
    enName: 'Quotation maker',
    title: 'ฟอร์มสร้างใบเสนอราคา คำนวณยอดเงิน ส่วนลด และภาษีมูลค่าเพิ่ม',
    description: 'สร้างใบเสนอราคาพร้อมคำนวณยอดรวม ส่วนลด และ VAT 7% อัตโนมัติ',
    uploadLabel: 'สร้างใบเสนอราคาใหม่ หรืออัปโหลดไฟล์ที่บันทึกไว้',
    uploadSubtext: 'ระบบคำนวณภาษีมูลค่าเพิ่ม (VAT 7%) และยอดสุทธิอัตโนมัติ พร้อมส่งออก PDF',
    badge: 'คำนวณ VAT 7%',
    icon: Calculator,
    
    
    step2Label: 'กรอกรายละเอียดใบเสนอราคา',
    ctaLabel: 'ดาวน์โหลดใบเสนอราคา (PDF)',
  },
  {
    id: 'doc_templates',
    category: 'business',
    theme: 'amber',
    name: 'แม่แบบเอกสาร',
    enName: 'Document templates (17 แบบ)',
    title: 'รวมเทมเพลตมาตรฐาน 17 รูปแบบ เช่น สัญญาจ้าง, ใบเสร็จ, หนังสือมอบอำนาจ',
    description: 'เทมเพลตเอกสารธุรกิจและกฎหมาย 17 แบบ กรอกข้อมูลแล้วส่งออก PDF ทันที',
    uploadLabel: 'เลือกเทมเพลตเอกสารธุรกิจที่ต้องการใช้งาน',
    uploadSubtext: 'รวม 17 เทมเพลตมาตรฐาน (หนังสือมอบอำนาจ, สัญญาจ้าง, ใบเสร็จ, หนังสือรับรอง)',
    badge: '17 เทมเพลต',
    icon: FileBox,
    
    
    step2Label: 'เลือกและปรับแต่งเทมเพลตเอกสาร',
    ctaLabel: 'สร้างเอกสารจากเทมเพลตและดาวน์โหลด PDF',
  },
  {
    id: 'qr_generator',
    category: 'business',
    theme: 'amber',
    name: 'สร้าง QR Code',
    enName: 'QR code generator',
    title: 'สร้างคิวอาร์โค้ดข้อความ, ลิงก์, หรือ PromptPay พร้อมส่งออก PDF/PNG',
    description: 'สร้าง QR Code สำหรับลิงก์ ข้อความ หรือ PromptPay พร้อมส่งออก PDF/PNG',
    uploadLabel: 'กรอกข้อความ ลิงก์ URL หรือเบอร์โทรศัพท์ที่ต้องการทำ QR Code',
    uploadSubtext: 'รองรับลิงก์เว็บไซต์ ข้อความธรรมดา และระบบชำระเงิน พร้อมดาวน์โหลดทันที',
    badge: 'PNG / PDF',
    icon: QrCode,
    
    
    step2Label: 'ตั้งค่าข้อความและดีไซน์ QR Code',
    ctaLabel: 'สร้าง QR Code และดาวน์โหลด',
  },
  {
    id: 'barcode_generator',
    category: 'business',
    theme: 'amber',
    name: 'สร้าง Barcode',
    enName: 'Barcode generator',
    title: 'สร้างบาร์โค้ดมาตรฐาน CODE128, EAN-13, CODE39',
    description: 'สร้างบาร์โค้ดรหัสสินค้าและเอกสารมาตรฐาน CODE128, EAN-13, CODE39',
    uploadLabel: 'กรอกรหัสตัวเลขหรือตัวอักษรสำหรับสร้างบาร์โค้ด',
    uploadSubtext: 'รองรับมาตรฐาน CODE128, EAN-13, CODE39 สำหรับสินค้าและเอกสาร',
    badge: 'CODE128/EAN-13',
    icon: Barcode,
    
    
    step2Label: 'เลือกรหัสและรูปแบบบาร์โค้ด',
    ctaLabel: 'สร้าง Barcode และดาวน์โหลด',
  },
  {
    id: 'excel_clean',
    category: 'excel',
    theme: 'teal',
    name: 'ล้างรูปแบบ & ปลดซ่อน Excel',
    enName: 'Clean & Unhide Excel',
    title: 'ล้างการจัดรูปแบบส่วนเกิน ปลดซ่อนแถว/คอลัมน์/ชีต และปรับขอบเขตข้อมูล Excel',
    description: 'ลบเซลล์ว่างที่มีรูปแบบเกินจำเป็น ปลด Hide ทุกแถว คอลัมน์ และชีต พร้อมปรับขอบเขตข้อมูล โดยคงข้อมูลและสูตรคำนวณครบถ้วน',
    uploadLabel: 'เลือกไฟล์ Excel (.xlsx / .xlsm) ที่ต้องการล้างรูปแบบและปลดซ่อน',
    uploadSubtext: 'ลบเซลล์ว่างส่วนเกิน • ปลดซ่อนแถว คอลัมน์ และชีต • ปรับ Used Range โดยคงข้อมูลและสูตรคำนวณครบถ้วน',
    badge: 'Clean & Unhide',
    icon: FileSpreadsheet,
    step2Label: 'ตั้งค่าการล้างรูปแบบและปลดซ่อน',
    ctaLabel: 'ทำความสะอาดและดาวน์โหลด Excel',
  },
];

const UPCOMING_TOOLS_PREVIEW = [
  { name: 'แปลง PDF เป็น Word / ข้อความ', enName: 'PDF to Word', desc: 'แปลงเอกสารสัญญาเป็นไฟล์ Word จัดย่อหน้าและตารางอัตโนมัติ', tag: 'Office' },
  { name: 'เซ็นชื่ออิเล็กทรอนิกส์', enName: 'e-Sign PDF', desc: 'วางลายเซ็นดิจิทัลและตราประทับบริษัทพร้อมระบุวันที่', tag: 'e-Sign' },
  { name: 'ซ่อนข้อมูลความลับ (Redact)', enName: 'Redact PDF', desc: 'คาดดำปิดทับเลขบัตรประชาชนและข้อมูลส่วนบุคคลถาวร', tag: 'PDPA' },
  { name: 'เปรียบเทียบสัญญา 2 ฉบับ', enName: 'Compare PDF', desc: 'ไฮไลท์จุดที่มีการแก้ไขข้อความระหว่างเอกสารต้นฉบับและฉบับร่าง', tag: 'Audit' },
];

/**
 * Floating White Visual Card for Image-to-PDF (Matches the exact reference design)
 */
function ImagePreviewItem({
  file,
  index,
  total,
  onDelete,
}: {
  file: File;
  index: number;
  total: number;
  onDelete: (index: number) => void;
}) {
  const [previewUrl, setPreviewUrl] = useState<string>('');

  useEffect(() => {
    const url = URL.createObjectURL(file);
    setPreviewUrl(url);
    return () => {
      URL.revokeObjectURL(url);
    };
  }, [file]);

  return (
    <div
      data-id={index}
      className="sortable-file-card group relative bg-white rounded-2xl p-5 transition-all duration-200 flex flex-col items-center select-none cursor-grab active:cursor-grabbing shadow-[0_2px_12px_rgba(15,23,42,0.06)] hover:shadow-[0_8px_24px_rgba(20,184,166,0.18)] border border-white hover:border-teal-300 hover:-translate-y-0.5"
    >
      {/* Top Order Badge with Drag Grip */}
      <div className="absolute top-3 left-3 z-10 flex items-center gap-1 bg-teal-600 text-white text-[10px] font-mono font-bold px-2 py-0.5 rounded-full shadow-xs cursor-grab">
        <GripVertical size={11} className="text-white/80" />
        <span>#{index + 1}</span>
      </div>

      {/* Hover Action Controls (Delete Only - No Arrow Buttons) */}
      <div className="absolute top-2.5 right-2.5 z-10 flex items-center gap-1 opacity-0 group-hover:opacity-100 transition-opacity bg-white/95 backdrop-blur-xs px-1.5 py-1 rounded-xl shadow-sm border border-slate-200/80">
        <button
          type="button"
          data-no-drag="true"
          onClick={e => {
            e.stopPropagation();
            onDelete(index);
          }}
          title="ลบรูปภาพนี้"
          aria-label={`ลบรูปภาพ ${file.name}`}
          className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 cursor-pointer"
        >
          <Trash2 size={13} aria-hidden="true" />
        </button>
      </div>

      {/* Inner A4 Paper Sheet Frame */}
      <div className="w-[140px] h-[196px] bg-white shadow-[0_2px_10px_rgba(0,0,0,0.10)] border border-slate-200/80 flex items-center justify-center overflow-hidden p-1.5">
        {previewUrl ? (
          <img src={previewUrl} alt={file.name} className="w-full h-full object-contain pointer-events-none" />
        ) : (
          <ImageIcon className="text-slate-300" size={28} aria-hidden="true" />
        )}
      </div>

      {/* Centered Filename Below Paper Sheet */}
      <p className="mt-3.5 text-xs text-slate-700 font-medium truncate w-full text-center px-1" title={file.name}>
        {file.name}
      </p>
      <span className="text-[10px] font-mono text-slate-400 mt-0.5">
        {(file.size / 1024).toFixed(0)} KB
      </span>
    </div>
  );
}

/**
 * Dashed Placeholder Slot Card (Shows exact insertion target and shifts other cards aside like iLovePDF)
 */
function DashedPlaceholderCard({
  label = 'วางไฟล์ที่นี่เพื่อแทรก',
  sublabel = 'ไฟล์เดิมจะถูกเลื่อนถอยไปด้านหลัง',
  onDragOver,
  onDrop,
}: {
  label?: string;
  sublabel?: string;
  onDragOver: (e: React.DragEvent) => void;
  onDrop: (e: React.DragEvent) => void;
}) {
  return (
    <div
      onDragOver={onDragOver}
      onDrop={onDrop}
      className="min-h-[285px] w-full rounded-2xl border-2 border-dashed border-rose-400 bg-rose-50/50 flex flex-col items-center justify-center p-5 transition-all duration-200 animate-pulse select-none cursor-copy"
    >
      <div className="w-12 h-12 rounded-2xl bg-rose-100 text-rose-600 flex items-center justify-center mb-2.5 shadow-xs">
        <Move size={22} className="animate-bounce" />
      </div>
      <span className="text-xs font-extrabold text-rose-700">{label}</span>
      <span className="text-[10px] text-rose-500 mt-1 text-center font-medium">{sublabel}</span>
    </div>
  );
}

/**
 * Floating White Visual Card for Merge PDF (Renders actual Page 1 of each uploaded PDF file)
 */
function PdfFileThumbnailCard({
  file,
  index,
  total,
  rotation = 0,
  onRotate,
  onDelete,
  onZoom,
}: {
  file: File;
  index: number;
  total: number;
  rotation?: number;
  onRotate: (index: number) => void;
  onDelete: (index: number) => void;
  onZoom: (file: File, pageNumber: number, title: string) => void;
}) {
  const [filePages, setFilePages] = useState<number | null>(null);
  const [thumbnailUrl, setThumbnailUrl] = useState<string>('');

  useEffect(() => {
    let isCancelled = false;
    (async () => {
      try {
        const arrayBuffer = await file.slice(0).arrayBuffer();
        const pdfDoc = await pdfjs.getDocument({ data: arrayBuffer }).promise;
        if (isCancelled) return;
        setFilePages(pdfDoc.numPages);

        const page = await pdfDoc.getPage(1);
        const viewport = page.getViewport({ scale: 1.0 });
        const canvas = document.createElement('canvas');
        canvas.width = viewport.width;
        canvas.height = viewport.height;
        const ctx = canvas.getContext('2d');
        if (ctx) {
          await (page.render as any)({ canvasContext: ctx, viewport }).promise;
          if (isCancelled) return;
          const dataUrl = canvas.toDataURL('image/jpeg', 0.85);
          setThumbnailUrl(dataUrl);
        }
      } catch (e) {
        console.warn('Thumbnail generation failed for', file.name, e);
      }
    })();

    return () => {
      isCancelled = true;
    };
  }, [file]);

  // "357.14 KB - 1 pages" (≥ 1 MB แสดงเป็น MB)
  const sizeLabel = file.size >= 1024 * 1024 ? `${(file.size / 1024 / 1024).toFixed(2)} MB` : `${(file.size / 1024).toFixed(2)} KB`;

  return (
    <div data-id={index} className="pdf-file-card pdf-merge-item sortable-file-card" title="">
      {/* tooltip เหนือการ์ด: ขนาดไฟล์ - จำนวนหน้า */}
      <div className="pdf-file-card__tip" data-testid="file-card-tooltip" role="tooltip">
        {sizeLabel} - {filePages === null ? '…' : filePages} pages
      </div>

      {/* ปุ่มวงกลมมุมขวาบน: ซูม / หมุน / ลบ */}
      <div className="pdf-file-card__actions">
        <button type="button" data-no-drag="true" onClick={() => onZoom(file, 1, file.name)}
          title="ดูภาพขยาย" aria-label={`ดูภาพขยาย ${file.name}`} className="pdf-file-card__btn">
          <ZoomIn size={14} aria-hidden="true" />
        </button>
        <button type="button" data-no-drag="true" onClick={e => { e.stopPropagation(); onRotate(index); }}
          title="หมุน 90° ตามเข็มนาฬิกา" aria-label={`หมุนไฟล์ ${file.name} 90 องศา`} className="pdf-file-card__btn">
          <RotateCw size={14} aria-hidden="true" />
        </button>
        <button type="button" data-no-drag="true" onClick={e => { e.stopPropagation(); onDelete(index); }}
          title="ลบไฟล์นี้ออกจากรายการ" aria-label={`ลบไฟล์ ${file.name}`} className="pdf-file-card__btn">
          <X size={14} aria-hidden="true" />
        </button>
      </div>

      {/* thumbnail หน้าแรก */}
      <div className="pdf-file-card__thumb">
        {thumbnailUrl ? (
          <img src={thumbnailUrl} alt={file.name} draggable={false}
            style={{ transform: `rotate(${rotation}deg)` }} />
        ) : (
          <RefreshCw size={16} className="animate-spin text-slate-400" aria-hidden="true" />
        )}
      </div>

      {/* ชื่อไฟล์ */}
      <p className="pdf-file-card__name" title={file.name}>{file.name}</p>
    </div>
  );
}


export default function PdfTools() {
  const navigate = useNavigate();
  const { toolId } = useParams<{ toolId?: string }>();

  // Determine active tool from route parameter (e.g. /tools/pdf/merge or /tools/pdf/split)
  const validTool = useMemo(() => {
    if (!toolId) return null;
    const normalized = toolId.replace(/-/g, '_') as ToolType;
    // รองรับลิงก์เดิม /tools/pdf/organize โดยเปิดเป็นโหมดรวมเป็นหน้าในเครื่องมือรวมไฟล์ PDF
    if (normalized === 'organize') return 'merge' as ToolType;
    return TOOL_CATALOG.find(t => t.id === normalized) ? normalized : null;
  }, [toolId]);

  const [activeTool, setActiveTool] = useState<ToolType>(() => validTool || 'merge');
  // โหมดย่อยใน "รวมไฟล์ PDF": 'files' = รวมเป็นไฟล์ PDF, 'pages' = รวม/จัดเรียงเป็นหน้า PDF (ฟังก์ชันจัดเรียงเดิม)
  const [mergeMode, setMergeMode] = useState<'files' | 'pages'>(() =>
    toolId?.replace(/-/g, '_') === 'organize' ? 'pages' : 'files'
  );
  const isMergeFilesMode = activeTool === 'merge' && mergeMode === 'files';
  const isMergePagesMode = activeTool === 'merge' && mergeMode === 'pages';
  const loadedOrganizeFilesRef = useRef<File[]>([]);
  const organizeDocPagesCountRef = useRef(0);
  // If no toolId is in the URL (/tools/pdf), viewMode defaults to 'hub' (หน้าหลักตามรูปภาพ)
  const viewMode: 'workspace' | 'hub' = validTool ? 'workspace' : 'hub';

  useEffect(() => {
    if (validTool) {
      setActiveTool(validTool);
      if (toolId?.replace(/-/g, '_') === 'organize') {
        setMergeMode('pages');
      }
    }
  }, [validTool, toolId]);

  const goToHub = () => {
    loadedOrganizeFilesRef.current = [];
    setFiles([]);
    setMergeAddSlotIndex(null);
    setOrganizeAddSlotIndex(null);
    setOrganizeDocPages([]);
    setOrganizeHistory({ past: [], present: [], future: [] });
    navigate('/');
  };
  const [hubCategory, setHubCategory] = useState<'all' | 'favorites' | ToolCategory>('all');
  const [toolSearch, setToolSearch] = useState('');
  const [favoriteTools, setFavoriteTools] = useState<ToolType[]>(() => {
    try {
      const saved = localStorage.getItem('qs_pdf_favorite_tools');
      // ตัดเครื่องมือที่ถูกนำออกแล้ว (เช่น กรอกแบบฟอร์ม/สร้างฟอร์ม/แก้ข้อความสแกน) ออกจากรายการติดดาวที่จำไว้
      if (saved) return (JSON.parse(saved) as ToolType[]).filter(id => TOOL_CATALOG.some(t => t.id === id));
    } catch {
      // ignore storage errors
    }
    return ['merge', 'split', 'compress'];
  });

  const toggleFavorite = (toolId: ToolType, e?: React.MouseEvent) => {
    if (e) e.stopPropagation();
    setFavoriteTools(prev => {
      const next = prev.includes(toolId) ? prev.filter(id => id !== toolId) : [...prev, toolId];
      try {
        localStorage.setItem('qs_pdf_favorite_tools', JSON.stringify(next));
      } catch {
        // ignore storage errors
      }
      return next;
    });
  };

  // Core States
  const [files, setFiles] = useState<File[]>([]);
  const [rangesStr, setRangesStr] = useState('');
  const [splitMode, setSplitMode] = useState<'ranges' | 'fixed' | 'burst'>('ranges');
  const [splitFixedEvery, setSplitFixedEvery] = useState<number>(1);
  const [splitMergeRanges, setSplitMergeRanges] = useState<boolean>(false);
  const [deleteStr, setDeleteStr] = useState('');
  const [orderStr, setOrderStr] = useState('');
  const [isProcessing, setIsProcessing] = useState(false);

  // Organize PDF Drag & Drop States
  const [organizePages, setOrganizePages] = useState<number[]>([]);
  // Advanced Multi-Source Organize PDF States (True Page Insertion & Reordering)
  const [organizeDocPages, setOrganizeDocPages] = useState<PageModel[]>([]);
  const [organizeHistory, setOrganizeHistory] = useState<HistoryStack>({ past: [], present: [], future: [] });
  const [insertModalState, setInsertModalState] = useState<{
    isOpen: boolean;
    mode: 'insert' | 'replace';
    targetSlot: number;
  }>({
    isOpen: false,
    mode: 'insert',
    targetSlot: 0,
  });
  const [organizeImageFitPolicy, setOrganizeImageFitPolicy] = useState<'fit_a4' | 'original_size'>('fit_a4');
  const [isInitializingOrganize, setIsInitializingOrganize] = useState(false);
  const [draggedPageIndex, setDraggedPageIndex] = useState<number | null>(null);
  const [dragOverPageIndex, setDragOverPageIndex] = useState<number | null>(null);

  // Merge & Images File Drag & Drop States (Live Displace like iLovePDF)
  const [draggedFileIndex, setDraggedFileIndex] = useState<number | null>(null);
  const [dragOverFileIndex, setDragOverFileIndex] = useState<number | null>(null);
  const [fileRotations, setFileRotations] = useState<{ [fileIndex: number]: number }>({});
  // ตำแหน่งการ์ด "+ เพิ่มไฟล์ PDF" ในหน้ารวมไฟล์ (null = อยู่ท้ายสุดเสมอ, ตัวเลข = ตำแหน่งที่ผู้ใช้ลากไปวาง)
  const [mergeAddSlotIndex, setMergeAddSlotIndex] = useState<number | null>(null);
  // ตำแหน่งการ์ด "+ แทรกหน้า" ในโหมดรวมเป็นหน้า (null = อยู่ท้ายสุดเสมอ, ตัวเลข = ตำแหน่งที่ผู้ใช้ลากไปวาง)
  const [organizeAddSlotIndex, setOrganizeAddSlotIndex] = useState<number | null>(null);
  const [showToolSwitcher, setShowToolSwitcher] = useState(false);

  // Rotation State
  const [pageRotations, setPageRotations] = useState<{ [pageIndex: number]: number }>({});

  // Image to PDF Options
  const [imgPageSize, setImgPageSize] = useState<'fit_a4' | 'original'>('fit_a4');

  // PDF to Images States
  const [p2iFormat, setP2iFormat] = useState<'png' | 'jpeg'>('png');
  const [p2iScale, setP2iScale] = useState<number>(1.5);
  const [p2iImages, setP2iImages] = useState<{ pageNum: number; name: string; blob: Blob; dataUrl: string }[]>([]);
  const [p2iZipBlob, setP2iZipBlob] = useState<Blob | null>(null);

  // Compress PDF States
  const [compressLevel, setCompressLevel] = useState<'basic' | 'strong' | 'extreme'>('strong');
  const [compressResult, setCompressResult] = useState<{ originalSize: number; compressedSize: number; ratio: number } | null>(null);

  // Page Numbers States
  const [pnFormat, setPnFormat] = useState<'page_of_total_th' | 'page_th' | 'page_of_total_en' | 'page_en' | 'raw_number'>('page_of_total_th');
  const [pnPosition, setPnPosition] = useState<PageNumberPosition>('bottom-center');
  const [pnFontSize, setPnFontSize] = useState<number>(11);
  const [pnStartPage, setPnStartPage] = useState<number>(1);
  const [pnMargin] = useState<number>(25);

  // Password Protect States
  const [protectPassword, setProtectPassword] = useState('');
  const [protectConfirmPassword, setProtectConfirmPassword] = useState('');
  const [protectShowPassword, setProtectShowPassword] = useState(false);
  const [protectAlgorithm, setProtectAlgorithm] = useState<'AES-256' | 'RC4'>('AES-256');
  const [protectStatus, setProtectStatus] = useState<string | null>(null);

  // Password Unlock States
  const [unlockPassword, setUnlockPassword] = useState('');
  const [unlockShowPassword, setUnlockShowPassword] = useState(false);
  const [unlockStatus, setUnlockStatus] = useState<string | null>(null);
  const [unlockedPreviewFile, setUnlockedPreviewFile] = useState<File | null>(null);
  const [unlockEncryptionInfo, setUnlockEncryptionInfo] = useState<{
    status: 'not_encrypted' | 'owner_locked' | 'user_password_required';
    isEncrypted: boolean;
  } | null>(null);
  const [isCheckingUnlockEncryption, setIsCheckingUnlockEncryption] = useState(false);

  // File Repair & Recovery States
  const [repairDiagnosis, setRepairDiagnosis] = useState<RepairDiagnosis | null>(null);
  const [isDiagnosing, setIsDiagnosing] = useState(false);
  const [deepScanResult, setDeepScanResult] = useState<DeepScanResult | null>(null);
  const [isDeepScanning, setIsDeepScanning] = useState(false);
  const [deepScanProgress, setDeepScanProgress] = useState(0);

  // New Tools States: Crop, Remove Blank, N-Up, Long Image
  const [cropMargins, setCropMargins] = useState<CropMargins>({ topMm: 10, bottomMm: 10, leftMm: 10, rightMm: 10 });
  const [removeBlankResult, setRemoveBlankResult] = useState<{ removedPages: number[]; remainingCount: number } | null>(null);
  const [detectedBlankPages, setDetectedBlankPages] = useState<number[]>([]);
  const [isScanningBlanks, setIsScanningBlanks] = useState(false);
  const [nUpLayout, setNUpLayout] = useState<'2-up' | '4-up'>('2-up');
  const [longImageResult, setLongImageResult] = useState<{ url: string; width: number; height: number; pageCount: number } | null>(null);

  // New Suite States: Grayscale, Extract Text, Extract Images, Header/Footer, Stamp, Metadata
  const [headerFooterOptions, setHeaderFooterOptions] = useState<HeaderFooterOptions>({
    headerLeft: '',
    headerCenter: '',
    headerRight: 'หน้า {page} / {pages}',
    footerLeft: 'เอกสารภายในบริษัท',
    footerCenter: '',
    footerRight: '{date}',
    fontSize: 9,
    margin: 25
  });
  const [stampFile, setStampFile] = useState<File | null>(null);
  const [stampPreviewUrl, setStampPreviewUrl] = useState<string | null>(null);
  const [stampOptions, setStampOptions] = useState<StampOptions>({
    position: 'bottom-right',
    scalePercent: 40,
    opacity: 0.85,
    margin: 30,
    allPages: true
  });
  const [extractedTextResult, setExtractedTextResult] = useState<{ text: string; charCount: number; pageCount: number } | null>(null);
  /** ดึงข้อความ: ไฟล์ที่ผลล่าสุดมาจาก (ดูตัวอย่างแล้วดาวน์โหลดไม่ต้องดึงซ้ำ) + หน้าต่างดูตัวอย่าง */
  const [extractedTextKey, setExtractedTextKey] = useState<string | null>(null);
  const [textPreviewOpen, setTextPreviewOpen] = useState(false);
  const [extractBusy, setExtractBusy] = useState(false);

  // 56 Tools Suite Expanded States
  const [resizePageFormat, setResizePageFormat] = useState<'a3' | 'a4' | 'a5' | 'letter' | 'legal'>('a4');
  const [splitMaxMb, setSplitMaxMb] = useState<number>(10);
  const [qrInputText, setQrInputText] = useState('https://qs-accounting.com');
  const [qrMode, setQrMode] = useState<'text' | 'promptpay' | 'wifi'>('text');
  const [qrPromptPayId, setQrPromptPayId] = useState('');
  const [qrPromptPayAmount, setQrPromptPayAmount] = useState('');
  const [qrWifiSsid, setQrWifiSsid] = useState('');
  const [qrWifiPassword, setQrWifiPassword] = useState('');
  const [qrWifiSecurity, setQrWifiSecurity] = useState<'WPA' | 'WEP' | 'nopass'>('WPA');
  // Excel Clean & Unhide states
  const [excelCleanOptions, setExcelCleanOptions] = useState<ExcelCleanOptions>(DEFAULT_EXCEL_CLEAN_OPTIONS);
  const [excelCleanResult, setExcelCleanResult] = useState<ExcelCleanResult | null>(null);
  // PDF to Excel states
  const hasEnvGeminiKey = Boolean((import.meta as any)?.env?.VITE_GEMINI_API_KEY);
  const [pdfToExcelSheetMode, setPdfToExcelSheetMode] = useState<'merge' | 'per_page'>('merge');
  const [pdfToExcelAutoSum, setPdfToExcelAutoSum] = useState<boolean>(true);
  const [pdfToExcelGeminiKey, setPdfToExcelGeminiKey] = useState<string>(() => {
    try { return localStorage.getItem('qs_gemini_api_key') || ''; } catch { return ''; }
  });
  const [pdfToExcelOcrMode, setPdfToExcelOcrMode] = useState<'offline' | 'ai'>(() => {
    try {
      return hasEnvGeminiKey || Boolean(localStorage.getItem('qs_gemini_api_key')) ? 'ai' : 'offline';
    } catch {
      return hasEnvGeminiKey ? 'ai' : 'offline';
    }
  });
  const [pdfToExcelProgress, setPdfToExcelProgress] = useState<string>('');
  const [pdfToExcelSummary, setPdfToExcelSummary] = useState<PdfToExcelResult['summary'] | null>(null);
  const [barcodeInputText, setBarcodeInputText] = useState('QS20261120001');
  const [barcodeFormat, setBarcodeFormat] = useState('CODE128');
  // ใบเสนอราคา: ข้อมูลทั้งฟอร์ม (บริษัท/ผู้ขาย/การชำระเงิน จำไว้ในเบราว์เซอร์ — ดู QuotationForm)
  const [quoteData, setQuoteData] = useState<QuotationFormValue>(createDefaultQuotation);
  const [selectedTemplate, setSelectedTemplate] = useState('power_of_attorney');
  // ใบเสร็จรับเงิน / ใบสำคัญรับเงิน + ต้นฉบับ / สำเนา
  const [receiptKind, setReceiptKind] = useState<ReceiptKind>('receipt');
  const [receiptCopy, setReceiptCopy] = useState<'original' | 'copy'>('original');
  const [receiptData, setReceiptData] = useState<ReceiptData>(() => createDefaultReceipt('receipt'));
  /** เปลี่ยนประเภท → เลขที่เป็นเลขถัดไปของประเภทนั้น (RC… / RV…) */
  const [billingData, setBillingData] = useState<BillingNoteData>(() => createDefaultBillingNote());
  const [billingHeader, setBillingHeader] = useState(() => loadBillingHeader());
  const changeReceiptKind = (k: ReceiptKind) => {
    setReceiptKind(k);
    setReceiptData(d => ({ ...d, docNo: nextReceiptNo(k) }));
  };
  // ข้อสัญญาเช่าอาคาร (แก้ไขได้ — จำไว้ในเบราว์เซอร์)
  const [rentClauses, setRentClauses] = useState<string[]>(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('qs.template.rent_contract.clauses') || 'null');
      if (Array.isArray(saved) && saved.every(x => typeof x === 'string') && saved.length) return saved;
    } catch { /* ใช้ค่าเริ่มต้น */ }
    return [...DEFAULT_RENT_CLAUSES];
  });
  useEffect(() => {
    try { localStorage.setItem('qs.template.rent_contract.clauses', JSON.stringify(rentClauses)); } catch { /* ไม่จำก็ได้ */ }
  }, [rentClauses]);
  // แม่แบบทางการที่แก้ไข/กรอกได้ (สัญญาจ้างบริการ, MOU, PDPA, ใบเสร็จชั่วคราว, ใบสำคัญจ่าย, ประนีประนอม, ใบลา, กู้ยืม) — จำแยกตามแม่แบบ
  const [formalEdits, setFormalEdits] = useState<Record<string, FormalDocSpec>>({});
  const formalSpecFor = (tpl: string): FormalDocSpec | null => formalEdits[tpl] ?? loadFormalSpec(tpl);
  const changeFormalSpec = (tpl: string, spec: FormalDocSpec) => {
    setFormalEdits(prev => ({ ...prev, [tpl]: spec }));
    saveFormalSpec(tpl, spec);
  };
  const resetFormalSpec = (tpl: string) => {
    clearFormalSpec(tpl);
    if (FORMAL_SPECS[tpl]) setFormalEdits(prev => ({ ...prev, [tpl]: cloneSpec(FORMAL_SPECS[tpl]) }));
  };
  // ข้อสัญญาจ้างแรงงาน (แก้ไขได้ — จำไว้ในเบราว์เซอร์)
  const [employClauses, setEmployClauses] = useState<string[]>(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('qs.template.employment_contract.clauses') || 'null');
      if (Array.isArray(saved) && saved.every(x => typeof x === 'string') && saved.length) return saved;
    } catch { /* ใช้ค่าเริ่มต้น */ }
    return [...DEFAULT_EMPLOYMENT_CLAUSES];
  });
  useEffect(() => {
    try { localStorage.setItem('qs.template.employment_contract.clauses', JSON.stringify(employClauses)); } catch { /* ไม่จำก็ได้ */ }
  }, [employClauses]);
  const [existingMetaPreview, setExistingMetaPreview] = useState<{
    title: string;
    author: string;
    subject: string;
    keywords: string;
    producer: string;
    creator: string;
  } | null>(null);
  /** ข้อมูลเมตาที่ตรวจพบแสดงแบบเบลอบนหน้าจอ (PDPA) — กดปุ่มรูปตาเพื่อดูชั่วคราว */
  const [metaRevealed, setMetaRevealed] = useState(false);
  /** เบลอข้อมูลส่วนบุคคล (เลขประจำตัว/เบอร์โทร) ในเนื้อหาไฟล์ที่ดาวน์โหลดด้วย */
  const [metaBlurSensitive, setMetaBlurSensitive] = useState(true);
  const [metaBlurResult, setMetaBlurResult] = useState<{ regions: number; removed: number; unremoved: number } | null>(null);

  // Dynamic tool options states
  const [qrResultUrl, setQrResultUrl] = useState('');
  const [editTextPage, setEditTextPage] = useState(1);
  const [editTextTarget, setEditTextTarget] = useState('');
  const [editTextReplacement, setEditTextReplacement] = useState('ข้อความใหม่ที่แก้ไขแล้ว');
  const [ocrLang, setOcrLang] = useState<'tha+eng' | 'tha' | 'eng'>('tha+eng');
  const [ocrProgress, setOcrProgress] = useState<{ pct: number; status: string } | null>(null);
  const [ocrSearchablePdfBlob, setOcrSearchablePdfBlob] = useState<Blob | null>(null);
  const [ocrEngineUsed, setOcrEngineUsed] = useState<string | null>(null);
  const [copiedTextToast, setCopiedTextToast] = useState(false);
  const [translateTargetLang, setTranslateTargetLang] = useState('th');
  /** ผลแปลล่าสุด (จำตามไฟล์ + ภาษา — ดูตัวอย่างแล้วดาวน์โหลดไม่ต้องแปลซ้ำ) */
  const [translateResult, setTranslateResult] = useState<(BrowserTranslateResult & { key: string }) | null>(null);
  const [translateBusy, setTranslateBusy] = useState(false);
  const [translateProgress, setTranslateProgress] = useState('');
  const [translatePreview, setTranslatePreview] = useState<{ bytes: Uint8Array; fileName: string } | null>(null);
  const [compareFile2, setCompareFile2] = useState<File | null>(null);
  const [compareResult, setCompareResult] = useState<{
    diffPercent: number;
    pageCountA: number;
    pageCountB: number;
    changedPages: number[];
    diffDetails: string[];
    summary: string;
    pages: ComparePageView[];
    changes: CompareChange[];
  } | null>(null);
  const [isBuildingCompareReport, setIsBuildingCompareReport] = useState(false);
  // หน้าจอเปรียบเทียบแบบวางคู่กัน (A | B)
  const [selectedCompareChangeId, setSelectedCompareChangeId] = useState<string | null>(null);
  const [compareSyncScroll, setCompareSyncScroll] = useState(true);
  const [compareZoom, setCompareZoom] = useState<{ A: number; B: number }>({ A: 100, B: 100 });
  const [compareSearch, setCompareSearch] = useState('');
  const compareScrollRefs = useRef<{ A: HTMLDivElement | null; B: HTMLDivElement | null }>({ A: null, B: null });
  const comparePageRefs = useRef<{ A: Map<number, HTMLDivElement>; B: Map<number, HTMLDivElement> }>({ A: new Map(), B: new Map() });
  // กันไม่ให้การเลื่อนอัตโนมัติไปกระตุ้นการเลื่อนพร้อมกันวนกลับ
  const compareIgnoreScrollUntil = useRef<{ A: number; B: number }>({ A: 0, B: 0 });
  const [imgCompressQuality, setImgCompressQuality] = useState(75);
  const [imgCompressMaxDim, setImgCompressMaxDim] = useState(1920);
  const [imgCompressResult, setImgCompressResult] = useState<{
    originalSize: number;
    compressedSize: number;
    ratio: number;
  } | null>(null);
  const [scanContrastLevel, setScanContrastLevel] = useState<'high' | 'bw' | 'normal'>('high');
  const [pdfToWordLayout, setPdfToWordLayout] = useState<'reflow' | 'exact'>('exact');
  const [pdfToWordProgress, setPdfToWordProgress] = useState<string>('');
  const [retouchBrushSize, setRetouchBrushSize] = useState(40);
  const [singleImagePreviewUrl, setSingleImagePreviewUrl] = useState<string>('');

  // Live Generator States
  const [liveQrSvg, setLiveQrSvg] = useState<string>('');
  const [liveBarcodeSvg, setLiveBarcodeSvg] = useState<string>('');

  // Auto-load existing PDF metadata when opening remove_metadata
  useEffect(() => {
    // เปลี่ยนไฟล์/เครื่องมือ → กลับไปเบลอเสมอ
    setMetaRevealed(false);
    setMetaBlurResult(null);
    if (activeTool === 'remove_metadata' && files.length > 0 && /\.pdf$/i.test(files[0].name)) {
      let cancelled = false;
      readPdfMetadata(files[0])
        .then(meta => {
          if (cancelled) return;
          setExistingMetaPreview({
            title: meta.title || '',
            author: meta.author || '',
            subject: meta.subject || '',
            keywords: meta.keywords || '',
            producer: meta.producer || '',
            creator: meta.creator || '',
          });
        })
        .catch(() => {
          if (!cancelled) setExistingMetaPreview(null);
        });
      return () => { cancelled = true; };
    } else {
      setExistingMetaPreview(null);
    }
  }, [activeTool, files]);

  const qrResolved = useMemo(() => {
    if (qrMode === 'promptpay') {
      const digits = qrPromptPayId.replace(/\D/g, '');
      const rawAmt = qrPromptPayAmount.replace(/,/g, '').trim();
      let amountNum: number | undefined;
      if (rawAmt) {
        const parsed = Number(rawAmt);
        if (!Number.isFinite(parsed) || parsed <= 0) {
          return {
            payload: null as string | null,
            error: 'จำนวนเงินไม่ถูกต้อง กรุณากรอกตัวเลขที่มากกว่า 0 หรือเว้นว่างไว้',
            pdfHeading: 'QR Code ชำระเงินพร้อมเพย์ (PromptPay)',
            pdfSubtitle: '',
            fileStem: 'promptpay_qr',
            promptPayLabel: '',
            detectedPromptPay: null as { id: string; amount: string } | null,
          };
        }
        amountNum = Math.round(parsed * 100) / 100;
      }
      const payload = buildPromptPayPayload(qrPromptPayId, amountNum);
      if (!payload) {
        return {
          payload: null as string | null,
          error: digits.length === 0
            ? 'กรุณากรอกเบอร์มือถือ 10 หลัก, เลขบัตรประชาชน/ผู้เสียภาษี 13 หลัก หรือ e-Wallet 15 หลัก'
            : 'รูปแบบเลขพร้อมเพย์ไม่ถูกต้อง — ต้องเป็นเบอร์มือถือ 10 หลัก (ขึ้นต้นด้วย 0), เลขประจำตัว 13 หลัก หรือ e-Wallet 15 หลัก',
          pdfHeading: 'QR Code ชำระเงินพร้อมเพย์ (PromptPay)',
          pdfSubtitle: '',
          fileStem: 'promptpay_qr',
          promptPayLabel: '',
          detectedPromptPay: null as { id: string; amount: string } | null,
        };
      }
      let targetKind = 'e-Wallet (15 หลัก)';
      let displayId = digits;
      if (digits.length === 10 && digits.startsWith('0')) {
        targetKind = 'เบอร์มือถือ';
        displayId = `${digits.slice(0, 3)}-${digits.slice(3, 6)}-${digits.slice(6)}`;
      } else if (digits.length === 11 && digits.startsWith('66')) {
        targetKind = 'เบอร์มือถือ';
        const local = `0${digits.slice(2)}`;
        displayId = `${local.slice(0, 3)}-${local.slice(3, 6)}-${local.slice(6)}`;
      } else if (digits.length === 13) {
        targetKind = 'เลขบัตรประชาชน / ผู้เสียภาษี';
        displayId = `${digits.slice(0, 1)}-${digits.slice(1, 5)}-${digits.slice(5, 10)}-${digits.slice(10, 12)}-${digits.slice(12)}`;
      }
      const amtText = amountNum
        ? `ยอดชำระ ${amountNum.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} บาท`
        : 'ไม่ระบุยอดเงิน (ผู้โอนกรอกเอง)';
      return {
        payload,
        error: null as string | null,
        pdfHeading: 'QR Code ชำระเงินพร้อมเพย์ (PromptPay)',
        pdfSubtitle: `พร้อมเพย์ (${targetKind}): ${displayId} • ${amtText}`,
        fileStem: `promptpay_${digits}`,
        promptPayLabel: `${targetKind} ${displayId} • ${amtText}`,
        detectedPromptPay: null as { id: string; amount: string } | null,
      };
    }

    if (qrMode === 'wifi') {
      const payload = buildWifiQrPayload(qrWifiSsid, qrWifiPassword, qrWifiSecurity);
      if (!payload) {
        return {
          payload: null as string | null,
          error: 'กรุณากรอกชื่อเครือข่าย Wi-Fi (SSID)',
          pdfHeading: 'QR Code เชื่อมต่อ Wi-Fi',
          pdfSubtitle: '',
          fileStem: 'wifi_qr',
          promptPayLabel: '',
          detectedPromptPay: null as { id: string; amount: string } | null,
        };
      }
      return {
        payload,
        error: null as string | null,
        pdfHeading: 'QR Code เชื่อมต่อ Wi-Fi',
        pdfSubtitle: `เครือข่าย Wi-Fi: ${qrWifiSsid.trim()} (${qrWifiSecurity === 'nopass' ? 'ไม่ใช้รหัสผ่าน' : qrWifiSecurity})`,
        fileStem: `wifi_${qrWifiSsid.trim().replace(/[^a-zA-Z0-9_-]/g, '_') || 'network'}`,
        promptPayLabel: '',
        detectedPromptPay: null as { id: string; amount: string } | null,
      };
    }

    const trimmed = qrInputText.trim();
    const ppUrlMatch = trimmed.match(/promptpay\.io\/([0-9-]+)(?:\/([0-9.]+))?/i);
    const detectedPromptPay = ppUrlMatch
      ? { id: ppUrlMatch[1], amount: ppUrlMatch[2] || '' }
      : null;

    if (!trimmed) {
      return {
        payload: null as string | null,
        error: 'กรุณากรอกข้อความหรือ URL สำหรับสร้าง QR Code',
        pdfHeading: 'QR Code Document',
        pdfSubtitle: undefined as string | undefined,
        fileStem: 'qrcode',
        promptPayLabel: '',
        detectedPromptPay,
      };
    }
    return {
      payload: trimmed,
      error: null as string | null,
      pdfHeading: 'QR Code Document',
      pdfSubtitle: undefined as string | undefined,
      fileStem: 'qrcode',
      promptPayLabel: '',
      detectedPromptPay,
    };
  }, [qrMode, qrPromptPayId, qrPromptPayAmount, qrWifiSsid, qrWifiPassword, qrWifiSecurity, qrInputText]);

  useEffect(() => {
    if (activeTool !== 'qr_generator') return;
    if (!qrResolved.payload) {
      setLiveQrSvg('');
      return;
    }
    let cancelled = false;
    generateQrCodeSvg(qrResolved.payload)
      .then(svg => {
        if (!cancelled) setLiveQrSvg(svg);
      })
      .catch(err => {
        console.error('[QR Preview]', err);
        if (!cancelled) setLiveQrSvg('');
      });
    return () => { cancelled = true; };
  }, [activeTool, qrResolved.payload]);

  useEffect(() => {
    if (activeTool === 'barcode_generator') {
      try {
        const svg = generateBarcodeSvg(barcodeInputText || 'QS20261120001', barcodeFormat);
        setLiveBarcodeSvg(svg);
      } catch (err) {
        console.error(err);
      }
    }
  }, [activeTool, barcodeInputText, barcodeFormat]);

  // Safe Clipboard Helper: works on HTTPS/localhost AND non-HTTPS LAN IPs (http://192.168.7.124:3004)
  const copyTextSafe = async (text: string): Promise<boolean> => {
    if (!text) return false;
    try {
      if (typeof navigator !== 'undefined' && navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
        await navigator.clipboard.writeText(text);
        return true;
      }
    } catch {
      // Fall through to execCommand fallback on HTTP LAN IP
    }
    try {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.setAttribute('readonly', '');
      ta.style.position = 'fixed';
      ta.style.left = '-9999px';
      document.body.appendChild(ta);
      ta.select();
      const ok = document.execCommand('copy');
      document.body.removeChild(ta);
      return ok;
    } catch {
      return false;
    }
  };


  // Watermark States
  const [wmMode, setWmMode] = useState<'text' | 'image'>('text');
  const [wmPosition, setWmPosition] = useState<WatermarkPosition>('center');
  const [wmImageFile, setWmImageFile] = useState<File | null>(null);
  const [wmImagePreviewUrl, setWmImagePreviewUrl] = useState<string | null>(null);
  const [wmText, setWmText] = useState('สำเนาถูกต้อง');
  const [wmFontSize, setWmFontSize] = useState(48);
  const [wmOpacity, setWmOpacity] = useState(0.25);
  const [wmRotation, setWmRotation] = useState(45);
  const [wmColor, setWmColor] = useState('#dc2626');
  const [removeWmKeyword, setRemoveWmKeyword] = useState('');
  const [removeStatus, setRemoveStatus] = useState<string | null>(null);

  const [numPages, setNumPages] = useState<number | null>(null);
  const [selectedPages, setSelectedPages] = useState<number[]>([]);
  const [isDragging, setIsDragging] = useState(false);
  const [zoomTarget, setZoomTarget] = useState<{
    file?: File;
    pageNumber: number;
    title: string;
    imageUrl?: string;
    rotation?: number;
    isImage?: boolean;
  } | null>(null);

  // SortableJS Drag & Drop Grid Containers
  const mergeGridRef = useRef<HTMLDivElement>(null);
  const mergeAddInputRef = useRef<HTMLInputElement>(null);
  const mergeJustDraggedRef = useRef(false);
  const fileKeyMapRef = useRef(new WeakMap<File, string>());
  const fileKeySeqRef = useRef(0);
  const organizeGridRef = useRef<HTMLDivElement>(null);
  const organizeAddInputRef = useRef<HTMLInputElement>(null);
  const organizeInsertSlotRef = useRef<number | null>(null);
  const organizeJustDraggedRef = useRef(false);
  const [isAddingOrganizeFiles, setIsAddingOrganizeFiles] = useState(false);
  const imagesGridRef = useRef<HTMLDivElement>(null);

  /** สร้าง React key ที่ไม่ซ้ำกันแน่นอนแม้ผู้ใช้เพิ่มไฟล์ชื่อ/ขนาดเดียวกันหลายครั้ง */
  const getStableFileKeys = (list: File[]): string[] => {
    const seen = new Map<File, number>();
    return list.map(file => {
      let base = fileKeyMapRef.current.get(file);
      if (!base) {
        fileKeySeqRef.current += 1;
        base = `file_${fileKeySeqRef.current}`;
        fileKeyMapRef.current.set(file, base);
      }
      const occ = seen.get(file) ?? 0;
      seen.set(file, occ + 1);
      return occ === 0 ? base : `${base}_dup_${occ}`;
    });
  };
  // รหัสผ่านของไฟล์ PDF ที่ผู้ใช้พิมพ์ไว้ตอนเปิดพรีวิว (ใช้ถอดรหัสก่อนประมวลผล จะได้ไม่ต้องถามซ้ำ)
  const pdfPasswordCacheRef = useRef(new WeakMap<File, string>());
  // ถ้าไฟล์ต้นฉบับล็อกรหัสไว้ ไฟล์ผลลัพธ์ต้องล็อกด้วยรหัสและการเข้ารหัสแบบเดิม
  const relockOutputRef = useRef<{ password: string; algorithm: 'AES-256' | 'RC4' } | null>(null);

  /**
   * ตั้งค่าลากเรียงการ์ดไฟล์แบบลื่น (สไตล์ iLovePDF):
   * - forceFallback: การ์ดจริง (โคลน) ลอยตามเมาส์/นิ้วด้วย transform แทนภาพจางของเบราว์เซอร์
   * - การ์ดอื่นเลื่อนหลบด้วยแอนิเมชัน; ช่องว่างปลายทางแสดงเป็นกรอบเส้นประ
   * - จบการลาก: คืน DOM ให้ React แล้วค่อยเปลี่ยนลำดับใน state (ไม่ให้ DOM กับ React ชนกัน)
   */
  const fileSortableOptions = (onMove: (from: number, to: number) => void): Sortable.Options => ({
    draggable: '.sortable-file-card',
    animation: 200, // การ์ดอื่นเลื่อนหลบ ~200ms
    easing: 'cubic-bezier(0.2, 0, 0, 1)',
    forceFallback: true,
    fallbackOnBody: true,
    fallbackTolerance: 2,
    // จอสัมผัส: กดค้างสั้น ๆ ก่อนเริ่มลาก (ปัดเลื่อนหน้าได้ตามปกติ)
    delay: 150,
    delayOnTouchOnly: true,
    touchStartThreshold: 5,
    ghostClass: 'qs-sort-ghost',
    chosenClass: 'qs-sort-chosen',
    dragClass: 'qs-sort-drag',
    fallbackClass: 'qs-sort-floating',
    swapThreshold: 0.6,
    filter: 'button, a, input, [data-no-drag], .no-drag',
    preventOnFilter: false,
    onStart: (evt) => { evt.from.classList.add('qs-sort-active'); document.body.classList.add('qs-sort-grabbing'); },
    onEnd: (evt) => {
      evt.from.classList.remove('qs-sort-active');
      document.body.classList.remove('qs-sort-grabbing');
      const { item, from, oldIndex, newIndex } = evt;
      if (oldIndex === undefined || newIndex === undefined || oldIndex === newIndex) return;
      // Sortable ย้าย DOM ไปแล้ว — ย้ายกลับที่เดิมก่อน ให้ React เป็นคนจัดลำดับใหม่จาก state
      from.removeChild(item);
      from.insertBefore(item, from.children[oldIndex] ?? null);
      onMove(oldIndex, newIndex);
    },
  });

  type MergeSlot = { kind: 'file'; fileIdx: number } | { kind: 'add' };
  const getEffectiveMergeAddIndex = (len: number, slot: number | null) =>
    slot === null ? len : Math.max(0, Math.min(slot, len));

  /** จัดลำดับใหม่ทั้งการ์ดไฟล์ PDF และการ์ดปุ่มเพิ่มไฟล์ (+ เพิ่มไฟล์ PDF) พร้อมย้ายมุมหมุนตามไฟล์ */
  const reorderMergeGrid = (oldIndex: number, newIndex: number) => {
    const addIdx = getEffectiveMergeAddIndex(files.length, mergeAddSlotIndex);
    const slots: MergeSlot[] = files.map((_, i) => ({ kind: 'file', fileIdx: i }));
    slots.splice(addIdx, 0, { kind: 'add' });
    if (oldIndex < 0 || oldIndex >= slots.length || newIndex < 0 || newIndex >= slots.length) return;
    const [moved] = slots.splice(oldIndex, 1);
    slots.splice(newIndex, 0, moved);

    const nextAddIdx = slots.findIndex(s => s.kind === 'add');
    const nextFileOrder = slots
      .filter((s): s is { kind: 'file'; fileIdx: number } => s.kind === 'file')
      .map(s => s.fileIdx);

    setMergeAddSlotIndex(nextAddIdx === nextFileOrder.length ? null : nextAddIdx);
    const orderChanged = nextFileOrder.some((oldFileIdx, newFileIdx) => oldFileIdx !== newFileIdx);
    if (orderChanged) {
      setFiles(prev => nextFileOrder.map(idx => prev[idx]).filter(Boolean));
      setFileRotations(prev => {
        const next: Record<number, number> = {};
        nextFileOrder.forEach((oldFileIdx, newFileIdx) => {
          if (prev[oldFileIdx]) next[newFileIdx] = prev[oldFileIdx];
        });
        return next;
      });
    }
  };

  const reorderMergeGridRef = useRef(reorderMergeGrid);
  reorderMergeGridRef.current = reorderMergeGrid;

  const hasMergeFiles = files.length > 0;
  useEffect(() => {
    if (!isMergeFilesMode || !hasMergeFiles || !mergeGridRef.current) return;
    const grid = mergeGridRef.current;
    // ใช้ forceFallback: true เพื่อไม่ชนกับ HTML5 dropzone ของหน้าเว็บ และลากย้ายได้ทั้งการ์ดไฟล์และปุ่มเพิ่มไฟล์
    const sortable = new Sortable(grid, {
      draggable: '.pdf-merge-item',
      forceFallback: true,
      fallbackOnBody: true,
      fallbackTolerance: 4,
      animation: 220,
      easing: 'cubic-bezier(0.25, 1, 0.5, 1)',
      ghostClass: 'is-placeholder',
      chosenClass: 'is-chosen',
      dragClass: 'is-dragging',
      fallbackClass: 'qs-sort-floating',
      swapThreshold: 0.6,
      delay: 150,
      delayOnTouchOnly: true,
      touchStartThreshold: 5,
      filter: 'button, a, input, [data-no-drag], .no-drag',
      preventOnFilter: false,
      onStart: () => {
        mergeJustDraggedRef.current = true;
        grid.classList.add('is-sorting');
        document.body.classList.add('qs-sort-grabbing');
      },
      onEnd: (evt) => {
        grid.classList.remove('is-sorting');
        document.body.classList.remove('qs-sort-grabbing');
        window.setTimeout(() => { mergeJustDraggedRef.current = false; }, 120);
        const { item, from, oldIndex, newIndex } = evt;
        if (oldIndex === undefined || newIndex === undefined || oldIndex === newIndex) return;
        // คืน DOM ให้ React แล้วค่อยเปลี่ยนลำดับใน array (ป้องกัน DOM เพี้ยน/ซ้ำ)
        from.removeChild(item);
        from.insertBefore(item, from.children[oldIndex] ?? null);
        reorderMergeGridRef.current(oldIndex, newIndex);
      },
    });
    return () => {
      grid.classList.remove('is-sorting');
      document.body.classList.remove('qs-sort-grabbing');
      sortable.destroy();
    };
  }, [isMergeFilesMode, hasMergeFiles]);

  type OrganizeSlot = { kind: 'page'; pageIdx: number } | { kind: 'add' };

  /** จัดลำดับใหม่ทั้งการ์ดหน้า PDF และการ์ดแทรกหน้าแบบขยับลำดับ (เช่น ลาก 4 มาไว้ 2 → 2 เลื่อนเป็น 3, 3 เลื่อนเป็น 4) */
  const reorderOrganizeGrid = (oldIndex: number, newIndex: number) => {
    const addIdx = getEffectiveMergeAddIndex(organizeDocPages.length, organizeAddSlotIndex);
    const slots: OrganizeSlot[] = organizeDocPages.map((_, i) => ({ kind: 'page', pageIdx: i }));
    slots.splice(addIdx, 0, { kind: 'add' });
    if (oldIndex < 0 || oldIndex >= slots.length || newIndex < 0 || newIndex >= slots.length) return;
    const [moved] = slots.splice(oldIndex, 1);
    slots.splice(newIndex, 0, moved);

    const nextAddIdx = slots.findIndex(s => s.kind === 'add');
    const nextPageOrder = slots
      .filter((s): s is { kind: 'page'; pageIdx: number } => s.kind === 'page')
      .map(s => s.pageIdx);

    setOrganizeAddSlotIndex(nextAddIdx === nextPageOrder.length ? null : nextAddIdx);
    const orderChanged = nextPageOrder.some((oldPageIdx, newPageIdx) => oldPageIdx !== newPageIdx);
    if (orderChanged) {
      const reordered = nextPageOrder.map(idx => organizeDocPages[idx]).filter(Boolean);
      if (reordered.length === organizeDocPages.length) {
        setOrganizeDocPages(reordered);
        setOrganizeHistory(h => pushHistory(h, reordered));
      }
    }
  };

  const reorderOrganizeGridRef = useRef(reorderOrganizeGrid);
  reorderOrganizeGridRef.current = reorderOrganizeGrid;

  const hasOrganizePages = organizeDocPages.length > 0;
  useEffect(() => {
    if (!isMergePagesMode || isInitializingOrganize || !hasOrganizePages || !organizeGridRef.current) return;
    const grid = organizeGridRef.current;
    // ใช้ forceFallback + คืน DOM ก่อนอัปเดต React เหมือนโหมดรวมเป็นไฟล์ เพื่อให้ขยับลำดับลื่นไหล (ไม่แทนที่กัน) และลากการ์ดเพิ่มหน้าได้ด้วย
    const sortable = new Sortable(grid, {
      draggable: '.pdf-organize-item',
      forceFallback: true,
      fallbackOnBody: true,
      fallbackTolerance: 4,
      animation: 220,
      easing: 'cubic-bezier(0.25, 1, 0.5, 1)',
      ghostClass: 'is-placeholder',
      chosenClass: 'is-chosen',
      dragClass: 'is-dragging',
      fallbackClass: 'qs-sort-floating',
      swapThreshold: 0.6,
      delay: 150,
      delayOnTouchOnly: true,
      touchStartThreshold: 5,
      filter: 'button, a, input, [data-no-drag], .no-drag',
      preventOnFilter: false,
      onStart: () => {
        organizeJustDraggedRef.current = true;
        grid.classList.add('is-sorting');
        document.body.classList.add('qs-sort-grabbing');
      },
      onEnd: (evt) => {
        grid.classList.remove('is-sorting');
        document.body.classList.remove('qs-sort-grabbing');
        window.setTimeout(() => { organizeJustDraggedRef.current = false; }, 120);
        const { item, from, oldIndex, newIndex } = evt;
        if (oldIndex === undefined || newIndex === undefined || oldIndex === newIndex) return;
        // คืน DOM ให้ React แล้วค่อยเปลี่ยนลำดับใน array (ป้องกัน DOM เพี้ยน/ซ้ำ)
        from.removeChild(item);
        from.insertBefore(item, from.children[oldIndex] ?? null);
        reorderOrganizeGridRef.current(oldIndex, newIndex);
      },
    });
    return () => {
      grid.classList.remove('is-sorting');
      document.body.classList.remove('qs-sort-grabbing');
      sortable.destroy();
    };
  }, [isMergePagesMode, isInitializingOrganize, hasOrganizePages]);

  useEffect(() => {
    if (activeTool !== 'img_to_pdf' || !imagesGridRef.current) return;
    const sortable = new Sortable(imagesGridRef.current, fileSortableOptions(moveFileItem));
    return () => sortable.destroy();
  }, [activeTool, files]);

  const getFormattedPageNumberLabel = (pageNumber: number): string | null => {
    if (pageNumber < pnStartPage) return null;
    const displayNum = pageNumber - pnStartPage + 1;
    const totalNum = Math.max(1, (numPages || 1) - pnStartPage + 1);
    switch (pnFormat) {
      case 'page_of_total_th':
        return `หน้า ${displayNum} / ${totalNum}`;
      case 'page_th':
        return `หน้า ${displayNum}`;
      case 'page_of_total_en':
        return `Page ${displayNum} of ${totalNum}`;
      case 'page_en':
        return `Page ${displayNum}`;
      case 'raw_number':
        return `${displayNum}`;
      default:
        return `${displayNum}`;
    }
  };

  const getPageNumberPositionClasses = (pos: PageNumberPosition): string => {
    switch (pos) {
      case 'top-left':
        return 'top-2 left-2';
      case 'top-center':
        return 'top-2 left-1/2 -translate-x-1/2';
      case 'top-right':
        return 'top-2 right-2';
      case 'bottom-left':
        return 'bottom-2 left-2';
      case 'bottom-center':
        return 'bottom-2 left-1/2 -translate-x-1/2';
      case 'bottom-right':
        return 'bottom-2 right-2';
      default:
        return 'bottom-2 left-1/2 -translate-x-1/2';
    }
  };

  const currentToolMeta = useMemo(
    () => TOOL_CATALOG.find(t => t.id === activeTool) || TOOL_CATALOG[0],
    [activeTool]
  );

  // ใช้โทนสีม่วงอ่อนพาสเทลเดียวกันทุกฟังก์ชัน (ทั้งก่อนและหลังเพิ่มไฟล์)
  const activeTheme = UNIFIED_SOFT_PURPLE_THEME;
  organizeDocPagesCountRef.current = organizeDocPages.length;

  const hubFilteredTools = useMemo(() => {
    const q = toolSearch.trim().toLowerCase();
    return TOOL_CATALOG.filter(t => {
      const matchesQuery =
        !q ||
        t.name.toLowerCase().includes(q) ||
        t.enName.toLowerCase().includes(q) ||
        t.description.toLowerCase().includes(q);
      if (!matchesQuery) return false;
      if (hubCategory === 'all') return true;
      if (hubCategory === 'favorites') return favoriteTools.includes(t.id);
      return t.category === hubCategory;
    });
  }, [toolSearch, hubCategory, favoriteTools]);

  useEffect(() => {
    if (activeTool === 'split') {
      setRangesStr(selectedPages.join(', '));
    } else if (activeTool === 'delete') {
      setDeleteStr(selectedPages.join(', '));
    }
  }, [selectedPages, activeTool]);

  // สแกนตรวจจับหน้าว่างอัตโนมัติทันทีเมื่ออัปโหลดไฟล์ในโหมด "ลบหน้าว่าง" แล้วติ๊กเครื่องหมายถูกไว้ให้เห็นชัดเจน
  useEffect(() => {
    let isCancelled = false;
    if (activeTool === 'remove_blank' && files.length > 0 && files[0]) {
      setIsScanningBlanks(true);
      setDetectedBlankPages([]);
      setSelectedPages([]);
      setRemoveBlankResult(null);
      (async () => {
        try {
          const res = await detectBlankPagesPdf(files[0], pdfjs);
          if (isCancelled) return;
          setDetectedBlankPages(res.blankPages);
          setSelectedPages(res.blankPages);
        } catch (err) {
          console.error('Error auto-scanning blank pages:', err);
          if (!isCancelled) {
            setDetectedBlankPages([]);
            setSelectedPages([]);
          }
        } finally {
          if (!isCancelled) setIsScanningBlanks(false);
        }
      })();
    } else if (activeTool !== 'remove_blank' || files.length === 0) {
      setDetectedBlankPages([]);
      setIsScanningBlanks(false);
    }
    return () => {
      isCancelled = true;
    };
  }, [activeTool, files]);

  useEffect(() => {
    let isCancelled = false;
    if (isMergePagesMode && files.length > 0) {
      const prevLoaded = loadedOrganizeFilesRef.current;
      // หากผู้ใช้กดเพิ่มไฟล์ PDF ต่อท้ายขณะที่กำลังจัดเรียงหน้าอยู่ ให้โหลดเฉพาะไฟล์ใหม่มาต่อท้ายโดยไม่ล้างลำดับที่จัดไว้แล้ว
      const isPureAppend =
        prevLoaded.length > 0 &&
        files.length > prevLoaded.length &&
        prevLoaded.every((f, idx) => files[idx] === f);
      const isUnchanged =
        prevLoaded.length === files.length &&
        prevLoaded.every((f, idx) => files[idx] === f);

      if (isUnchanged && organizeDocPagesCountRef.current > 0) {
        return;
      }

      const filesToLoad = isPureAppend ? files.slice(prevLoaded.length) : files;
      const startFileIndex = isPureAppend ? prevLoaded.length : 0;

      setIsInitializingOrganize(true);
      const initOrganize = async () => {
        try {
          const newPages: PageModel[] = [];
          const stamp = Date.now();
          for (let i = 0; i < filesToLoad.length; i++) {
            const file = filesToLoad[i];
            if (!file) continue;
            const regDoc = await documentRegistry.registerDocument(file, pdfjs);
            if (isCancelled) return;
            for (let pIndex = 0; pIndex < regDoc.pageCount; pIndex++) {
              const thumb = await documentRegistry.getThumbnail(regDoc.id, pIndex, pdfjs);
              if (isCancelled) return;
              newPages.push({
                id: `page_${regDoc.id}_f${startFileIndex + i}_p${pIndex}_${stamp}`,
                sourceDocumentId: regDoc.id,
                sourcePageIndex: pIndex,
                type: 'original',
                rotationDelta: 0,
                label: `${file.name} (หน้า ${pIndex + 1})`,
                thumbnailUrl: thumb || '',
                originalPageNumber: pIndex + 1,
              });
              documentRegistry.addRef(regDoc.id);
            }
          }
          if (!isCancelled) {
            loadedOrganizeFilesRef.current = [...files];
            if (isPureAppend) {
              setOrganizeDocPages(prev => {
                const combined = [...prev, ...newPages];
                setOrganizeHistory(h => pushHistory(h, combined));
                setNumPages(combined.length);
                return combined;
              });
            } else {
              setOrganizeDocPages(newPages);
              setOrganizeHistory(createInitialHistory(newPages));
              setNumPages(newPages.length);
            }
          }
        } catch (err) {
          console.error('Error initializing organize pages:', err);
        } finally {
          if (!isCancelled) setIsInitializingOrganize(false);
        }
      };
      initOrganize();
    } else if (activeTool !== 'merge' || files.length === 0) {
      loadedOrganizeFilesRef.current = [];
      setOrganizeAddSlotIndex(null);
      setOrganizeDocPages([]);
      setOrganizeHistory({ past: [], present: [], future: [] });
    }
    return () => {
      isCancelled = true;
    };
  }, [activeTool, isMergePagesMode, files]);

  const switchTool = (tool: ToolType) => {
    const resolvedTool: ToolType = tool === 'organize' ? 'merge' : tool;
    setActiveTool(resolvedTool);
    if (tool === 'organize') {
      setMergeMode('pages');
    } else if (tool === 'merge') {
      setMergeMode('files');
    }
    loadedOrganizeFilesRef.current = [];
    setFiles([]);
    setMergeAddSlotIndex(null);
    setOrganizeAddSlotIndex(null);
    setNumPages(null);
    setSelectedPages([]);
    setOrganizePages([]);
    setOrganizeDocPages([]);
    setOrganizeHistory({ past: [], present: [], future: [] });
    setInsertModalState({ isOpen: false, mode: 'insert', targetSlot: 0 });
    setDraggedPageIndex(null);
    setDragOverPageIndex(null);
    setPageRotations({});
    setRemoveStatus(null);
    setProtectStatus(null);
    setUnlockStatus(null);
    setUnlockedPreviewFile(null);
    setCompressResult(null);
    setP2iImages([]);
    setP2iZipBlob(null);
    setProtectPassword('');
    setProtectConfirmPassword('');
    setUnlockPassword('');
    setUnlockEncryptionInfo(null);
    setIsCheckingUnlockEncryption(false);
    setRepairDiagnosis(null);
    setIsDiagnosing(false);
    setDeepScanResult(null);
    setIsDeepScanning(false);
    setDeepScanProgress(0);
    setExtractedTextResult(null);
    setLongImageResult(null);
    setCompareFile2(null);
    setCompareResult(null);
    setImgCompressResult(null);
    setIsDragging(false);
    navigate(`/tools/pdf/${resolvedTool}`);
  };

  const isImageFile = (f?: File | null) =>
    Boolean(f && (f.type.startsWith('image/') || /\.(png|jpe?g|webp|gif|bmp)$/i.test(f.name)));

  const isPdfFile = (f?: File | null) =>
    Boolean(f && (f.type === 'application/pdf' || f.name.toLowerCase().endsWith('.pdf')));

  const getAcceptedFileTypes = (tool: ToolType): string => {
    switch (tool) {
      case 'img_to_pdf':
      case 'compress_images':
        return 'image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp';
      case 'word_to_pdf':
        return '.docx,.doc,.txt,application/vnd.openxmlformats-officedocument.wordprocessingml.document';
      case 'excel_to_pdf':
        return '.xlsx,.xlsm,.ods,.csv,.tsv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.oasis.opendocument.spreadsheet,text/csv';
      case 'excel_clean':
        return '.xlsx,.xlsm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel.sheet.macroEnabled.12';
      case 'ppt_to_pdf':
        return '.pptx,.ppt,application/vnd.openxmlformats-officedocument.presentationml.presentation';
      case 'scan_enhance':
      case 'ocr_pdf':
        return '.pdf,application/pdf,image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp';
      case 'repair':
        return '.pdf,.xlsx,.xlsm,application/pdf,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      default:
        return '.pdf,application/pdf';
    }
  };

  useEffect(() => {
    const f = files[0];
    if (f && isImageFile(f)) {
      const url = URL.createObjectURL(f);
      setSingleImagePreviewUrl(url);
      return () => URL.revokeObjectURL(url);
    } else {
      setSingleImagePreviewUrl('');
    }
  }, [files]);

  useEffect(() => {
    if (activeTool === 'unlock' && files.length > 0 && files[0]) {
      let isMounted = true;
      setIsCheckingUnlockEncryption(true);
      setUnlockStatus(null);
      (async () => {
        try {
          const ab = await files[0].slice(0).arrayBuffer();
          try {
            const loadingTask = pdfjs.getDocument({ data: ab });
            const doc = await loadingTask.promise;
            if (isMounted) {
              setUnlockEncryptionInfo({
                status: 'not_encrypted',
                isEncrypted: false,
              });
              setNumPages(doc.numPages);
              setIsCheckingUnlockEncryption(false);
            }
          } catch (err: any) {
            if (isMounted) {
              if (err.name === 'PasswordException' || err.message?.toLowerCase().includes('password') || err.message?.toLowerCase().includes('encrypt')) {
                setUnlockEncryptionInfo({
                  status: 'user_password_required',
                  isEncrypted: true,
                });
              } else {
                setUnlockEncryptionInfo({
                  status: 'not_encrypted',
                  isEncrypted: false,
                });
              }
              setIsCheckingUnlockEncryption(false);
            }
          }
        } catch {
          if (isMounted) {
            setUnlockEncryptionInfo(null);
            setIsCheckingUnlockEncryption(false);
          }
        }
      })();
      return () => { isMounted = false; };
    } else {
      setUnlockEncryptionInfo(null);
      setIsCheckingUnlockEncryption(false);
    }
  }, [activeTool, files]);

  useEffect(() => {
    if (activeTool === 'repair' && files.length > 0) {
      let isMounted = true;
      setIsDiagnosing(true);
      setRepairDiagnosis(null);
      setDeepScanResult(null);
      setIsDeepScanning(false);
      setDeepScanProgress(0);
      diagnoseAndRepairFile(files[0])
        .then(result => {
          if (isMounted) {
            setRepairDiagnosis(result);
            setIsDiagnosing(false);
          }
        })
        .catch(err => {
          if (isMounted) {
            setRepairDiagnosis({
              fileSize: files[0].size,
              fileType: 'unknown',
              isZeroFill: false,
              canRepair: false,
              diagnosisTitle: 'เกิดข้อผิดพลาดในการวิเคราะห์ไฟล์',
              diagnosisDetails: [err?.message || 'Unknown error during analysis']
            });
            setIsDiagnosing(false);
          }
        });
      return () => { isMounted = false; };
    }
  }, [activeTool, files]);

  const processFiles = (newFiles: File[], append = false) => {
    if (newFiles.length === 0) return;

    const resetOutputStates = () => {
      setNumPages(null);
      setSelectedPages([]);
      setOrganizePages([]);
      setDraggedPageIndex(null);
      setDragOverPageIndex(null);
      setPageRotations({});
      setRemoveStatus(null);
      setProtectStatus(null);
      setUnlockStatus(null);
      setUnlockedPreviewFile(null);
      setCompressResult(null);
      setP2iImages([]);
      setP2iZipBlob(null);
      setExtractedTextResult(null);
      setLongImageResult(null);
      setCompareResult(null);
      setImgCompressResult(null);
      setExcelCleanResult(null);
      setPdfToExcelSummary(null);
    };

    if (activeTool === 'repair') {
      const validRepairFile = newFiles.find(
        f =>
          isPdfFile(f) ||
          f.name.toLowerCase().endsWith('.xlsx') ||
          f.name.toLowerCase().endsWith('.xlsm') ||
          f.type.includes('spreadsheet')
      );
      if (validRepairFile) {
        setFiles([validRepairFile]);
        setRepairDiagnosis(null);
        setDeepScanResult(null);
        setIsDeepScanning(false);
        setDeepScanProgress(0);
      } else {
        alert('กรุณาเลือกหรือวางไฟล์ PDF หรือ Excel (.xlsx) ที่ต้องการกู้คืน');
      }
    } else if (activeTool === 'img_to_pdf') {
      const validImages = newFiles.filter(isImageFile);
      if (validImages.length > 0) {
        setFiles(prev => (append ? [...prev, ...validImages] : validImages));
      } else {
        alert('กรุณาเลือกหรือวางไฟล์รูปภาพ (PNG, JPG, WEBP)');
      }
    } else if (activeTool === 'compress_images') {
      const validImage = newFiles.find(isImageFile);
      if (validImage) {
        setFiles([validImage]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกไฟล์รูปภาพ (PNG, JPG, WEBP) ที่ต้องการย่อขนาด');
      }
    } else if (activeTool === 'word_to_pdf') {
      const validWord = newFiles.find(f => /\.(docx|doc|txt)$/i.test(f.name) || f.type.includes('wordprocessingml'));
      if (validWord) {
        setFiles([validWord]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกไฟล์ Microsoft Word (.docx) ที่ต้องการแปลงเป็น PDF');
      }
    } else if (activeTool === 'excel_to_pdf') {
      const validExcel = newFiles.find(f => /\.(xlsx|xlsm|ods|csv|tsv)$/i.test(f.name) || f.type.includes('spreadsheet') || f.type === 'text/csv');
      if (validExcel) {
        setFiles([validExcel]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกไฟล์ตาราง Excel (.xlsx), OpenDocument (.ods) หรือ .csv ที่ต้องการแปลงเป็น PDF');
      }
    } else if (activeTool === 'excel_clean') {
      const validXlsx = newFiles.find(f => /\.(xlsx|xlsm)$/i.test(f.name) || f.type.includes('spreadsheetml') || f.type.includes('macroEnabled'));
      if (validXlsx) {
        setFiles([validXlsx]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกไฟล์ Microsoft Excel (.xlsx หรือ .xlsm) ที่ต้องการล้างรูปแบบและปลดซ่อน');
      }
    } else if (activeTool === 'ppt_to_pdf') {
      const validPpt = newFiles.find(f => /\.(pptx|ppt)$/i.test(f.name) || f.type.includes('presentation'));
      if (validPpt) {
        setFiles([validPpt]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกไฟล์ PowerPoint (.pptx) ที่ต้องการแปลงเป็น PDF');
      }
    } else if (activeTool === 'scan_enhance' || activeTool === 'ocr_pdf') {
      const validMedia = newFiles.find(f => isPdfFile(f) || isImageFile(f));
      if (validMedia) {
        setFiles([validMedia]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกไฟล์ PDF หรือรูปภาพเอกสาร (PNG, JPG, WEBP)');
      }
    } else if (activeTool === 'merge') {
      const validPdfs = newFiles.filter(isPdfFile);
      if (validPdfs.length > 0) {
        if (append && isMergeFilesMode && mergeAddSlotIndex !== null) {
          const insertAt = Math.max(0, Math.min(mergeAddSlotIndex, files.length));
          setFiles(prev => {
            const at = Math.max(0, Math.min(insertAt, prev.length));
            return [...prev.slice(0, at), ...validPdfs, ...prev.slice(at)];
          });
          setFileRotations(prev => {
            const next: Record<number, number> = {};
            for (const [kStr, deg] of Object.entries(prev)) {
              const k = Number(kStr);
              if (deg) next[k >= insertAt ? k + validPdfs.length : k] = deg;
            }
            return next;
          });
          setMergeAddSlotIndex(insertAt + validPdfs.length);
        } else {
          setFiles(prev => (append ? [...prev, ...validPdfs] : validPdfs));
          if (!append) setMergeAddSlotIndex(null);
        }
      } else {
        alert('กรุณาเลือกหรือวางไฟล์ PDF');
      }
    } else if (activeTool === 'compare_pdf') {
      const validPdfs = newFiles.filter(isPdfFile);
      if (validPdfs.length > 0) {
        resetOutputStates();
        if (validPdfs.length >= 2) {
          setFiles([validPdfs[0], validPdfs[1]]);
          setCompareFile2(validPdfs[1]);
        } else if (append && files.length >= 1) {
          setFiles([files[0], validPdfs[0]]);
          setCompareFile2(validPdfs[0]);
        } else {
          setFiles([validPdfs[0]]);
          setCompareFile2(null);
        }
      } else {
        alert('กรุณาเลือกไฟล์ PDF สำหรับการเปรียบเทียบ');
      }
    } else {
      const validPdf = newFiles.find(isPdfFile);
      if (validPdf) {
        setFiles([validPdf]);
        resetOutputStates();
      } else {
        alert('กรุณาเลือกหรือวางไฟล์ PDF สำหรับเครื่องมือนี้');
      }
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      const incoming = Array.from(e.target.files);
      const shouldAppend = (activeTool === 'img_to_pdf' || activeTool === 'merge') && files.length > 0;
      processFiles(incoming, shouldAppend);
      e.target.value = '';
    }
  };

  const isExternalFileDrag = (e: React.DragEvent<HTMLElement>) =>
    Array.from(e.dataTransfer?.types || []).includes('Files');

  const handleDragOver = (e: React.DragEvent<HTMLElement>) => {
    if (!isExternalFileDrag(e)) return;
    e.preventDefault();
    e.stopPropagation();
    if (!isDragging) setIsDragging(true);
  };

  const handleDragEnter = (e: React.DragEvent<HTMLElement>) => {
    if (!isExternalFileDrag(e)) return;
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent<HTMLElement>) => {
    if (!isExternalFileDrag(e)) return;
    e.preventDefault();
    e.stopPropagation();
    if (e.currentTarget.contains(e.relatedTarget as Node)) return;
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent<HTMLElement>) => {
    if (!isExternalFileDrag(e)) return;
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);

    if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      const dropped = Array.from(e.dataTransfer.files);
      const shouldAppend = (activeTool === 'img_to_pdf' || activeTool === 'merge') && files.length > 0;
      processFiles(dropped, shouldAppend);
    }
  };

  const handleAddMoreFiles = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      processFiles(Array.from(e.target.files), true);
      e.target.value = '';
    }
  };

  const moveFileItem = (from: number, to: number) => {
    if (to < 0 || to >= files.length) return;
    setFiles(prev => {
      const next = [...prev];
      const [item] = next.splice(from, 1);
      next.splice(to, 0, item);
      return next;
    });
  };

  const deleteFileItem = (index: number) => {
    setFiles(prev => prev.filter((_, i) => i !== index));
    setFileRotations(prev => {
      const next: Record<number, number> = {};
      for (const [kStr, deg] of Object.entries(prev)) {
        const k = Number(kStr);
        if (k === index || !deg) continue;
        next[k > index ? k - 1 : k] = deg;
      }
      return next;
    });
    setMergeAddSlotIndex(prev => {
      if (prev === null) return null;
      return index < prev ? Math.max(0, prev - 1) : prev;
    });
  };

  const rotateSingleFile = (index: number, delta: number = 90) => {
    setFileRotations(prev => ({
      ...prev,
      [index]: ((prev[index] || 0) + delta + 360) % 360,
    }));
  };

  const sortFilesAlphabetically = (ascending: boolean = true) => {
    setFiles(prev => {
      const next = [...prev];
      next.sort((a, b) => {
        const res = a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
        return ascending ? res : -res;
      });
      return next;
    });
    setFileRotations({});
  };

  const handleFileDragStart = (e: React.DragEvent, index: number) => {
    setDraggedFileIndex(index);
    setDragOverFileIndex(index);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', String(index));
  };

  const handleFileDragOver = (e: React.DragEvent, targetIndex: number) => {
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
    if (dragOverFileIndex !== targetIndex) {
      setDragOverFileIndex(targetIndex);
    }
  };

  const handleFileDrop = (e: React.DragEvent, targetIndex: number) => {
    e.preventDefault();
    e.stopPropagation();
    const sourceIdx = draggedFileIndex;
    const destIdx = dragOverFileIndex !== null ? dragOverFileIndex : targetIndex;

    if (sourceIdx !== null && destIdx !== null && sourceIdx !== destIdx) {
      moveFileItem(sourceIdx, destIdx);
      setFileRotations(prev => {
        const rotSource = prev[sourceIdx] || 0;
        const rotDest = prev[destIdx] || 0;
        const updated = { ...prev };
        if (rotSource) updated[destIdx] = rotSource; else delete updated[destIdx];
        if (rotDest) updated[sourceIdx] = rotDest; else delete updated[sourceIdx];
        return updated;
      });
    }
    setDraggedFileIndex(null);
    setDragOverFileIndex(null);
  };

  const handleFileDragEnd = () => {
    setDraggedFileIndex(null);
    setDragOverFileIndex(null);
  };

  const switchToolWithActiveFiles = (targetTool: ToolType) => {
    setShowToolSwitcher(false);
    setRangesStr('');
    setDeleteStr('');
    setOrderStr('');
    setOrganizePages([]);
    setSelectedPages([]);
    setProtectPassword('');
    setProtectConfirmPassword('');
    setUnlockPassword('');
    setCompressResult(null);
    setRepairDiagnosis(null);
    setDeepScanResult(null);
    navigate(`/tools/pdf/${targetTool}`);
  };

  const rotateSinglePage = (pageIndex: number, delta: number = 90) => {
    setPageRotations(prev => ({
      ...prev,
      [pageIndex]: ((prev[pageIndex] || 0) + delta + 360) % 360,
    }));
  };

  const rotateAllPages = (delta: number = 90) => {
    if (!numPages) return;
    setPageRotations(prev => {
      const next = { ...prev };
      for (let i = 0; i < numPages; i++) {
        next[i] = ((next[i] || 0) + delta + 360) % 360;
      }
      return next;
    });
  };

  const resetAllRotations = () => {
    setPageRotations({});
  };

  const parseNumbers = (str: string): number[] => {
    return str
      .split(',')
      .map(n => parseInt(n.trim(), 10) - 1)
      .filter(n => !isNaN(n));
  };

  const hexToRgb = (hex: string) => {
    const clean = hex.replace('#', '');
    const bigint = parseInt(clean, 16);
    return {
      r: ((bigint >> 16) & 255) / 255,
      g: ((bigint >> 8) & 255) / 255,
      b: (bigint & 255) / 255,
    };
  };

  const formatFileSize = (bytes: number): string => {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / (1024 * 1024)).toFixed(2) + ' MB';
  };

  const handleStartDeepScan = async () => {
    if (files.length === 0) return;
    setIsDeepScanning(true);
    setDeepScanProgress(0);
    setDeepScanResult(null);
    try {
      const result = await performDeepScanAndCarve(files[0], (pct) => {
        setDeepScanProgress(pct);
      });
      setDeepScanResult(result);
    } catch (err: any) {
      alert('เกิดข้อผิดพลาดในการทำ Deep Scan: ' + (err?.message || 'Unknown error'));
    } finally {
      setIsDeepScanning(false);
    }
  };

  // ถามรหัสผ่านตอนเปิดพรีวิว (ข้อความเหมือนค่าเริ่มต้นของ react-pdf) และจำรหัสที่ผู้ใช้พิมพ์ไว้
  const handlePreviewPassword = (previewFile: File | undefined) =>
    (callback: (password: string | null) => void, reason: number) => {
      const password = window.prompt(
        reason === 2 ? 'Invalid password. Please try again.' : 'Enter the password to open this PDF file.'
      );
      if (password !== null && previewFile) {
        pdfPasswordCacheRef.current.set(previewFile, password);
      }
      callback(password);
    };

  /**
   * pdf-lib ถอดรหัส PDF ไม่ได้ หากส่งไฟล์ที่ล็อกรหัสเข้าไปตรงๆ จะได้ไฟล์เสีย
   * จึงถอดรหัสไฟล์ที่ล็อกไว้ก่อน โดยใช้รหัสที่ผู้ใช้พิมพ์ไว้ตอนพรีวิว (ถ้ายังไม่มีจะถามครั้งเดียว)
   */
  const decryptLockedPdfInputs = async (
    inputFiles: File[]
  ): Promise<{ files: File[]; lock: { password: string; algorithm: 'AES-256' | 'RC4' } | null }> => {
    const result: File[] = [];
    // ใช้รหัสของไฟล์แรกที่ล็อกไว้ ในการล็อกไฟล์ผลลัพธ์กลับ
    let lock: { password: string; algorithm: 'AES-256' | 'RC4' } | null = null;
    for (const inputFile of inputFiles) {
      if (!(await isPdfEncrypted(inputFile))) {
        result.push(inputFile);
        continue;
      }
      let password = pdfPasswordCacheRef.current.get(inputFile);
      let promptMessage = `ไฟล์ "${inputFile.name}" ถูกล็อกรหัสผ่านไว้\nกรุณาใส่รหัสผ่านเพื่อดำเนินการต่อ`;
      for (;;) {
        if (password === undefined) {
          const typed = window.prompt(promptMessage);
          if (typed === null) {
            throw new Error(`ยกเลิกการประมวลผล: ไฟล์ "${inputFile.name}" ถูกล็อกรหัสผ่านไว้ กรุณาใส่รหัสผ่าน หรือปลดล็อกไฟล์ก่อน`);
          }
          password = typed;
        }
        try {
          const decryptedBytes = await unlockPdf(inputFile, password, pdfjs);
          pdfPasswordCacheRef.current.set(inputFile, password);
          if (!lock) lock = { password, algorithm: await getPdfLockAlgorithm(inputFile) };
          result.push(new File([decryptedBytes as any], inputFile.name, { type: 'application/pdf' }));
          break;
        } catch (err: any) {
          const msg: string = err?.message || '';
          if (!msg.includes('รหัสผ่านไม่ถูกต้อง')) throw err;
          pdfPasswordCacheRef.current.delete(inputFile);
          password = undefined;
          promptMessage = `รหัสผ่านของไฟล์ "${inputFile.name}" ไม่ถูกต้อง\nกรุณาลองใหม่อีกครั้ง`;
        }
      }
    }
    return { files: result, lock };
  };

  // ---------------- เปรียบเทียบ PDF: หน้าจอวางคู่กัน A | B ----------------
  const COMPARE_KIND_META: Record<CompareChangeKind, { label: string; badge: string }> = {
    added: { label: 'เพิ่ม', badge: 'bg-green-100 text-green-800 border-green-300' },
    removed: { label: 'ลบ', badge: 'bg-red-100 text-red-800 border-red-300' },
    modified: { label: 'แก้ไข', badge: 'bg-amber-100 text-amber-800 border-amber-300' },
    graphic: { label: 'รูปภาพ/กราฟิก', badge: 'bg-yellow-100 text-yellow-800 border-yellow-300' },
    page_added: { label: 'หน้าใหม่', badge: 'bg-green-100 text-green-800 border-green-300' },
    page_removed: { label: 'หน้าถูกลบ', badge: 'bg-red-100 text-red-800 border-red-300' },
  };

  /** หาหน้าที่อยู่บนสุดของช่องเลื่อน และตำแหน่งภายในหน้านั้น (0..1) */
  const getCompareScrollAnchor = (side: 'A' | 'B') => {
    const container = compareScrollRefs.current[side];
    if (!container) return null;
    let anchor: { page: number; frac: number } | null = null;
    for (const [page, el] of comparePageRefs.current[side]) {
      if (el.offsetTop <= container.scrollTop + 1 && (!anchor || page > anchor.page)) {
        anchor = { page, frac: el.offsetHeight ? (container.scrollTop - el.offsetTop) / el.offsetHeight : 0 };
      }
    }
    return anchor || { page: 1, frac: 0 };
  };

  const handleCompareScroll = (side: 'A' | 'B') => {
    if (!compareSyncScroll) return;
    if (Date.now() < compareIgnoreScrollUntil.current[side]) return;
    const other = side === 'A' ? 'B' : 'A';
    const anchor = getCompareScrollAnchor(side);
    const target = compareScrollRefs.current[other];
    const targetPage = anchor ? comparePageRefs.current[other].get(anchor.page) : null;
    if (!anchor || !target || !targetPage) return;
    compareIgnoreScrollUntil.current[other] = Date.now() + 80;
    target.scrollTop = targetPage.offsetTop + anchor.frac * targetPage.offsetHeight;
  };

  /** คลิกรายการในรายงาน → เลื่อนทั้งสองฝั่งไปที่จุดที่เปลี่ยน */
  const jumpToCompareChange = (change: CompareChange) => {
    setSelectedCompareChangeId(change.id);
    (['A', 'B'] as const).forEach(side => {
      const container = compareScrollRefs.current[side];
      const pageEl = comparePageRefs.current[side].get(change.page);
      if (!container || !pageEl) return;
      const box = side === 'A' ? change.boxA || change.boxB : change.boxB || change.boxA;
      const top = pageEl.offsetTop + (box ? box.y * pageEl.offsetHeight : 0) - 80;
      compareIgnoreScrollUntil.current[side] = Date.now() + 900;
      container.scrollTo({ top: Math.max(0, top), behavior: 'smooth' });
    });
  };

  const downloadCompareReport = async () => {
    if (!compareResult) return;
    setIsBuildingCompareReport(true);
    try {
      const secondFile = compareFile2 || (files.length > 1 ? files[1] : null);
      const bytes = await buildCompareReportPdf(compareResult.pages, files[0]?.name || 'A', secondFile?.name || 'B');
      downloadBlob(new Blob([bytes as any], { type: 'application/pdf' }), `compare_report_${(files[0]?.name || 'document').replace(/\.[^/.]+$/, '')}.pdf`);
    } catch (err: any) {
      alert('สร้างรายงานเปรียบเทียบไม่สำเร็จ: ' + (err?.message || ''));
    } finally {
      setIsBuildingCompareReport(false);
    }
  };

  // ---------------- แปล PDF (รักษารูปแบบเดิม) ----------------
  const translateKey = () => (files[0] ? `${files[0].name}|${files[0].size}|${files[0].lastModified}|${translateTargetLang}` : '');
  const translatedFileName = () => `${(files[0]?.name || 'document').replace(/\.[^/.]+$/, '')}_${translateTargetLang.toUpperCase()}.pdf`;
  /** แปลไฟล์ที่เลือก (ใช้ผลเดิมถ้าไฟล์/ภาษาเดิม) — ไม่มีข้อความที่แปลได้ให้แจ้งเหตุผล */
  const runTranslate = async (): Promise<BrowserTranslateResult> => {
    const key = translateKey();
    if (translateResult && translateResult.key === key) return translateResult;
    if (!files[0]) throw new Error('กรุณาเลือกไฟล์ PDF');
    setTranslateBusy(true);
    setTranslateProgress('กำลังเตรียม…');
    try {
      const r = await translatePdfFileKeepLayout(files[0], translateTargetLang as TargetLang, pdfjs, setTranslateProgress);
      if (!r.stats.translated && r.stats.pages > 0 && r.stats.ocrPages === 0 && r.stats.scannedPages === r.stats.pages) throw new Error('อ่านข้อความจากภาพสแกนไม่สำเร็จ (ภาพไม่ชัด หรือโหลดชุดภาษา OCR ไม่ได้) — ลองไฟล์ที่ความละเอียดสูงขึ้น');
      if (!r.stats.translated) {
        throw new Error(
          r.stats.candidates === 0 && r.stats.keptOriginal > 0
            ? 'ข้อความในไฟล์นี้แทนที่จากต้นทางไม่ได้ (เช่น อยู่ในชั้นที่ใช้ร่วมหลายหน้า) — ระบบจึงไม่แปล เพื่อไม่ให้รูปแบบเพี้ยน'
            : r.stats.candidates === 0
              ? 'ไม่พบข้อความที่ต้องแปลเป็นภาษาที่เลือก (เอกสารอาจเป็นภาษานั้นอยู่แล้ว)'
              : 'แปลไม่สำเร็จ — ต้องเชื่อมต่ออินเทอร์เน็ตเพื่อใช้บริการแปลภาษา (หรือบริการแปลจำกัดการใช้งานชั่วคราว ลองใหม่ภายหลัง)',
        );
      }
      const withKey = { ...r, key };
      setTranslateResult(withKey);
      return withKey;
    } finally {
      setTranslateBusy(false);
      setTranslateProgress('');
    }
  };
  const openTranslatePreview = async () => {
    try {
      const r = await runTranslate();
      setTranslatePreview({ bytes: r.bytes, fileName: translatedFileName() });
    } catch (err: any) { alert(err?.message || String(err)); }
  };
  const closeTranslatePreview = useCallback(() => setTranslatePreview(null), []);

  // ---------------- ดึงข้อความจาก PDF: ดูตัวอย่าง / ดาวน์โหลด ----------------
  const extractKeyOf = (f: File) => `${f.name}|${f.size}|${f.lastModified}`;
  /** ดึงข้อความทุกหน้า (ใช้ผลเดิมถ้าเป็นไฟล์เดิม) */
  const runExtractText = async () => {
    const f = files[0];
    if (extractedTextResult && extractedTextKey === extractKeyOf(f)) return extractedTextResult;
    const result = await extractTextFromPdf(f, pdfjs);
    setExtractedTextResult(result);
    setExtractedTextKey(extractKeyOf(f));
    return result;
  };
  const downloadExtractedText = (text: string) => {
    const name = (files[0]?.name || 'document').replace(/\.[^/.]+$/, '');
    downloadBlob(new Blob([text], { type: 'text/plain;charset=utf-8' }), `${name}_text.txt`);
  };
  const openTextPreview = async () => {
    if (!files[0] || extractBusy) return;
    setExtractBusy(true);
    try { await runExtractText(); setTextPreviewOpen(true); }
    catch (err) { alert(`ดึงข้อความไม่สำเร็จ: ${err instanceof Error ? err.message : String(err)}`); }
    finally { setExtractBusy(false); }
  };
  const closeTextPreview = useCallback(() => setTextPreviewOpen(false), []);

  const handleGenerate = async () => {
    const isGenerator = ['quotation_maker', 'doc_templates', 'qr_generator', 'barcode_generator'].includes(activeTool);
    if (files.length === 0 && !isGenerator) return;
    setIsProcessing(true);
    setRemoveStatus(null);
    setProtectStatus(null);
    setUnlockStatus(null);
    setCompressResult(null);
    const uploadedFiles = files;

    try {
      // ภายในบล็อกนี้ `files` คือไฟล์ที่ถอดรหัสแล้ว (ถ้ามีไฟล์ที่ล็อกรหัส)
      // ยกเว้นเครื่องมือที่ต้องใช้ไฟล์ต้นฉบับที่ยังเข้ารหัสอยู่
      const toolsNeedingOriginalFile: ToolType[] = ['unlock', 'protect', 'repair'];
      relockOutputRef.current = null;
      let files = uploadedFiles;
      if (!isGenerator && !toolsNeedingOriginalFile.includes(activeTool)) {
        const prepared = await decryptLockedPdfInputs(uploadedFiles);
        files = prepared.files;
        relockOutputRef.current = prepared.lock;
      }

      if (isMergeFilesMode) {
        const bytes = await mergePdfs(files, fileRotations);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'merged.pdf', 'รวมไฟล์ PDF');
      } else if (isMergePagesMode) {
        if (organizeDocPages.length === 0) {
          throw new Error('กรุณาเลือกไฟล์ PDF หรือเพิ่มหน้าเอกสารก่อนเริ่มรวมและจัดเรียง');
        }
        const bytes = await buildCustomOrganizedPdf(organizeDocPages, organizeImageFitPolicy);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'merged_pages.pdf', 'รวมและจัดเรียงหน้า PDF');
      } else if (activeTool === 'split') {
        const res = await splitPdfAdvanced(files[0], {
          mode: splitMode,
          rangesStr,
          fixedEvery: splitFixedEvery,
          mergeRanges: splitMergeRanges,
        });
        handleProcessSuccess(res.blob, res.filename);
      } else if (activeTool === 'burst') {
        const blob = await burstPdfToZip(files[0]);
        handleProcessSuccess(blob, `burst_${files[0].name.replace(/\.[^/.]+$/, '')}.zip`);
      } else if (activeTool === 'delete') {
        const pagesToDelete = parseNumbers(deleteStr);
        const bytes = await deletePagesPdf(files[0], pagesToDelete);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'deleted.pdf', 'ลบหน้า PDF');
      } else if (activeTool === 'pdf_to_img') {
        const result = await pdfToImages(
          files[0],
          {
            format: p2iFormat,
            scale: p2iScale,
            pages: selectedPages.length > 0 ? selectedPages : undefined,
          },
          pdfjs
        );
        setP2iImages(result.images);
        setP2iZipBlob(result.zipBlob);
        downloadBlob(result.zipBlob, 'images_pdf.zip');
      } else if (activeTool === 'compress') {
        const result = await compressPdf(
          files[0],
          {
            level: compressLevel,
          },
          pdfjs
        );
        setCompressResult({
          originalSize: result.originalSize,
          compressedSize: result.compressedSize,
          ratio: result.ratio,
        });
        handleProcessSuccess(new Blob([result.pdfBytes as any], { type: 'application/pdf' }), 'compressed.pdf', 'บีบอัดลดขนาด PDF');
      } else if (activeTool === 'page_numbers') {
        const bytes = await addPageNumbersToPdf(files[0], {
          format: pnFormat,
          position: pnPosition,
          fontSize: pnFontSize,
          startPage: pnStartPage,
          margin: pnMargin,
        });
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'numbered.pdf', 'ใส่เลขหน้า PDF');
      } else if (activeTool === 'protect') {
        if (!protectPassword) {
          setProtectStatus('❌ กรุณากรอกรหัสผ่านที่ต้องการตั้ง');
          return;
        }
        if (protectPassword !== protectConfirmPassword) {
          setProtectStatus('❌ รหัสผ่านและยืนยันรหัสผ่านไม่ตรงกัน');
          return;
        }
        try {
          const bytes = await protectPdf(files[0], protectPassword, {
            algorithm: protectAlgorithm,
          });
          setProtectStatus(`✅ เข้ารหัสไฟล์ด้วยมาตรฐาน ${protectAlgorithm} สำเร็จ และดาวน์โหลดไฟล์เรียบร้อยแล้ว`);
          handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `protected_${files[0].name}`, 'ล็อครหัสผ่าน PDF');
        } catch (err: any) {
          const msg = err?.message || 'เกิดข้อผิดพลาดในการล็อครหัสผ่าน PDF';
          setProtectStatus(`❌ ${msg}`);
          alert(msg);
          return;
        }
      } else if (activeTool === 'unlock') {
        if (unlockEncryptionInfo?.status === 'not_encrypted') {
          setUnlockedPreviewFile(files[0]);
          setUnlockStatus('✅ ไฟล์นี้ไม่ได้เข้ารหัสผ่านไว้ — เปิดพรีวิวและดาวน์โหลดไฟล์เรียบร้อยแล้ว');
          handleProcessSuccess(files[0], files[0].name, 'เปิดไฟล์ PDF');
          return;
        }
        if (!unlockPassword) {
          setUnlockStatus('❌ กรุณากรอกรหัสผ่านของไฟล์เพื่อปลดล็อค');
          return;
        }
        try {
          const bytes = await unlockPdf(files[0], unlockPassword, pdfjs);
          const unlockedBlob = new Blob([bytes as any], { type: 'application/pdf' });
          const unlockedFileObj = new File([unlockedBlob], `unlocked_${files[0].name}`, { type: 'application/pdf' });
          setUnlockedPreviewFile(unlockedFileObj);
          setUnlockStatus('✅ ปลดล็อครหัสผ่านสำเร็จเรียบร้อยแล้ว! แสดงพรีวิวเอกสารและดาวน์โหลดไฟล์แล้ว');
          handleProcessSuccess(unlockedBlob, `unlocked_${files[0].name}`, 'ปลดล็อครหัสผ่าน PDF');
        } catch (err: any) {
          const msg = err?.message || 'รหัสผ่านไม่ถูกต้อง หรือไฟล์ไม่ได้เข้ารหัส';
          setUnlockStatus(`❌ ${msg}`);
          alert(msg);
          return;
        }
      } else if (activeTool === 'watermark') {
        if (wmMode === 'image' && !wmImageFile) {
          alert('กรุณาเลือกไฟล์รูปภาพโลโก้ลายน้ำ (PNG/JPG) ก่อนดำเนินการ');
          return;
        }
        const color = hexToRgb(wmColor);
        const bytes = await addWatermarkToPdf(files[0], {
          text: wmMode === 'text' ? wmText : '',
          imageFile: wmMode === 'image' ? wmImageFile : null,
          position: wmPosition,
          fontSize: wmFontSize,
          opacity: wmOpacity,
          rotation: wmRotation,
          color,
          pages: selectedPages.length > 0 ? selectedPages : undefined,
        });
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'watermarked.pdf', 'ใส่ลายน้ำ PDF');
      } else if (activeTool === 'remove_watermark') {
        const targetPages = selectedPages.length > 0 ? selectedPages : undefined;
        const result = await removeWatermarkFromPdf(files[0], removeWmKeyword, targetPages);
        if (result.removedCount > 0) {
          setRemoveStatus(`ลบลายน้ำดิจิทัลเรียบร้อยแล้ว (${result.removedCount} จุด) โดยคงเนื้อหาเดิมครบถ้วน และดาวน์โหลดไฟล์ cleaned.pdf แล้ว`);
        } else {
          setRemoveStatus('สแกนเสร็จสิ้น (ไม่พบลายน้ำ Digital Layer ที่ตรงเงื่อนไข — หากเป็นลายน้ำที่ฝังในภาพสแกน แนะนำใช้เครื่องมือ "ซ่อมลายน้ำในภาพ PDF")');
        }
        handleProcessSuccess(new Blob([result.pdfBytes as any], { type: 'application/pdf' }), 'cleaned.pdf', 'ลบลายน้ำ PDF');
      } else if (activeTool === 'rotate') {
        const bytes = await rotatePdfPages(files[0], pageRotations);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'rotated.pdf', 'หมุนหน้า PDF');
      } else if (activeTool === 'img_to_pdf') {
        const bytes = await imagesToPdf(files, { pageSize: imgPageSize });
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), 'images_combined.pdf', 'แปลงรูปภาพเป็น PDF');
      } else if (activeTool === 'repair') {
        if (deepScanResult?.canSalvage && deepScanResult.salvagedBlob) {
          downloadBlob(
            deepScanResult.salvagedBlob,
            deepScanResult.salvagedFileName || `salvaged_${files[0].name}`
          );
          return;
        }
        if (!repairDiagnosis) {
          alert('ระบบกำลังวิเคราะห์โครงสร้างไฟล์ กรุณารอสักครู่');
          return;
        }
        if (!repairDiagnosis.canRepair || !repairDiagnosis.repairedBlob) {
          alert(`❌ ${repairDiagnosis.diagnosisTitle}\n\n${repairDiagnosis.diagnosisDetails.join('\n')}`);
          return;
        }
        handleProcessSuccess(
          repairDiagnosis.repairedBlob,
          repairDiagnosis.repairedFileName || `repaired_${files[0].name}`,
          'ซ่อมแซมกู้คืนไฟล์ PDF'
        );
      } else if (activeTool === 'remove_blank') {
        // กรองเฉพาะหน้าที่เป็นหน้าว่างจริงเท่านั้น (ห้ามลบหน้าที่มีเนื้อหาเด็ดขาด)
        const verifiedBlankTargets = selectedPages.filter(p => detectedBlankPages.includes(p));
        const result = await removeBlankPagesPdf(files[0], pdfjs, 0.995, verifiedBlankTargets);
        setRemoveBlankResult({ removedPages: result.removedPages, remainingCount: result.remainingCount });
        handleProcessSuccess(new Blob([result.pdfBytes as any], { type: 'application/pdf' }), `no_blanks_${files[0].name}`, 'ลบหน้าว่าง PDF');
      } else if (activeTool === 'crop_margins') {
        const bytes = await cropPdfMargins(files[0], cropMargins);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `cropped_${files[0].name}`, 'ตัดขอบหน้า PDF');
      } else if (activeTool === 'n_up') {
        const bytes = await multiplePagesPerSheet(files[0], nUpLayout);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `${nUpLayout}_${files[0].name}`, 'จัดหลายหน้าในแผ่นเดียว');
      } else if (activeTool === 'long_image') {
        const result = await pdfToLongImage(files[0], pdfjs);
        const url = URL.createObjectURL(result.blob);
        setLongImageResult({ url, width: result.width, height: result.height, pageCount: result.pageCount });
        downloadBlob(result.blob, `long_image_${files[0].name.replace(/\.[^/.]+$/, '')}.png`);
      } else if (activeTool === 'grayscale') {
        const bytes = await grayscalePdf(files[0], pdfjs);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `grayscale_${files[0].name}`, 'แปลง PDF เป็นขาวดำ');
      } else if (activeTool === 'extract_text') {
        const result = await runExtractText();
        downloadExtractedText(result.text);
      } else if (activeTool === 'header_footer') {
        const bytes = await addHeaderFooterToPdf(files[0], headerFooterOptions);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `header_footer_${files[0].name}`, 'ใส่หัวและท้ายกระดาษ');
      } else if (activeTool === 'stamp_image') {
        if (!stampFile) {
          alert('กรุณาเลือกไฟล์รูปภาพตรายางก่อนเริ่มประทับ');
          return;
        }
        const bytes = await stampImageOnPdf(files[0], stampFile, stampOptions);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `stamped_${files[0].name}`, 'ประทับตรายางลง PDF');
      } else if (activeTool === 'remove_metadata') {
        let source: File = files[0];
        if (metaBlurSensitive) {
          // เบลอเลขประจำตัว/เบอร์โทรในเนื้อหา: ลบตัวอักษรจริง + วางภาพเบลอทับ แล้วค่อยล้างข้อมูลเมตา
          const br = await blurSensitiveData(new Uint8Array(await files[0].arrayBuffer()), pdfjs);
          setMetaBlurResult({ regions: br.regions.length, removed: br.removedChars, unremoved: br.unremovedChars });
          if (br.regions.length) source = new File([br.bytes as any], files[0].name, { type: 'application/pdf' });
        }
        const bytes = await removePdfMetadata(source);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `clean_metadata_${files[0].name}`, 'ลบข้อมูลเมตา (PDPA)');
      } else if (activeTool === 'resize_pages') {
        const bytes = await resizePdfPages(files[0], resizePageFormat);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `resized_${files[0].name}`, 'เปลี่ยนขนาดหน้า PDF');
      } else if (activeTool === 'split_by_size') {
        const blob = await splitPdfBySize(files[0], splitMaxMb);
        handleProcessSuccess(blob, `split_size_${files[0].name.replace(/\.[^/.]+$/, '')}.zip`);
      } else if (activeTool === 'quotation_maker') {
        // ปุ่มแผงขวา = ดาวน์โหลดทันที (ปุ่มล่างฟอร์ม = ดูตัวอย่างก่อน)
        downloadQuotePdf(await buildQuotePdf(), quoteData.quoteNo);
      } else if (activeTool === 'doc_templates') {
        const bytes = await buildTemplatePdf(selectedTemplate);
        downloadTemplatePdf(bytes, selectedTemplate, templateFileName(selectedTemplate));
      } else if (activeTool === 'qr_generator') {
        if (!qrResolved.payload) {
          alert(qrResolved.error || 'กรุณากรอกข้อมูล QR Code ให้ถูกต้องก่อนดาวน์โหลด');
          return;
        }
        const pngDataUrl = await generateQrCodePng(qrResolved.payload);
        setQrResultUrl(pngDataUrl);
        const base64 = pngDataUrl.split(',')[1];
        const pngBytes = Uint8Array.from(atob(base64), c => c.charCodeAt(0));
        const blob = new Blob([pngBytes], { type: 'image/png' });
        handleProcessSuccess(blob, `${qrResolved.fileStem}.png`, 'สร้าง QR Code (PNG) สำเร็จ');
      } else if (activeTool === 'barcode_generator') {
        const bcSvg = generateBarcodeSvg(barcodeInputText || 'QS20261120001', barcodeFormat);
        const blob = new Blob([bcSvg], { type: 'image/svg+xml' });
        handleProcessSuccess(blob, `barcode_${barcodeInputText || 'code'}.svg`, 'สร้าง Barcode สำเร็จ');
      } else if (activeTool === 'ocr_pdf') {
        setOcrProgress({ pct: 5, status: 'กำลังเริ่มประมวลผล OCR...' });
        setOcrSearchablePdfBlob(null);
        const ocrRes = await ocrFileToTextAndSearchablePdf(files[0], pdfjs, ocrLang, (pct, status) => {
          setOcrProgress({ pct, status });
        });
        setOcrProgress(null);
        setOcrEngineUsed(ocrRes.engineUsed);
        setExtractedTextResult({
          text: ocrRes.text,
          charCount: ocrRes.text.length,
          pageCount: ocrRes.pageCount,
        });
        const searchableBlob = new Blob([ocrRes.searchablePdfBytes as any], { type: 'application/pdf' });
        setOcrSearchablePdfBlob(searchableBlob);
        handleProcessSuccess(
          searchableBlob,
          `searchable_ocr_${files[0].name.replace(/\.[^/.]+$/, '')}.pdf`,
          'สร้าง Searchable PDF ด้วย OCR สำเร็จ'
        );
      } else if (activeTool === 'compress_images') {
        const result = await compressImageFile(files[0], imgCompressQuality / 100, imgCompressMaxDim);
        setImgCompressResult({
          originalSize: result.originalSize,
          compressedSize: result.compressedSize,
          ratio: result.ratio,
        });
        handleProcessSuccess(result.blob, `compressed_${files[0].name.replace(/\.[^/.]+$/, '')}.jpg`, `ลดขนาดรูปภาพสำเร็จ (-${result.ratio}%)`);
      } else if (activeTool === 'compare_pdf') {
        const secondFile = compareFile2 || (files.length > 1 ? files[1] : null);
        if (!secondFile) {
          alert('กรุณาเลือกไฟล์ PDF ฉบับที่ 2 ในกล่องด้านล่างหรือด้านขวาเพื่อเริ่มเปรียบเทียบ');
          return;
        }
        const result = await comparePdfs(files[0], secondFile, pdfjs);
        setSelectedCompareChangeId(null);
        setCompareSearch('');
        setCompareResult(result);
      } else if (activeTool === 'scan_enhance') {
        const bytes = await scanEnhancePdf(files[0], pdfjs, scanContrastLevel);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `scanned_${files[0].name.replace(/\.[^/.]+$/, '')}.pdf`, 'ปรับภาพถ่ายเป็นเอกสารสแกน');
      } else if (activeTool === 'pdf_to_word') {
        setPdfToWordProgress('กำลังเตรียมแปลงไฟล์ PDF เป็น Word…');
        const docxBlob = await pdfToDocx(files[0], pdfjs, pdfToWordLayout, (msg) => setPdfToWordProgress(msg));
        handleProcessSuccess(docxBlob, `${files[0].name.replace(/\.[^/.]+$/, '')}.docx`, 'แปลง PDF เป็น Word (.docx)');
      } else if (activeTool === 'pdf_to_excel') {
        setPdfToExcelSummary(null);
        setPdfToExcelProgress('กำลังเตรียมวิเคราะห์ตารางใน PDF…');
        const excelRes = await convertPdfToExcel(files[0], pdfjs, {
          sheetMode: pdfToExcelSheetMode,
          autoSum: pdfToExcelAutoSum,
          ocrMode: pdfToExcelOcrMode,
          geminiApiKey: pdfToExcelGeminiKey.trim() || undefined,
          onProgress: (msg) => setPdfToExcelProgress(msg),
        });
        setPdfToExcelSummary(excelRes.summary);
        handleProcessSuccess(excelRes.blob, `${files[0].name.replace(/\.[^/.]+$/, '')}.xlsx`, 'แปลง PDF เป็น Excel (.xlsx)');
      } else if (activeTool === 'bank_statement') {
        const xlsxBlob = await pdfToExcel(files[0], pdfjs);
        handleProcessSuccess(xlsxBlob, `${files[0].name.replace(/\.[^/.]+$/, '')}_statement.xlsx`, 'แปลงเป็น Excel (.xlsx)');
      } else if (activeTool === 'word_to_pdf') {
        const bytes = await docxToPdf(files[0]);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `${files[0].name.replace(/\.[^/.]+$/, '')}.pdf`, 'แปลง Word เป็น PDF');
      } else if (activeTool === 'excel_to_pdf') {
        const bytes = await excelToPdf(files[0]);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `${files[0].name.replace(/\.[^/.]+$/, '')}.pdf`, 'แปลง Excel เป็น PDF');
      } else if (activeTool === 'excel_clean') {
        const res = await cleanAndUnhideExcel(files[0], excelCleanOptions);
        setExcelCleanResult(res);
        const isXlsm = /\.xlsm$/i.test(files[0].name);
        const ext = isXlsm ? 'xlsm' : 'xlsx';
        const mime = isXlsm
          ? 'application/vnd.ms-excel.sheet.macroEnabled.12'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
        const base = files[0].name.replace(/\.(xlsx|xlsm)$/i, '');
        handleProcessSuccess(new Blob([res.bytes as any], { type: mime }), `cleaned_${base}.${ext}`, 'ล้างรูปแบบ & ปลดซ่อน Excel สำเร็จ');
      } else if (activeTool === 'ppt_to_pdf') {
        const bytes = await pptToPdf(files[0]);
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `${files[0].name.replace(/\.[^/.]+$/, '')}.pdf`, 'แปลง PowerPoint เป็น PDF');
      } else if (activeTool === 'translate_pdf') {
        const tr = await runTranslate();
        handleProcessSuccess(new Blob([tr.bytes as any], { type: 'application/pdf' }), translatedFileName(), 'แปลภาษาเอกสาร PDF');
      } else if (activeTool === 'edit_pdf_text') {
        const bytes = await replaceTextOnPdf(
          files[0],
          Math.max(0, (editTextPage || 1) - 1),
          { x: 50, y: 720, width: 280, height: 30 },
          editTextReplacement || 'ข้อความที่แก้ไขแล้ว'
        );
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `edited_text_${files[0].name}`, 'แก้ไขข้อความใน PDF');
      } else if (activeTool === 'retouch_watermarks') {
        const bytes = await retouchWatermarkPdf(files[0], { x: 50, y: 350, width: 500, height: Math.max(60, retouchBrushSize * 2) });
        handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `retouched_${files[0].name}`, 'รีทัชลบลายน้ำภาพสแกน');
      }
    } catch (err: any) {
      console.error(err);
      alert(err?.message || 'เกิดข้อผิดพลาดในการประมวลผล PDF');
    } finally {
      // handleProcessSuccess อ่านค่านี้ไปแล้วตอนถูกเรียก จึงล้างได้ทันที
      // (กันไม่ให้ค่าค้างไปล็อกไฟล์ของเครื่องมือแก้ไขบนหน้าที่ดาวน์โหลดผ่าน onDownload)
      relockOutputRef.current = null;
      setPdfToWordProgress('');
      setPdfToExcelProgress('');
      setIsProcessing(false);
    }
  };

  // ---------------- ใบเสนอราคา: สร้างไฟล์ (ใช้กับปุ่มตัวอย่าง) / ดาวน์โหลด ----------------
  /** สร้าง PDF ใบเสนอราคาจากข้อมูลในฟอร์ม — โลโก้ที่ผู้ใช้เลือกเอง หรือโลโก้ QISHENG ที่มากับแอป */
  const buildQuotePdf = async (): Promise<Uint8Array> => {
    let logoBytes: Uint8Array | undefined;
    try {
      const resp = await fetch(quoteData.logoDataUrl || DEFAULT_LOGO_URL);
      if (resp.ok) logoBytes = new Uint8Array(await resp.arrayBuffer());
    } catch { /* ไม่มีโลโก้ก็สร้างได้ */ }
    const { logoDataUrl: _logo, ...quoteFields } = quoteData;
    return generateQuotationPdf({ ...quoteFields, logoBytes });
  };
  /** ดาวน์โหลดไฟล์ที่สร้างแล้ว + นับเลขที่นี้ว่าออกแล้ว แล้วเลื่อนฟอร์มเป็นเลขถัดไป (ดูตัวอย่างอย่างเดียวไม่นับ) */
  const downloadQuotePdf = (bytes: Uint8Array, issuedNo: string) => {
    handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), `${issuedNo || 'quotation'}.pdf`, 'สร้างใบเสนอราคา');
    const nextNo = markQuoteNoIssued(issuedNo);
    setQuoteData(prev => (prev.quoteNo === issuedNo ? { ...prev, quoteNo: nextNo } : prev));
  };

  // ---------------- แม่แบบเอกสาร: สร้างไฟล์ / ดูตัวอย่าง ----------------
  /** แบบฟอร์มเปล่ามีเส้นจุดให้กรอก (ตามแบบที่ผู้ใช้ส่ง): หนังสือมอบอำนาจ, หนังสือรับรองเงินเดือน — แม่แบบอื่นใช้ตัวสร้างเดิม */
  const buildTemplatePdf = async (tpl: string): Promise<Uint8Array> => {
    if (tpl === 'power_of_attorney') return generatePowerOfAttorneyPdf();
    if (tpl === 'salary_cert') return generateSalaryCertPdf();
    if (tpl === 'rent_contract') return generateRentContractPdf({ clauses: rentClauses });
    // ข้อมูลบริษัท + โลโก้ ชุดเดียวกับใบเสนอราคา (ค่าคงที่ของบริษัท / โลโก้ที่เลือกไว้) — ใช้กับหัวจดหมาย
    const profile = createDefaultQuotation();
    if (tpl === 'employment_contract') {
      return generateEmploymentContractPdf({ clauses: employClauses, employer: { name: profile.company.name, address: profile.company.address, taxId: profile.company.taxId } });
    }
    const loadLogo = async () => {
      try {
        const resp = await fetch(profile.logoDataUrl || DEFAULT_LOGO_URL);
        if (resp.ok) return new Uint8Array(await resp.arrayBuffer());
      } catch { /* ไม่มีโลโก้ก็สร้างได้ */ }
      return undefined;
    };
    if (tpl === 'billing_note') {
      return generateBillingNotePdf({ company: profile.company, header: billingHeader, logoBytes: await loadLogo(), data: billingData });
    }
    if (FORMAL_SPECS[tpl]) {
      // แก้ได้เฉพาะข้อสัญญา: แม่แบบตั้งต้น + ข้อสัญญาที่แก้ / แม่แบบกรอกได้: ใช้สเปกที่กรอก
      const spec = CLAUSES_ONLY_TEMPLATES.has(tpl) ? clausesOnlySpec(FORMAL_SPECS[tpl], formalSpecFor(tpl))
        : (EDITABLE_FORMAL_TEMPLATES.has(tpl) && formalSpecFor(tpl)) || FORMAL_SPECS[tpl];
      return generateFormalDocPdf(spec, { company: profile.company, logoBytes: await loadLogo() });
    }
    if (tpl === 'receipt_voucher') {
      const logoBytes = await loadLogo();
      // จำนวนเงินที่รับ เว้นว่าง = ยอดรวมทั้งสิ้น (เมื่อมีรายการ)
      const hasItems = (receiptData.items ?? []).some(it => it.desc.trim() || Number(it.price));
      const net = computeReceiptTotals(receiptData.items ?? [], receiptData.deposit, receiptData.vatRate).netSatang;
      const amount = receiptData.payment?.amount?.trim()
        || (hasItems ? (net / 100).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) : '');
      return generateReceiptPdf({
        kind: receiptKind, copy: receiptCopy, company: profile.company, logoBytes,
        data: { ...receiptData, payment: { ...receiptData.payment, amount } },
      });
    }
    return generateTemplatePdf(tpl);
  };
  /** ปุ่มล่างรายการแม่แบบ = ดูตัวอย่าง (ปุ่มแผงขวา = ดาวน์โหลดทันที) */
  const [templatePreview, setTemplatePreview] = useState<{ bytes: Uint8Array; tpl: string; fileName: string } | null>(null);
  /** ชื่อไฟล์: ใบเสร็จ/ใบสำคัญรับใช้เลขที่เอกสาร แม่แบบอื่นใช้รหัสแม่แบบ */
  const templateFileName = (tpl: string) => {
    if (tpl === 'receipt_voucher' && receiptData.docNo?.trim()) return `${receiptData.docNo.trim()}.pdf`;
    if (tpl === 'billing_note' && billingData.docNo?.trim()) return `${billingData.docNo.trim()}.pdf`;
    return `${tpl}.pdf`;
  };
  /** ดาวน์โหลด + (ใบเสร็จ/ใบสำคัญรับ) นับเลขที่นี้ว่าออกแล้ว แล้วเลื่อนเป็นเลขถัดไป */
  const downloadTemplatePdf = (bytes: Uint8Array, tpl: string, fileName: string) => {
    handleProcessSuccess(new Blob([bytes as any], { type: 'application/pdf' }), fileName, 'สร้างเอกสารจากเทมเพลต');
    if (tpl === 'billing_note' && billingData.docNo?.trim()) {
      const issued = billingData.docNo.trim();
      const next = markBillingNoIssued(issued);
      setBillingData(prev => (prev.docNo?.trim() === issued ? { ...prev, docNo: next } : prev));
    }
    if (tpl === 'receipt_voucher' && receiptData.docNo?.trim()) {
      const issued = receiptData.docNo.trim();
      const next = markReceiptNoIssued(receiptKind, issued);
      setReceiptData(prev => (prev.docNo?.trim() === issued ? { ...prev, docNo: next } : prev));
    }
  };
  const [templatePreviewBusy, setTemplatePreviewBusy] = useState(false);
  const openTemplatePreview = async () => {
    setTemplatePreviewBusy(true);
    try { setTemplatePreview({ bytes: await buildTemplatePdf(selectedTemplate), tpl: selectedTemplate, fileName: templateFileName(selectedTemplate) }); }
    catch (err: any) { alert(`สร้างตัวอย่างไม่สำเร็จ: ${err?.message || err}`); }
    finally { setTemplatePreviewBusy(false); }
  };
  const closeTemplatePreview = useCallback(() => setTemplatePreview(null), []);

  const handleProcessSuccess = async (blob: Blob, filename: string, _title?: string) => {
    // อ่านค่าทันที (ก่อน await) เพราะ handleGenerate จะล้างค่าใน finally
    const relock = relockOutputRef.current;
    if (!relock) {
      downloadBlob(blob, filename);
      return;
    }
    try {
      const { blob: lockedBlob } = await relockPdfOutput(blob, filename, relock.password, relock.algorithm);
      downloadBlob(lockedBlob, filename);
    } catch (err: any) {
      console.error('[relockPdfOutput]', err);
      alert('ไม่สามารถตั้งรหัสผ่านให้ไฟล์ผลลัพธ์ได้ จึงยกเลิกการดาวน์โหลด: ' + (err?.message || ''));
    }
  };

  const downloadBlob = (blob: Blob, filename: string) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  function onDocumentLoadSuccess({ numPages }: { numPages: number }) {
    setNumPages(numPages);
    if (activeTool !== 'remove_blank') {
      setSelectedPages([]);
    }
    const initialPages = Array.from({ length: numPages }, (_, i) => i + 1);
    setOrganizePages(initialPages);
    if (isMergePagesMode) {
      setOrderStr(initialPages.join(', '));
    }
  }

  const moveOrganizePage = (fromIndex: number, toIndex: number) => {
    if (fromIndex === toIndex || fromIndex < 0 || toIndex < 0) return;
    const updated = PageReducers.reorderPages(organizeDocPages, fromIndex, toIndex);
    if (updated === organizeDocPages) return;
    setOrganizeDocPages(updated);
    setOrganizeHistory(h => pushHistory(h, updated));
  };

  const moveOrganizePageBefore = (sourceId: string, targetId: string) => {
    const updated = PageReducers.movePageBefore(organizeDocPages, sourceId, targetId);
    if (updated === organizeDocPages) return;
    setOrganizeDocPages(updated);
    setOrganizeHistory(h => pushHistory(h, updated));
  };

  const moveOrganizePageAfter = (sourceId: string, targetId: string) => {
    const updated = PageReducers.movePageAfter(organizeDocPages, sourceId, targetId);
    if (updated === organizeDocPages) return;
    setOrganizeDocPages(updated);
    setOrganizeHistory(h => pushHistory(h, updated));
  };

  const rotateOrganizePage = (pageId: string, delta: number = 90) => {
    const updated = PageReducers.rotatePage(organizeDocPages, pageId, delta);
    setOrganizeDocPages(updated);
    setOrganizeHistory(h => pushHistory(h, updated));
  };

  const deleteOrganizePage = (pageId: string) => {
    const deletedIdx = organizeDocPages.findIndex(p => p.id === pageId);
    const targetPage = deletedIdx >= 0 ? organizeDocPages[deletedIdx] : undefined;
    if (targetPage) {
      documentRegistry.releaseRef(targetPage.sourceDocumentId);
    }
    const updated = PageReducers.deletePage(organizeDocPages, pageId);
    setOrganizeDocPages(updated);
    setOrganizeHistory(h => pushHistory(h, updated));
    if (organizeAddSlotIndex !== null && deletedIdx >= 0) {
      const nextSlot = deletedIdx < organizeAddSlotIndex ? organizeAddSlotIndex - 1 : organizeAddSlotIndex;
      setOrganizeAddSlotIndex(nextSlot >= updated.length ? null : Math.max(0, nextSlot));
    }
  };

  const handleZoomOrganizePage = (pageItem: PageModel) => {
    const regDoc = documentRegistry.getDocument(pageItem.sourceDocumentId);
    const file = regDoc ? regDoc.file : (files[0] || null);
    const isImageDoc = regDoc?.type === 'image' || pageItem.type === 'inserted_image';
    const currentIndex = organizeDocPages.findIndex(p => p.id === pageItem.id);
    const slotNumber = currentIndex >= 0 ? currentIndex + 1 : pageItem.sourcePageIndex + 1;

    setZoomTarget({
      file: isImageDoc ? undefined : (file || undefined),
      pageNumber: pageItem.sourcePageIndex + 1,
      title: `${pageItem.label} — ลำดับที่ #${slotNumber}`,
      imageUrl: pageItem.thumbnailUrl || regDoc?.thumbnailUrls?.get(pageItem.sourcePageIndex),
      rotation: pageItem.rotationDelta || 0,
      isImage: isImageDoc,
    });
  };

  const handleUndoOrganize = () => {
    const next = undoHistory(organizeHistory);
    if (next && next.present.length > 0) {
      setOrganizeDocPages(next.present);
      setOrganizeHistory(next);
    }
  };

  const handleRedoOrganize = () => {
    const next = redoHistory(organizeHistory);
    if (next && next.present.length > 0) {
      setOrganizeDocPages(next.present);
      setOrganizeHistory(next);
    }
  };

  const handleInsertConfirmed = (newPages: PageModel[]) => {
    const { mode, targetSlot } = insertModalState;
    let updated: PageModel[];
    if (mode === 'insert') {
      updated = PageReducers.insertPages(organizeDocPages, targetSlot, newPages);
    } else {
      if (newPages.length > 0) {
        if (organizeDocPages[targetSlot]) {
          documentRegistry.releaseRef(organizeDocPages[targetSlot].sourceDocumentId);
        }
        updated = PageReducers.replacePage(organizeDocPages, targetSlot, newPages[0]);
        if (newPages.length > 1) {
          updated = PageReducers.insertPages(updated, targetSlot + 1, newPages.slice(1));
        }
      } else {
        updated = organizeDocPages;
      }
    }
    const newHist = pushHistory(organizeHistory, updated);
    setOrganizeDocPages(updated);
    setOrganizeHistory(newHist);
    setNumPages(updated.length);
    if (mode === 'insert' && newPages.length > 0 && organizeAddSlotIndex !== null && targetSlot <= organizeAddSlotIndex) {
      const shifted = organizeAddSlotIndex + newPages.length;
      setOrganizeAddSlotIndex(shifted >= updated.length ? null : shifted);
    }

    // ซิงค์ไฟล์ PDF ที่แทรกจากโหมด "รวมเป็นหน้า" เข้าไปใน `files` ด้วย เพื่อให้สลับไปโหมด "รวมเป็นไฟล์" แล้วแสดงครบและไม่หายเมื่อกลับมา
    if (activeTool === 'merge' && newPages.length > 0) {
      const seenDocIds = new Set<string>();
      const addedPdfFiles: File[] = [];
      for (const page of newPages) {
        if (seenDocIds.has(page.sourceDocumentId)) continue;
        seenDocIds.add(page.sourceDocumentId);
        const regDoc = documentRegistry.getDocument(page.sourceDocumentId);
        if (regDoc?.file && isPdfFile(regDoc.file)) {
          addedPdfFiles.push(regDoc.file);
        }
      }
      if (addedPdfFiles.length > 0) {
        const nextFiles = [...files];
        let changed = false;
        for (const f of addedPdfFiles) {
          if (!nextFiles.includes(f)) {
            nextFiles.push(f);
            changed = true;
          }
        }
        if (changed) {
          loadedOrganizeFilesRef.current = nextFiles;
          setFiles(nextFiles);
        }
      }
    }
  };

  /** เปิดหน้าต่างเลือกไฟล์โดยตรง (เลือกได้หลายไฟล์พร้อมกัน ทั้ง PDF และรูปภาพ) สำหรับโหมดรวมเป็นหน้า */
  const openOrganizeDirectPicker = (targetSlot: number) => {
    organizeInsertSlotRef.current = targetSlot;
    organizeAddInputRef.current?.click();
  };

  /** เพิ่มไฟล์ PDF/รูปภาพหลายไฟล์พร้อมกันลงตำแหน่งที่เลือกในโหมดรวมเป็นหน้าทันที พร้อมซิงค์เข้า files */
  const handleOrganizeDirectAddFiles = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const incoming = e.target.files ? Array.from(e.target.files) : [];
    e.target.value = '';
    if (incoming.length === 0) return;

    const validFiles = incoming.filter(f => isPdfFile(f) || isImageFile(f));
    if (validFiles.length === 0) {
      alert('กรุณาเลือกไฟล์ PDF หรือรูปภาพ (PNG, JPG, WEBP)');
      return;
    }

    const requestedSlot = organizeInsertSlotRef.current;
    organizeInsertSlotRef.current = null;
    setIsAddingOrganizeFiles(true);

    try {
      const newPages: PageModel[] = [];
      const addedPdfFiles: File[] = [];
      const stamp = Date.now();

      for (let fIdx = 0; fIdx < validFiles.length; fIdx++) {
        const file = validFiles[fIdx];
        const regDoc = await documentRegistry.registerDocument(file, pdfjs);
        if (isPdfFile(file)) {
          addedPdfFiles.push(file);
        }
        for (let pIndex = 0; pIndex < regDoc.pageCount; pIndex++) {
          const thumb = await documentRegistry.getThumbnail(regDoc.id, pIndex, pdfjs);
          newPages.push({
            id: `page_${regDoc.id}_ins${fIdx}_p${pIndex}_${stamp}`,
            sourceDocumentId: regDoc.id,
            sourcePageIndex: pIndex,
            type: regDoc.type === 'image' ? 'inserted_image' : 'inserted_pdf',
            rotationDelta: 0,
            label: regDoc.type === 'image' ? file.name : `${file.name} (หน้า ${pIndex + 1})`,
            thumbnailUrl: thumb || '',
            originalPageNumber: pIndex + 1,
          });
          documentRegistry.addRef(regDoc.id);
        }
      }

      if (newPages.length > 0) {
        const insertAt = Math.max(
          0,
          Math.min(requestedSlot ?? organizeDocPages.length, organizeDocPages.length)
        );
        const updated = PageReducers.insertPages(organizeDocPages, insertAt, newPages);
        const newHist = pushHistory(organizeHistory, updated);
        setOrganizeDocPages(updated);
        setOrganizeHistory(newHist);
        setNumPages(updated.length);

        if (organizeAddSlotIndex !== null && insertAt <= organizeAddSlotIndex) {
          const shifted = organizeAddSlotIndex + newPages.length;
          setOrganizeAddSlotIndex(shifted >= updated.length ? null : shifted);
        }

        if (activeTool === 'merge' && addedPdfFiles.length > 0) {
          const nextFiles = [...files];
          let changed = false;
          for (const f of addedPdfFiles) {
            if (!nextFiles.includes(f)) {
              nextFiles.push(f);
              changed = true;
            }
          }
          if (changed) {
            loadedOrganizeFilesRef.current = nextFiles;
            setFiles(nextFiles);
          }
        }
      }
    } catch (err) {
      console.error('Error adding files directly in merge pages mode:', err);
      alert('ไม่สามารถอ่านไฟล์บางไฟล์ได้ กรุณาตรวจสอบว่าเป็นไฟล์ PDF หรือรูปภาพที่สมบูรณ์');
    } finally {
      setIsAddingOrganizeFiles(false);
    }
  };

  const resetOrganizePages = () => {
    setOrganizeAddSlotIndex(null);
    if (organizeHistory.past.length > 0) {
      const original = organizeHistory.past[0];
      if (original && original.length > 0) {
        setOrganizeDocPages(original);
        setOrganizeHistory(createInitialHistory(original));
      }
    }
  };

  const reverseOrganizePages = () => {
    const reversed = [...organizeDocPages].reverse();
    setOrganizeDocPages(reversed);
    setOrganizeHistory(h => pushHistory(h, reversed));
  };

  const handleOrderStrChange = (val: string) => {
    setOrderStr(val);
    const parsed = val
      .split(',')
      .map(s => parseInt(s.trim(), 10))
      .filter(n => !isNaN(n) && n >= 1 && n <= (numPages || 9999));
    if (parsed.length > 0) {
      setOrganizePages(parsed);
    }
  };

  const handlePageDragStart = (e: React.DragEvent, index: number) => {
    if (!isMergePagesMode) return;
    setDraggedPageIndex(index);
    setDragOverPageIndex(index);
    e.dataTransfer.effectAllowed = 'move';
    e.dataTransfer.setData('text/plain', String(index));
  };

  const handlePageDragOver = (e: React.DragEvent, index: number) => {
    if (!isMergePagesMode) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = 'move';
    if (dragOverPageIndex !== index) {
      setDragOverPageIndex(index);
    }
  };

  const handlePageDrop = (e: React.DragEvent, targetIndex: number) => {
    if (!isMergePagesMode) return;
    e.preventDefault();
    e.stopPropagation();
    const sourceIndex = draggedPageIndex;
    const destIndex = dragOverPageIndex !== null ? dragOverPageIndex : targetIndex;

    if (sourceIndex !== null && destIndex !== null && sourceIndex !== destIndex) {
      moveOrganizePage(sourceIndex, destIndex);
    }
    setDraggedPageIndex(null);
    setDragOverPageIndex(null);
  };

  const handlePageDragEnd = () => {
    setDraggedPageIndex(null);
    setDragOverPageIndex(null);
  };

  const togglePageSelection = (pageNumber: number) => {
    // ในโหมด "ลบหน้าว่าง" อนุญาตให้ติ๊ก/ยกเลิกได้เฉพาะหน้าที่ระบบตรวจพบว่าเป็นหน้าว่างจริงเท่านั้น (ห้ามเลือกหน้าที่มีเนื้อหา)
    if (activeTool === 'remove_blank' && !detectedBlankPages.includes(pageNumber)) {
      return;
    }
    if (isMergePagesMode) {
      setSelectedPages(prev =>
        prev.includes(pageNumber) ? prev.filter(p => p !== pageNumber) : [...prev, pageNumber]
      );
    } else {
      setSelectedPages(prev =>
        prev.includes(pageNumber)
          ? prev.filter(p => p !== pageNumber)
          : [...prev, pageNumber].sort((a, b) => a - b)
      );
    }
  };

  const selectAll = () => {
    if (!numPages) return;
    const all = Array.from({ length: numPages }, (_, i) => i + 1);
    setSelectedPages(all);
  };

  const deselectAll = () => {
    setSelectedPages([]);
  };

  const isGeneratorTool = ['quotation_maker', 'doc_templates', 'qr_generator', 'barcode_generator'].includes(activeTool);

  const isActionDisabled =
    (!isGeneratorTool && files.length === 0) ||
    isProcessing ||
    (activeTool === 'split' && splitMode === 'ranges' && selectedPages.length === 0 && rangesStr === '') ||
    (activeTool === 'delete' && selectedPages.length === 0 && deleteStr === '') ||
    (activeTool === 'watermark' && wmMode === 'image' && !wmImageFile) ||
    (isMergePagesMode && (organizeDocPages.length === 0 || isInitializingOrganize || isAddingOrganizeFiles)) ||
    (activeTool === 'remove_blank' && (isScanningBlanks || selectedPages.filter(p => detectedBlankPages.includes(p)).length === 0)) ||
    (activeTool === 'protect' && (!protectPassword || protectPassword !== protectConfirmPassword)) ||
    (activeTool === 'unlock' && (isCheckingUnlockEncryption || (unlockEncryptionInfo?.status === 'user_password_required' && !unlockPassword))) ||
    (activeTool === 'qr_generator' && !qrResolved.payload) ||
    (activeTool === 'repair' &&
      (isDiagnosing || isDeepScanning || (!repairDiagnosis?.canRepair && !deepScanResult?.canSalvage)));

  const hubSearchInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (viewMode !== 'hub') return;
    const onKeyDown = (e: KeyboardEvent) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault();
        hubSearchInputRef.current?.focus();
        hubSearchInputRef.current?.select();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [viewMode]);

  return (
    <div className="flex flex-col h-screen w-full bg-[#F8FAFC] text-slate-900 font-sans antialiased overflow-hidden select-none">
      <ModuleTaskbar
        currentModule="pdf_tools"
        breadcrumbs={
          validTool
            ? [
                { label: 'คลังเครื่องมือ PDF', href: '/' },
                { label: currentToolMeta.name, active: true },
              ]
            : [{ label: 'คลังเครื่องมือจัดการเอกสาร PDF', active: true }]
        }
      >
        <div className="flex items-center gap-1.5 shrink-0">
          {files.length > 0 && viewMode === 'workspace' && (
            <div className="relative shrink-0">
              <button
                type="button"
                data-testid="tool-switcher-btn"
                onClick={() => setShowToolSwitcher(prev => !prev)}
                className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-gradient-to-r from-violet-600 via-indigo-600 to-sky-600 text-white text-xs font-bold shadow-xs hover:shadow-md transition-all cursor-pointer active:scale-95 whitespace-nowrap"
                title="ส่งไฟล์นี้ไปทำเครื่องมืออื่นทันทีโดยไม่ต้องดาวน์โหลดก่อน"
              >
                <Sparkles size={13} className="text-amber-300 shrink-0" />
                <span className="hidden xl:inline">ส่งต่อไปทำอย่างอื่น</span>
                <span className="xl:hidden">ส่งต่อ</span>
                <span className="text-[10px] bg-white/20 px-1.5 py-0.2 rounded-md font-mono shrink-0">{files.length}</span>
              </button>

              {showToolSwitcher && (
                <>
                  <div
                    className="fixed inset-0 z-40"
                    onClick={() => setShowToolSwitcher(false)}
                  />
                  <div className="absolute right-0 top-full mt-2 w-72 bg-white rounded-2xl shadow-2xl border border-slate-200/90 p-2.5 z-50 space-y-1 animate-in fade-in zoom-in-95 duration-150">
                    <div className="px-2.5 py-1.5 text-[11px] font-bold text-slate-500 border-b border-slate-100 flex items-center justify-between">
                      <span>เลือกเครื่องมือที่ต้องการทำต่อ</span>
                      <span className="text-[10px] text-emerald-600 font-semibold">ไม่ต้องดาวน์โหลดก่อน</span>
                    </div>
                    <div className="max-h-80 overflow-y-auto space-y-1 pt-1">
                      {[
                        { id: 'e_sign' as ToolType, icon: PenTool, name: '✍️ เซ็นชื่อ & ตรายาง', desc: 'เซ็นลายเซ็น ประทับตรา' },
                        { id: 'compress' as ToolType, icon: Minimize2, name: '🗜️ บีบอัดลดขนาด', desc: 'ลดขนาดไฟล์ให้เล็กลง' },
                        { id: 'page_numbers' as ToolType, icon: Hash, name: '🏷️ ใส่เลขหน้า PDF', desc: 'เพิ่มเลขหน้าที่ X จาก Y' },
                        { id: 'watermark' as ToolType, icon: Stamp, name: '💧 ใส่ลายน้ำเอกสาร', desc: 'ปั๊มข้อความลับ สำเนา' },
                        { id: 'protect' as ToolType, icon: Lock, name: '🔒 ล็อครหัสผ่าน', desc: 'ป้องกันเอกสารด้วย AES' },
                        { id: 'split' as ToolType, icon: Scissors, name: '✂️ แยกไฟล์ / แยกหน้า', desc: 'ตัดแบ่งเอกสารออกเป็นไฟล์ย่อย' },
                        { id: 'burst' as ToolType, icon: Archive, name: '💥 แตกไฟล์รายหน้า (ZIP)', desc: '1 หน้า = 1 ไฟล์แยก' },
                        { id: 'merge' as ToolType, icon: Layers, name: '🔄 รวมไฟล์ / จัดเรียงหน้า PDF', desc: 'รวมทั้งไฟล์ หรือสลับ ลบ หมุนรายหน้า' },
                      ]
                        .filter(t => t.id !== activeTool)
                        .map(t => {
                          const IconC = t.icon;
                          return (
                            <button
                              key={t.id}
                              type="button"
                              onClick={() => switchToolWithActiveFiles(t.id)}
                              className="w-full flex items-center gap-2.5 p-2 rounded-xl text-left hover:bg-slate-100/80 transition-colors cursor-pointer group"
                            >
                              <div className="w-7 h-7 rounded-lg bg-slate-100 group-hover:bg-violet-100 text-slate-600 group-hover:text-violet-600 flex items-center justify-center shrink-0 transition-colors">
                                <IconC size={14} />
                              </div>
                              <div className="min-w-0 flex-1">
                                <div className="text-xs font-bold text-slate-800 truncate">{t.name}</div>
                                <div className="text-[10px] text-slate-400 truncate">{t.desc}</div>
                              </div>
                            </button>
                          );
                        })}
                    </div>
                  </div>
                </>
              )}
            </div>
          )}
          <div className="hidden 2xl:inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700 bg-emerald-50 px-2.5 py-1 rounded-full border border-emerald-200/80 shrink-0 whitespace-nowrap">
            <ShieldCheck size={14} className="text-emerald-600 shrink-0" aria-hidden="true" />
            <span>ประมวลผลในเครื่อง 100%</span>
          </div>
        </div>
      </ModuleTaskbar>

      {activeTool === 'bank_statement' && viewMode === 'workspace' ? (
        <div className="flex-1 w-full min-h-0 overflow-hidden flex flex-col bg-slate-100">
          <BankStatementToolView
            initialFile={files[0] || null}
            onClose={() => {
              setFiles([]);
              goToHub();
            }}
          />
        </div>
      ) : (
        activeTool === 'e_sign' ||
        activeTool === 'edit_pdf_text' ||
        activeTool === 'retouch_watermarks'
      ) && files.length > 0 && viewMode === 'workspace' ? (
        <div className="flex-1 w-full min-h-0 overflow-hidden flex flex-col bg-slate-100">
          {activeTool === 'edit_pdf_text' ? (
            <PdfTextEditor
              file={files[0]}
              onClose={() => setFiles([])}
              onBackToHub={() => goToHub()}
              onDownload={(blob, filename) => handleProcessSuccess(blob, filename, 'แก้ไขข้อความใน PDF')}
            />
          ) : (
          <PdfFormFillerEditor
            file={files[0]}
            mode={activeTool === 'retouch_watermarks' ? 'retouch' : 'e_sign'}
            initialToolMode={activeTool === 'e_sign' ? 'signature' : 'whiteout'}
            editorTitle={
              activeTool === 'e_sign'
                ? '✍️ สตูดิโอเซ็นชื่อและประทับตรายาง'
                : '✨ สตูดิโอรีทัช & ฟอกคราบลายน้ำภาพสแกน'
            }
            onClose={() => setFiles([])}
            onBackToHub={() => goToHub()}
            onDownload={(blob, filename) => handleProcessSuccess(blob, filename, 'สตูดิโอจัดการเอกสาร')}
          />
          )}
        </div>
      ) : viewMode === 'hub' ? (
        /* ============================================================================
         * VIEW MODE 1: ALL TOOLS BENTO HUB (Bright, Cheerful, Scalable to 50+ Tools)
         * ============================================================================ */
        <div className="flex-1 min-h-0 overflow-y-auto bg-[#F8FAFC]">
          <div className="max-w-[1440px] mx-auto px-4 py-6 md:px-8 md:py-8 space-y-6">
            {/* Clean Light Studio Hero Banner */}
            <div className="relative rounded-3xl bg-gradient-to-r from-white via-[#F7FAFF] to-[#EDF3FF] border border-slate-200/90 p-6 md:p-8 text-slate-900 shadow-sm overflow-hidden">
              {/* Decorative Right Dot-Grid & Soft Document Illustration */}
              <div
                aria-hidden="true"
                className="pointer-events-none select-none absolute inset-y-0 right-0 w-full md:w-[52%] overflow-hidden"
              >
                <div
                  className="absolute inset-0 opacity-60"
                  style={{
                    backgroundImage: 'radial-gradient(#cbd5e1 1.25px, transparent 1.25px)',
                    backgroundSize: '18px 18px',
                    WebkitMaskImage: 'linear-gradient(to right, transparent 0%, rgba(0,0,0,0.9) 35%, black 100%)',
                    maskImage: 'linear-gradient(to right, transparent 0%, rgba(0,0,0,0.9) 35%, black 100%)',
                  }}
                />
                {/* Ambient Soft Blue Glow */}
                <div className="hidden sm:block absolute -right-12 -top-12 w-72 h-72 rounded-full bg-sky-200/40 blur-3xl" />
                <div className="hidden sm:block absolute right-24 -bottom-16 w-64 h-64 rounded-full bg-indigo-200/40 blur-3xl" />
                {/* Back Tilted Document Card */}
                <div className="hidden md:block absolute right-[72px] top-6 w-40 h-52 rounded-2xl bg-gradient-to-br from-sky-200/70 via-indigo-200/60 to-violet-200/70 border border-white/60 shadow-sm -rotate-12" />
                {/* Front Tilted Document Card with Soft Lines */}
                <div className="hidden md:flex flex-col gap-3 absolute right-4 top-3 w-44 h-56 rounded-2xl bg-gradient-to-b from-white/95 to-slate-50/90 border border-slate-200/70 shadow-lg shadow-indigo-500/10 p-5 rotate-[11deg]">
                  <div className="h-2.5 w-2/3 rounded-full bg-slate-200/90" />
                  <div className="h-2 w-full rounded-full bg-slate-200/70" />
                  <div className="h-2 w-11/12 rounded-full bg-slate-200/70" />
                  <div className="h-2 w-5/6 rounded-full bg-slate-200/60" />
                  <div className="mt-2 h-2 w-full rounded-full bg-slate-200/60" />
                  <div className="h-2 w-3/4 rounded-full bg-slate-200/50" />
                </div>
              </div>

              <div className="relative z-10 flex flex-col gap-2 max-w-2xl">
                <div className="inline-flex items-center gap-1.5 w-fit px-3 py-1 rounded-full bg-indigo-50/90 border border-indigo-200/80 text-indigo-700 text-xs font-semibold">
                  <Sparkles size={13} className="text-indigo-500" aria-hidden="true" />
                  <span>PDF & Document Super App • รองรับการขยายเครื่องมือไม่จำกัด</span>
                </div>
                <h1 className="text-xl md:text-2xl font-extrabold tracking-tight text-slate-900 mt-0.5">
                  คลังเครื่องมือจัดการเอกสาร PDF ครบวงจร
                </h1>
                <p className="text-xs md:text-sm text-slate-500 leading-relaxed">
                  เลือกเครื่องมือจากหมวดหมู่ด้านล่าง หรือกดติดดาว (★) เครื่องมือที่ใช้บ่อยเพื่อปักหมุดไว้ด้านบนสุด
                </p>
              </div>

              {/* Category Filter Pills inside Hero */}
              <div className="relative z-10 mt-6 pt-5 border-t border-slate-200/80 flex items-center flex-wrap gap-2.5 pb-1">
                <button
                  type="button"
                  onClick={() => setHubCategory('all')}
                  className={`font-heading px-5 py-2.5 rounded-full text-sm sm:text-[15px] font-semibold tracking-tight whitespace-nowrap flex items-center gap-2 transition-all duration-150 cursor-pointer ${
                    hubCategory === 'all'
                      ? 'bg-gradient-to-r from-[#1E3A8A] to-indigo-700 text-white shadow-md shadow-indigo-900/20 ring-2 ring-indigo-500/20'
                      : 'bg-white text-slate-800 border border-slate-200/90 shadow-sm hover:border-indigo-400 hover:text-indigo-700 hover:bg-indigo-50/50 hover:-translate-y-0.5 hover:shadow'
                  }`}
                >
                  <LayoutGrid size={15} className={hubCategory === 'all' ? 'text-sky-200' : 'text-indigo-500'} aria-hidden="true" />
                  <span>ทั้งหมด</span>
                </button>
                <button
                  type="button"
                  onClick={() => setHubCategory('favorites')}
                  className={`font-heading px-5 py-2.5 rounded-full text-sm sm:text-[15px] font-semibold tracking-tight whitespace-nowrap flex items-center gap-2 transition-all duration-150 cursor-pointer ${
                    hubCategory === 'favorites'
                      ? 'bg-gradient-to-r from-[#1E3A8A] to-indigo-700 text-white shadow-md shadow-indigo-900/20 ring-2 ring-indigo-500/20'
                      : 'bg-white text-slate-800 border border-slate-200/90 shadow-sm hover:border-amber-400 hover:text-amber-700 hover:bg-amber-50/50 hover:-translate-y-0.5 hover:shadow'
                  }`}
                >
                  <Star
                    size={15}
                    className={hubCategory === 'favorites' ? 'fill-amber-300 text-amber-300' : 'fill-amber-400 text-amber-400'}
                    aria-hidden="true"
                  />
                  <span>รายการโปรด</span>
                </button>
                {TOOL_CATEGORIES.map(cat => {
                  const isActive = hubCategory === cat.id;
                  const CatIcon =
                    cat.id === 'pages' ? Layers
                      : cat.id === 'convert' ? RefreshCw
                      : cat.id === 'edit_sign' ? PenTool
                      : cat.id === 'security' ? ShieldCheck
                      : cat.id === 'business' ? Briefcase
                      : FileSpreadsheet;
                  const iconColor = isActive
                    ? 'text-sky-200'
                    : cat.id === 'pages' ? 'text-sky-500'
                    : cat.id === 'convert' ? 'text-teal-500'
                    : cat.id === 'edit_sign' ? 'text-violet-500'
                    : cat.id === 'security' ? 'text-indigo-500'
                    : cat.id === 'business' ? 'text-amber-500'
                    : 'text-emerald-600';
                  return (
                    <button
                      key={cat.id}
                      type="button"
                      onClick={() => setHubCategory(cat.id)}
                      className={`font-heading px-5 py-2.5 rounded-full text-sm sm:text-[15px] font-semibold tracking-tight whitespace-nowrap flex items-center gap-2 transition-all duration-150 cursor-pointer ${
                        isActive
                          ? cat.id === 'excel'
                            ? 'bg-gradient-to-r from-emerald-600 to-teal-600 text-white shadow-md shadow-emerald-700/20 ring-2 ring-emerald-500/20'
                            : 'bg-gradient-to-r from-[#1E3A8A] to-indigo-700 text-white shadow-md shadow-indigo-900/20 ring-2 ring-indigo-500/20'
                          : 'bg-white text-slate-800 border border-slate-200/90 shadow-sm hover:border-indigo-400 hover:text-indigo-700 hover:bg-indigo-50/50 hover:-translate-y-0.5 hover:shadow'
                      }`}
                    >
                      <CatIcon size={15} className={iconColor} aria-hidden="true" />
                      <span>{cat.label}</span>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Pinned Favorites Header + Moved Global Search Box */}
            <div className="space-y-3">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                {hubCategory === 'all' && !toolSearch && favoriteTools.length > 0 ? (
                  <div className="flex items-center gap-2">
                    <div className="w-6 h-6 rounded-lg bg-amber-100 text-amber-600 flex items-center justify-center">
                      <Star size={14} className="fill-amber-500 text-amber-500" aria-hidden="true" />
                    </div>
                    <h2 className="font-heading text-lg sm:text-xl font-bold tracking-tight text-slate-900">
                      เครื่องมือที่ปักหมุดไว้ (Pinned Favorites)
                    </h2>
                  </div>
                ) : toolSearch ? (
                  <div className="flex items-center gap-2">
                    <h2 className="text-sm font-extrabold text-slate-800">
                      ผลการค้นหา &ldquo;{toolSearch}&rdquo;
                    </h2>
                    <span className="text-xs font-mono text-slate-400">({hubFilteredTools.length})</span>
                  </div>
                ) : (
                  <div className="hidden sm:block" />
                )}

                {/* Global Hub Search Box (replaced the pin hint text) */}
                <div className="w-full sm:w-80 lg:w-96 relative shrink-0 sm:ml-auto">
                  <Search size={15} className="absolute left-3.5 top-1/2 -translate-y-1/2 text-slate-400 pointer-events-none" aria-hidden="true" />
                  <input
                    ref={hubSearchInputRef}
                    type="text"
                    value={toolSearch}
                    onChange={e => setToolSearch(e.target.value)}
                    placeholder="ค้นหาเครื่องมือ (เช่น รวมไฟล์, ลายน้ำ, รหัสผ่าน)..."
                    aria-label="ค้นหาเครื่องมือในคลังทั้งหมด"
                    className="w-full pl-10 pr-9 py-2.5 text-xs md:text-sm bg-white text-slate-900 rounded-xl border border-slate-200/90 shadow-sm placeholder:text-slate-400 focus:outline-none focus:border-indigo-400 focus:ring-4 focus:ring-indigo-500/10 transition-all"
                  />
                  {toolSearch && (
                    <button
                      type="button"
                      onClick={() => setToolSearch('')}
                      aria-label="ล้างคำค้นหา"
                      className="absolute right-3 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
                    >
                      <X size={15} aria-hidden="true" />
                    </button>
                  )}
                </div>
              </div>

              {hubCategory === 'all' && !toolSearch && favoriteTools.length > 0 && (
                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3.5">
                  {TOOL_CATALOG.filter(t => favoriteTools.includes(t.id)).map(tool => {
                    return (
                      <div
                        key={`fav_${tool.id}`}
                        onClick={() => switchTool(tool.id)}
                        className="group relative bg-white rounded-2xl p-4 border border-slate-200/90 hover:border-slate-300 shadow-2xs hover:shadow-md transition-all duration-150 cursor-pointer flex items-center gap-3.5"
                      >
                        <ToolIcon toolId={tool.id} size={40} className="group-hover:scale-105 transition-transform duration-150" />
                        <div className="min-w-0 flex-1">
                          <div className="flex items-center justify-between gap-1">
                            <h3 className="text-[15px] font-bold text-slate-900 truncate">{tool.name}</h3>
                            <button
                              type="button"
                              onClick={e => toggleFavorite(tool.id, e)}
                              title="ถอนปักหมุด"
                              aria-label={`ถอนปักหมุด ${tool.name}`}
                              className="text-amber-400 hover:text-amber-500 p-1 cursor-pointer shrink-0"
                            >
                              <Star size={14} className="fill-amber-400" aria-hidden="true" />
                            </button>
                          </div>
                          <p className="text-xs text-slate-500 truncate mt-0.5">{tool.description}</p>
                        </div>
                      </div>
                    );
                  })}
                </div>
              )}
            </div>

            {/* Categorized Bento Tool Grids */}
            {hubFilteredTools.length === 0 ? (
              <div className="bg-white rounded-2xl border border-slate-200/90 py-14 px-6 text-center space-y-2.5">
                <p className="text-sm font-bold text-slate-700">ไม่พบเครื่องมือที่ตรงกับคำค้นหา</p>
                <p className="text-xs text-slate-500">ลองเปลี่ยนคำค้นหาหรือเลือกหมวดหมู่ &ldquo;ทั้งหมด&rdquo;</p>
                <button
                  type="button"
                  onClick={() => {
                    setToolSearch('');
                    setHubCategory('all');
                  }}
                  className="mt-2 inline-flex items-center gap-1.5 px-4 py-2 rounded-full bg-[#1E3A8A] text-white text-xs font-bold hover:bg-indigo-800 transition-colors cursor-pointer"
                >
                  แสดงเครื่องมือทั้งหมด
                </button>
              </div>
            ) : hubCategory === 'all' ? (
              <div className="space-y-7">
                {TOOL_CATEGORIES.map(cat => {
                  const catTools = hubFilteredTools.filter(t => t.category === cat.id);
                  if (catTools.length === 0) return null;

                  return (
                    <section key={cat.id} className="space-y-4">
                      <div className="pt-1">
                        <h2 className="font-heading text-xl sm:text-2xl font-bold tracking-tight text-slate-900">
                          {cat.label}
                        </h2>
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
                        {catTools.map(tool => {
                          const palette = THEME_PALETTES[tool.theme];
                          const isFav = favoriteTools.includes(tool.id);
                          const isCurrent = activeTool === tool.id;
                          return (
                            <div
                              key={tool.id}
                              onClick={() => switchTool(tool.id)}
                              className={`group relative bg-white rounded-2xl p-5 sm:p-6 border transition-all duration-200 cursor-pointer flex flex-col hover:-translate-y-0.5 hover:shadow-md ${
                                isCurrent
                                  ? `${palette.border} ring-2 ring-offset-1 ring-indigo-500/30 shadow-sm`
                                  : 'border-slate-200/90 hover:border-slate-300 shadow-2xs'
                              }`}
                            >
                              <div className="flex items-start justify-between gap-2 mb-4">
                                <ToolIcon
                                  toolId={tool.id}
                                  size={48}
                                  className="group-hover:scale-105 transition-transform duration-150"
                                />
                                <button
                                  type="button"
                                  onClick={e => toggleFavorite(tool.id, e)}
                                  title={isFav ? 'ถอนจากรายการโปรด' : 'ปักหมุดเป็นรายการโปรด'}
                                  aria-label={isFav ? `ถอน ${tool.name} จากรายการโปรด` : `ปักหมุด ${tool.name} เป็นรายการโปรด`}
                                  className={`p-1.5 rounded-lg transition-all cursor-pointer ${
                                    isFav
                                      ? 'text-amber-400 bg-amber-50/80'
                                      : 'text-slate-300 opacity-0 group-hover:opacity-100 hover:text-amber-400 hover:bg-slate-50'
                                  }`}
                                >
                                  <Star size={15} className={isFav ? 'fill-amber-400' : ''} aria-hidden="true" />
                                </button>
                              </div>

                              <h3 className="text-lg sm:text-[19px] font-bold text-slate-900 leading-snug mb-1.5 group-hover:text-slate-950 transition-colors">
                                {tool.name}
                              </h3>
                              <p className="text-[13px] text-slate-500 line-clamp-2 leading-relaxed">
                                {tool.description}
                              </p>
                            </div>
                          );
                        })}
                      </div>
                    </section>
                  );
                })}
              </div>
            ) : (
              /* Filtered Hub Grid (Single Category or Favorites) */
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
                {hubFilteredTools.map(tool => {
                  const isFav = favoriteTools.includes(tool.id);
                  return (
                    <div
                      key={tool.id}
                      onClick={() => switchTool(tool.id)}
                      className="group relative bg-white rounded-2xl p-5 sm:p-6 border border-slate-200/90 hover:border-slate-300 shadow-2xs hover:shadow-md hover:-translate-y-0.5 transition-all duration-200 cursor-pointer flex flex-col"
                    >
                      <div className="flex items-start justify-between gap-2 mb-4">
                        <ToolIcon
                          toolId={tool.id}
                          size={48}
                          className="group-hover:scale-105 transition-transform duration-150"
                        />
                        <button
                          type="button"
                          onClick={e => toggleFavorite(tool.id, e)}
                          title={isFav ? 'ถอนจากรายการโปรด' : 'ปักหมุดเป็นรายการโปรด'}
                          aria-label={`ปักหมุด ${tool.name}`}
                          className={`p-1.5 rounded-lg transition-all cursor-pointer ${
                            isFav
                              ? 'text-amber-400 bg-amber-50/80'
                              : 'text-slate-300 opacity-0 group-hover:opacity-100 hover:text-amber-400 hover:bg-slate-50'
                          }`}
                        >
                          <Star size={15} className={isFav ? 'fill-amber-400' : ''} aria-hidden="true" />
                        </button>
                      </div>
                      <h3 className="text-lg sm:text-[19px] font-bold text-slate-900 leading-snug mb-1.5">
                        {tool.name}
                      </h3>
                      <p className="text-[13px] text-slate-500 line-clamp-2 leading-relaxed">
                        {tool.description}
                      </p>
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        </div>
      ) : (
        /* ============================================================================
         * VIEW MODE 2: BRIGHT, COLOR-ADAPTIVE 2-PANE STUDIO WORKSPACE
         * ============================================================================ */
        <div className="flex-1 min-h-0 w-full flex flex-col md:flex-row overflow-y-auto md:overflow-hidden border-t border-slate-200/90 bg-white">
          {/* PANE 1: CENTER COLOR-ADAPTIVE WORKSPACE CANVAS */}
          <main className="shrink-0 md:shrink md:flex-1 flex flex-col min-w-0 md:min-h-0 bg-[#F8FAFC] md:overflow-hidden">
            {/* Vibrant Color-Adaptive Header Strip with Back Button (Zero Clip on Narrow Windows) */}
            <header className={`px-3 sm:px-5 py-2.5 sm:py-3 bg-gradient-to-r ${activeTheme.headerBg} border-b border-slate-200/80 flex flex-wrap sm:flex-nowrap items-center justify-between gap-2 sm:gap-3 shrink-0`}>
              <div className="flex items-center gap-2.5 min-w-0 flex-1">
                <button
                  type="button"
                  onClick={() => goToHub()}
                  className="flex items-center gap-1.5 px-2.5 py-1.5 rounded-xl bg-white/90 hover:bg-white border border-slate-200/90 text-slate-700 hover:text-slate-900 text-xs font-bold shadow-2xs transition-all cursor-pointer shrink-0"
                  title="ย้อนกลับไปคลังเครื่องมือ PDF ทั้งหมด"
                >
                  <ArrowLeft size={14} className="text-slate-600" aria-hidden="true" />
                  <span>ย้อนกลับ</span>
                </button>

                <ToolIcon toolId={activeTool} size={38} />
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-2 min-w-0">
                    <h1 className="font-extrabold text-sm sm:text-base text-slate-900 truncate">
                      {files.length > 0 ? currentToolMeta.name : currentToolMeta.title}
                    </h1>
                    <span className={`hidden sm:inline-block shrink-0 text-[10px] font-mono font-bold px-2 py-0.5 rounded-full border ${activeTheme.pill}`}>
                      {currentToolMeta.enName}
                    </span>
                  </div>
                  {files.length === 0 && (
                    <p className="text-xs text-slate-600 mt-0.5 line-clamp-1">
                      {currentToolMeta.description}
                    </p>
                  )}
                </div>
              </div>

              {/* Active File Controls in Header when file is loaded */}
              {files.length > 0 && (
                <div className="flex items-center gap-2 shrink-0">
                  {activeTool !== 'merge' && activeTool !== 'img_to_pdf' && (
                    <div className="hidden 2xl:flex items-center gap-2 px-3 py-1.5 bg-white border border-slate-200 rounded-xl text-xs shadow-2xs">
                      <FileText size={14} className={activeTheme.text} aria-hidden="true" />
                      <span className="font-bold text-slate-800 truncate max-w-[160px]" title={files[0].name}>
                        {files[0].name}
                      </span>
                      <span className="text-slate-400 font-mono text-[11px]">
                        {formatFileSize(files[0].size)}
                      </span>
                      {numPages !== null && (
                        <span className={`font-mono text-[11px] font-bold px-1.5 py-0.2 rounded-md border ${activeTheme.pill}`}>
                          {numPages} หน้า
                        </span>
                      )}
                    </div>
                  )}

                  {activeTool === 'merge' || activeTool === 'img_to_pdf' ? (
                    <label className={`cursor-pointer text-xs px-3.5 py-2 rounded-xl font-bold flex items-center gap-1.5 transition-all ${activeTheme.btn}`}>
                      <Plus size={14} aria-hidden="true" />
                      <span>{activeTool === 'img_to_pdf' ? 'เพิ่มรูปภาพ' : 'เพิ่มไฟล์ PDF'}</span>
                      <input
                        type="file"
                        className="hidden"
                        accept={
                          activeTool === 'img_to_pdf'
                            ? 'image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp'
                            : '.pdf'
                        }
                        multiple
                        onChange={handleAddMoreFiles}
                      />
                    </label>
                  ) : (
                    <label className="cursor-pointer text-xs px-3 py-2 bg-white border border-slate-200 hover:border-slate-300 text-slate-700 rounded-xl font-bold flex items-center gap-1.5 transition-colors shadow-2xs">
                      <FolderOpen size={14} aria-hidden="true" />
                      <span>เปลี่ยนไฟล์</span>
                      <input
                        type="file"
                        className="hidden"
                        accept={getAcceptedFileTypes(activeTool)}
                        onChange={handleFileChange}
                      />
                    </label>
                  )}

                  <button
                    type="button"
                    onClick={() => {
                      loadedOrganizeFilesRef.current = [];
                      setFiles([]);
                      setMergeAddSlotIndex(null);
                      setOrganizeAddSlotIndex(null);
                      setOrganizeDocPages([]);
                      setOrganizeHistory({ past: [], present: [], future: [] });
                      setCompareFile2(null);
                      setCompareResult(null);
                      setImgCompressResult(null);
                    }}
                    className="text-xs px-3 py-2 bg-white border border-slate-200 hover:border-rose-300 hover:bg-rose-50 hover:text-rose-600 text-slate-600 rounded-xl font-bold flex items-center gap-1 transition-colors cursor-pointer shadow-2xs"
                  >
                    <Trash2 size={14} aria-hidden="true" />
                    <span className="hidden sm:inline">ล้างไฟล์</span>
                  </button>
                </div>
              )}
            </header>

            {/* Center Scrollable Desk */}
            <div
              onDragOver={handleDragOver}
              onDragEnter={handleDragEnter}
              onDragLeave={handleDragLeave}
              onDrop={handleDrop}
              className="md:flex-1 md:overflow-y-auto p-4 sm:p-5 md:p-7 flex flex-col md:min-h-0"
            >
              {files.length === 0 && !isGeneratorTool ? (
                /* UNIFIED SOFT PASTEL PURPLE UPLOAD SCREEN */
                <div className="flex-1 flex flex-col min-h-[280px] sm:min-h-[320px] md:min-h-0 max-w-4xl w-full mx-auto">
                  <label
                    className={`group relative flex-1 min-h-[260px] flex flex-col items-center justify-center text-center rounded-3xl border-2 border-dashed transition-all duration-200 cursor-pointer p-6 sm:p-8 shadow-xs ${
                      isDragging
                        ? 'border-purple-400 bg-purple-100/70 scale-[1.01] shadow-md'
                        : 'bg-purple-50/45 border-purple-200/90 hover:bg-purple-50/80 hover:border-purple-300 hover:shadow-md'
                    }`}
                  >
                    {/* Soft Pastel Lavender Halo + Icon Badge */}
                    <div className="w-20 h-20 rounded-3xl bg-purple-100/75 border border-purple-200/80 flex items-center justify-center mb-5 group-hover:scale-105 transition-transform">
                      <div className="w-13 h-13 rounded-2xl bg-gradient-to-br from-purple-300 to-violet-400 text-white shadow-sm shadow-purple-200/80 flex items-center justify-center">
                        <UploadCloud size={26} aria-hidden="true" />
                      </div>
                    </div>

                    <h2 className="text-base md:text-lg font-extrabold text-slate-900 mb-1.5">
                      {isDragging
                        ? 'วางไฟล์ลงที่นี่เพื่อเริ่มทำงานทันที!'
                        : isMergeFilesMode
                        ? 'เลือกไฟล์ PDF ที่ต้องการรวมเป็นไฟล์เดียว (เลือกได้หลายไฟล์)'
                        : isMergePagesMode
                        ? 'เลือกไฟล์ PDF ที่ต้องการรวมและจัดเรียงเป็นหน้า (เลือกได้หลายไฟล์)'
                        : currentToolMeta.uploadLabel}
                    </h2>

                    <p className="text-xs md:text-sm text-slate-500 mb-6 max-w-md leading-relaxed">
                      {isMergeFilesMode
                        ? 'รองรับไฟล์ PDF หลายไฟล์พร้อมกัน • ลากสลับลำดับทั้งไฟล์ได้อิสระ'
                        : isMergePagesMode
                        ? 'แสดงภาพตัวอย่างทุกหน้าจากทุกไฟล์ • ลากสลับ ลบ หมุน หรือแทรกแต่ละหน้าได้อย่างอิสระ'
                        : currentToolMeta.uploadSubtext}
                    </p>

                    <div className="inline-flex items-center gap-2 px-6 py-3 rounded-2xl text-xs md:text-sm font-bold transition-all bg-gradient-to-r from-purple-400 to-violet-400 hover:from-purple-500 hover:to-violet-500 text-white shadow-sm shadow-purple-200/80">
                      <FolderOpen size={17} aria-hidden="true" />
                      <span>เลือกไฟล์จากคอมพิวเตอร์</span>
                    </div>

                    <div className="mt-6 flex flex-wrap items-center justify-center gap-2 text-[11px] font-medium">
                      <span className="px-2.5 py-1 rounded-full bg-purple-50/90 text-purple-700 border border-purple-200/70">
                        {activeTool === 'word_to_pdf'
                          ? 'รองรับ Microsoft Word (.DOCX)'
                          : activeTool === 'excel_to_pdf'
                          ? 'รองรับ Excel (.XLSX, .CSV)'
                          : activeTool === 'excel_clean'
                          ? 'รองรับ Excel (.XLSX, .XLSM)'
                          : activeTool === 'ppt_to_pdf'
                          ? 'รองรับ PowerPoint (.PPTX)'
                          : activeTool === 'scan_enhance' || activeTool === 'ocr_pdf'
                          ? 'รองรับไฟล์ .PDF และรูปภาพ PNG, JPG'
                          : activeTool === 'repair'
                          ? 'รองรับไฟล์ .PDF และ Excel (.XLSX)'
                          : currentToolMeta.acceptsImages
                          ? 'รองรับ PNG, JPG, WEBP'
                          : 'รองรับไฟล์มาตรฐาน .PDF'}
                      </span>
                      <span className="px-2.5 py-1 rounded-full bg-purple-100/60 text-purple-700 border border-purple-200/70">
                        ลากและวางไฟล์ลงในกรอบนี้ได้ทันที
                      </span>
                    </div>

                    <input
                      type="file"
                      className="hidden"
                      accept={getAcceptedFileTypes(activeTool)}
                      multiple={activeTool === 'merge' || activeTool === 'img_to_pdf' || activeTool === 'compare_pdf'}
                      onChange={handleFileChange}
                    />
                  </label>
                </div>
              ) : isGeneratorTool ? (
                /* INTERACTIVE GENERATOR WORKSPACES (Zero-Server / Live Creation) */
                <div className="w-full max-w-5xl mx-auto space-y-6">
                  {/* CASE G1: Quotation Maker — แบบฟอร์มใบเสนอราคา (โทนสีฟ้า) */}
                  {activeTool === 'quotation_maker' && (
                    <QuotationForm value={quoteData} onChange={setQuoteData} onBuildPdf={buildQuotePdf} onDownloadPdf={downloadQuotePdf} />
                  )}

                  {/* CASE G3: Business Document Templates 18-Catalog Grid */}
                  {activeTool === 'doc_templates' && (
                    <div className="bg-white border border-slate-200/90 rounded-3xl p-6 md:p-8 shadow-sm space-y-6">
                      <div className="flex flex-wrap items-center justify-between gap-3 pb-4 border-b border-slate-100">
                        <div>
                          <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-teal-50 text-teal-800 text-xs font-bold border border-teal-200 mb-1.5">
                            <Briefcase size={13} className="text-teal-600" />
                            <span>คลังแม่แบบเอกสารธุรกิจมาตรฐาน 17 รูปแบบ</span>
                          </div>
                          <p className="text-xs text-slate-500">เลือกเทมเพลตที่ต้องการเพื่อพิมพ์นำไปใช้งานหรือจัดทำสัญญาได้ทันที</p>
                        </div>
                        <span className="text-xs font-mono font-bold px-2.5 py-1 rounded-lg bg-slate-100 text-slate-600">
                          17 Templates
                        </span>
                      </div>

                      {/* 17 Templates Grid */}
                      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
                        {[
                          { id: 'power_of_attorney', title: 'หนังสือมอบอำนาจ', en: 'Power of Attorney', cat: 'กฎหมาย' },
                          { id: 'employment_contract', title: 'สัญญาจ้างงานมาตรฐาน', en: 'Employment Contract', cat: 'บุคคล' },
                          { id: 'salary_cert', title: 'หนังสือรับรองเงินเดือน', en: 'Salary Certificate', cat: 'การเงิน' },
                          { id: 'rent_contract', title: 'สัญญาเช่าอาคารและสถานที่', en: 'Rental Agreement', cat: 'อสังหาฯ' },
                          { id: 'receipt_voucher', title: 'ใบเสร็จรับเงิน / ใบสำคัญรับ', en: 'Receipt Voucher', cat: 'บัญชี' },
                          { id: 'vat_pp30', title: 'แบบภาษีมูลค่าเพิ่ม (ภ.พ. 30)', en: 'VAT Form P.P.30', cat: 'ภาษี' },
                          { id: 'service_agreement', title: 'สัญญาจ้างบริการและที่ปรึกษา', en: 'Service Agreement', cat: 'ธุรกิจ' },
                          { id: 'mou_agreement', title: 'บันทึกข้อตกลงความร่วมมือ', en: 'MOU Agreement', cat: 'พันธมิตร' },
                          { id: 'pdpa_consent', title: 'หนังสือยินยอมข้อมูลส่วนบุคคล', en: 'PDPA Consent', cat: 'กฎหมาย' },
                          { id: 'termination_notice', title: 'หนังสือบอกเลิกสัญญา', en: 'Termination Notice', cat: 'สัญญา' },
                          { id: 'billing_note', title: 'ใบแจ้งหนี้ / ใบวางบิล', en: 'Billing Note', cat: 'ลูกหนี้' },
                          { id: 'temp_receipt', title: 'ใบเสร็จรับเงินชั่วคราว', en: 'Temporary Receipt', cat: 'การเงิน' },
                          { id: 'payment_voucher', title: 'ใบสำคัญจ่ายเงิน', en: 'Payment Voucher', cat: 'รายจ่าย' },
                          { id: 'settlement_contract', title: 'สัญญาประนีประนอมยอมความ', en: 'Settlement Agreement', cat: 'ข้อพิพาท' },
                          { id: 'leave_request', title: 'แบบฟอร์มขอลาหยุดงาน', en: 'Leave Request Form', cat: 'บุคคล' },
                          { id: 'loan_agreement', title: 'สัญญากู้ยืมเงินเพื่อเป็นหลักฐาน', en: 'Loan Agreement', cat: 'สินเชื่อ' },
                          { id: 'work_experience_cert', title: 'หนังสือรับรองการผ่านงาน', en: 'Certificate of Employment', cat: 'บุคคล' },
                        ].map(tpl => {
                          const isSelected = selectedTemplate === tpl.id;
                          return (
                            <button
                              key={tpl.id}
                              type="button"
                              onClick={() => setSelectedTemplate(tpl.id)}
                              className={`p-3.5 rounded-2xl border text-left transition-all cursor-pointer ${
                                isSelected
                                  ? 'bg-teal-50 border-teal-500 shadow-xs ring-2 ring-teal-500/20'
                                  : 'bg-slate-50/70 border-slate-200 hover:bg-white hover:border-slate-300'
                              }`}
                            >
                              <div className="flex items-center justify-between gap-2 mb-1">
                                <span className={`text-[10px] font-bold px-2 py-0.5 rounded-md ${isSelected ? 'bg-teal-600 text-white' : 'bg-slate-200 text-slate-700'}`}>
                                  {tpl.cat}
                                </span>
                                {isSelected && <Check size={14} className="text-teal-600" />}
                              </div>
                              <div className="text-xs font-bold text-slate-900 truncate">{tpl.title}</div>
                              <div className="text-[11px] text-slate-400 font-mono truncate">{tpl.en}</div>
                            </button>
                          );
                        })}
                      </div>

                      {selectedTemplate === 'billing_note' && (
                        <BillingNoteForm value={billingData} onChange={setBillingData} header={billingHeader} onHeaderChange={setBillingHeader} />
                      )}

                      {selectedTemplate === 'receipt_voucher' && (
                        <ReceiptForm kind={receiptKind} onKindChange={changeReceiptKind} copy={receiptCopy} onCopyChange={setReceiptCopy}
                          value={receiptData} onChange={setReceiptData} />
                      )}

                      {EDITABLE_FORMAL_TEMPLATES.has(selectedTemplate) && formalSpecFor(selectedTemplate) && (
                        <FormalDocEditor key={selectedTemplate} spec={formalSpecFor(selectedTemplate)!} base={FORMAL_SPECS[selectedTemplate]} clausesOnly={CLAUSES_ONLY_TEMPLATES.has(selectedTemplate)}
                          onChange={sp => changeFormalSpec(selectedTemplate, sp)} onReset={() => resetFormalSpec(selectedTemplate)} />
                      )}

                      {selectedTemplate === 'employment_contract' && (
                        <ContractClausesEditor title="สัญญาจ้างแรงงาน" clauses={employClauses} onChange={setEmployClauses}
                          onReset={() => setEmployClauses([...DEFAULT_EMPLOYMENT_CLAUSES])} />
                      )}

                      {selectedTemplate === 'rent_contract' && (
                        <ContractClausesEditor title="สัญญาเช่าอาคารและสถานที่" clauses={rentClauses} onChange={setRentClauses}
                          onReset={() => setRentClauses([...DEFAULT_RENT_CLAUSES])} />
                      )}

                      <button
                        type="button"
                        data-testid="template-preview"
                        onClick={openTemplatePreview}
                        disabled={templatePreviewBusy}
                        className="w-full font-bold text-sm py-3.5 px-6 rounded-2xl bg-gradient-to-r from-teal-600 to-emerald-600 hover:from-teal-700 hover:to-emerald-700 disabled:opacity-60 text-white shadow-md flex items-center justify-center gap-2 cursor-pointer"
                      >
                        {templatePreviewBusy ? (
                          <>
                            <RefreshCw size={17} className="animate-spin" />
                            <span>กำลังสร้างตัวอย่าง...</span>
                          </>
                        ) : (
                          <>
                            <Eye size={17} />
                            <span>ดูตัวอย่างเอกสาร</span>
                          </>
                        )}
                      </button>
                      {templatePreview && (
                        <PdfPreviewModal
                          bytes={templatePreview.bytes}
                          title="ตัวอย่างเอกสารจากแม่แบบ"
                          fileName={templatePreview.fileName}
                          accentClass="from-teal-600 to-emerald-600 hover:from-teal-700 hover:to-emerald-700"
                          closeLabel="ปิด"
                          onClose={closeTemplatePreview}
                          onDownload={() => {
                            downloadTemplatePdf(templatePreview.bytes, templatePreview.tpl, templatePreview.fileName);
                            closeTemplatePreview();
                          }}
                        />
                      )}
                    </div>
                  )}

                  {/* CASE G4: QR Code Studio */}
                  {activeTool === 'qr_generator' && (
                    <div className="bg-white border border-slate-200/90 rounded-3xl p-6 md:p-8 shadow-sm max-w-2xl mx-auto text-center space-y-5">
                      <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-violet-50 text-violet-800 text-xs font-bold border border-violet-200">
                        <QrCode size={14} className="text-violet-600" />
                        <span>สตูดิโอสร้าง QR Code มาตรฐาน (ลิงก์ • พร้อมเพย์ EMVCo • Wi-Fi)</span>
                      </div>

                      {/* Mode Selector Tabs */}
                      <div className="grid grid-cols-3 gap-1.5 p-1 bg-slate-100 rounded-2xl border border-slate-200/80">
                        {([
                          { id: 'text', label: 'ลิงก์ / ข้อความ' },
                          { id: 'promptpay', label: 'พร้อมเพย์ (PromptPay)' },
                          { id: 'wifi', label: 'Wi-Fi' },
                        ] as const).map(tab => (
                          <button
                            key={tab.id}
                            type="button"
                            onClick={() => setQrMode(tab.id)}
                            className={`py-2 px-3 rounded-xl text-xs font-bold transition-all cursor-pointer ${
                              qrMode === tab.id
                                ? 'bg-white text-violet-700 shadow-sm border border-violet-200/70'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            {tab.label}
                          </button>
                        ))}
                      </div>

                      {/* Pure White High-Contrast QR Preview Box (easy to scan directly from screen) */}
                      <div className="w-64 h-64 mx-auto bg-white border-2 border-slate-200 rounded-2xl flex items-center justify-center p-2 shadow-sm">
                        {qrResolved.payload && liveQrSvg ? (
                          <img src={liveQrSvg} alt="QR Code Preview" className="w-full h-full object-contain" />
                        ) : (
                          <div className="flex flex-col items-center justify-center gap-2 px-4 text-slate-400">
                            <QrCode size={44} className="opacity-35" />
                            <span className="text-xs font-medium leading-relaxed">
                              {qrMode === 'promptpay'
                                ? 'กรอกเลขพร้อมเพย์ด้านล่างเพื่อสร้าง QR ชำระเงิน'
                                : qrMode === 'wifi'
                                ? 'กรอกชื่อเครือข่าย Wi-Fi ด้านล่าง'
                                : 'กรอกข้อความหรือ URL ด้านล่าง'}
                            </span>
                          </div>
                        )}
                      </div>

                      {/* Live Status Badge */}
                      {qrMode === 'promptpay' && qrResolved.payload && (
                        <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 text-xs font-semibold">
                          <CheckCircle2 size={14} className="text-emerald-600 shrink-0" />
                          <span>มาตรฐาน Thai QR Payment • {qrResolved.promptPayLabel}</span>
                        </div>
                      )}
                      {qrResolved.error && (
                        <div className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 text-xs font-medium text-left">
                          <AlertTriangle size={14} className="text-amber-600 shrink-0" />
                          <span>{qrResolved.error}</span>
                        </div>
                      )}

                      {/* Mode-Specific Form */}
                      {qrMode === 'text' && (
                        <div className="text-left space-y-2">
                          <label className="block text-xs font-bold text-slate-700">ข้อความหรือ URL สำหรับสร้าง QR Code</label>
                          <input
                            type="text"
                            value={qrInputText}
                            onChange={e => setQrInputText(e.target.value)}
                            placeholder="https://..."
                            className="w-full px-3.5 py-2.5 border border-slate-300 rounded-xl text-xs font-mono font-medium focus:outline-none focus:border-violet-500"
                          />
                          {qrResolved.detectedPromptPay && (
                            <div className="p-3 rounded-xl bg-amber-50 border border-amber-200 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs text-amber-900">
                              <span>
                                ตรวจพบลิงก์ <b>promptpay.io</b> — ลิงก์นี้สแกนด้วยแอปธนาคารโดยตรงไม่ได้ ต้องสร้างเป็นรหัส EMVCo มาตรฐานพร้อมเพย์
                              </span>
                              <button
                                type="button"
                                onClick={() => {
                                  setQrPromptPayId(qrResolved.detectedPromptPay!.id);
                                  setQrPromptPayAmount(qrResolved.detectedPromptPay!.amount);
                                  setQrMode('promptpay');
                                }}
                                className="px-3 py-1.5 rounded-lg bg-amber-600 hover:bg-amber-700 text-white font-bold whitespace-nowrap cursor-pointer shrink-0"
                              >
                                แปลงเป็น QR พร้อมเพย์จริง
                              </button>
                            </div>
                          )}
                        </div>
                      )}

                      {qrMode === 'promptpay' && (
                        <div className="text-left space-y-3 bg-sky-50/60 border border-sky-200/80 rounded-2xl p-4">
                          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 items-end">
                            <div>
                              <label className="block text-xs font-bold text-slate-700 mb-1">
                                เลขพร้อมเพย์
                              </label>
                              <input
                                type="text"
                                inputMode="numeric"
                                value={qrPromptPayId}
                                onChange={e => setQrPromptPayId(e.target.value)}
                                placeholder="เช่น 081-234-5678 หรือเลข 13 หลัก"
                                className="w-full px-3.5 py-2.5 bg-white border border-slate-300 rounded-xl text-xs font-mono font-semibold focus:outline-none focus:border-sky-500"
                              />
                            </div>
                            <div>
                              <label className="block text-xs font-bold text-slate-700 mb-1">
                                จำนวนเงิน (บาท) <span className="font-normal text-slate-400">— ไม่บังคับ</span>
                              </label>
                              <input
                                type="text"
                                inputMode="decimal"
                                value={qrPromptPayAmount}
                                onChange={e => setQrPromptPayAmount(e.target.value)}
                                placeholder="เว้นว่าง = ให้ผู้โอนกรอกเอง"
                                className="w-full px-3.5 py-2.5 bg-white border border-slate-300 rounded-xl text-xs font-mono font-semibold focus:outline-none focus:border-sky-500"
                              />
                            </div>
                          </div>
                          <p className="text-[11px] text-slate-500 leading-relaxed">
                            รองรับเบอร์มือถือ 10 หลัก (ขึ้นต้นด้วย 0), เลขประจำตัวผู้เสียภาษี/บัตรประชาชน 13 หลัก หรือ e-Wallet 15 หลัก สร้างรหัส EMVCo + CRC16 มาตรฐานธนาคารแห่งประเทศไทย (สแกนได้กับทุกแอปธนาคารไทย)
                          </p>
                        </div>
                      )}

                      {qrMode === 'wifi' && (
                        <div className="text-left space-y-3 bg-slate-50 border border-slate-200/80 rounded-2xl p-4">
                          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 items-end">
                            <div>
                              <label className="block text-xs font-bold text-slate-700 mb-1">ชื่อเครือข่าย Wi-Fi (SSID)</label>
                              <input
                                type="text"
                                value={qrWifiSsid}
                                onChange={e => setQrWifiSsid(e.target.value)}
                                placeholder="เช่น Office_5G"
                                className="w-full px-3.5 py-2.5 bg-white border border-slate-300 rounded-xl text-xs font-medium focus:outline-none focus:border-violet-500"
                              />
                            </div>
                            <div>
                              <label className="block text-xs font-bold text-slate-700 mb-1">ความปลอดภัย</label>
                              <select
                                value={qrWifiSecurity}
                                onChange={e => setQrWifiSecurity(e.target.value as 'WPA' | 'WEP' | 'nopass')}
                                className="w-full px-3.5 py-2.5 bg-white border border-slate-300 rounded-xl text-xs font-bold focus:outline-none focus:border-violet-500"
                              >
                                <option value="WPA">WPA / WPA2 / WPA3</option>
                                <option value="WEP">WEP</option>
                                <option value="nopass">ไม่มีรหัสผ่าน (Open)</option>
                              </select>
                            </div>
                          </div>
                          {qrWifiSecurity !== 'nopass' && (
                            <div>
                              <label className="block text-xs font-bold text-slate-700 mb-1">รหัสผ่าน Wi-Fi</label>
                              <input
                                type="text"
                                value={qrWifiPassword}
                                onChange={e => setQrWifiPassword(e.target.value)}
                                placeholder="รหัสผ่านเครือข่าย"
                                className="w-full px-3.5 py-2.5 bg-white border border-slate-300 rounded-xl text-xs font-mono focus:outline-none focus:border-violet-500"
                              />
                            </div>
                          )}
                        </div>
                      )}

                      {/* Export Buttons: PNG, SVG, PDF */}
                      <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5 pt-1">
                        <button
                          type="button"
                          onClick={handleGenerate}
                          disabled={isProcessing || !qrResolved.payload}
                          className="font-bold text-xs py-3 px-4 rounded-xl bg-violet-600 hover:bg-violet-700 disabled:opacity-50 disabled:cursor-not-allowed text-white shadow-sm flex items-center justify-center gap-2 cursor-pointer"
                        >
                          <Download size={15} />
                          <span>ดาวน์โหลด PNG</span>
                        </button>
                        <button
                          type="button"
                          disabled={isProcessing || !qrResolved.payload}
                          onClick={async () => {
                            if (!qrResolved.payload) return;
                            const qrUrl = await generateQrCodeSvg(qrResolved.payload);
                            const svgStr = decodeURIComponent(qrUrl.replace('data:image/svg+xml;utf8,', ''));
                            downloadBlob(new Blob([svgStr], { type: 'image/svg+xml' }), `${qrResolved.fileStem}.svg`);
                          }}
                          className="font-bold text-xs py-3 px-4 rounded-xl bg-violet-50 hover:bg-violet-100 disabled:opacity-50 disabled:cursor-not-allowed text-violet-800 border border-violet-200 flex items-center justify-center gap-2 cursor-pointer"
                        >
                          <Download size={15} />
                          <span>ดาวน์โหลด SVG</span>
                        </button>
                        <button
                          type="button"
                          disabled={isProcessing || !qrResolved.payload}
                          onClick={async () => {
                            if (!qrResolved.payload) return;
                            const bytes = await generateQrVoucherPdf(
                              qrResolved.payload,
                              qrResolved.pdfHeading,
                              qrResolved.pdfSubtitle
                            );
                            downloadBlob(new Blob([bytes as any], { type: 'application/pdf' }), `${qrResolved.fileStem}.pdf`);
                          }}
                          className="font-bold text-xs py-3 px-4 rounded-xl bg-slate-100 hover:bg-slate-200 disabled:opacity-50 disabled:cursor-not-allowed text-slate-700 border border-slate-300 flex items-center justify-center gap-2 cursor-pointer"
                        >
                          <FileText size={15} />
                          <span>ส่งออก PDF (A4)</span>
                        </button>
                      </div>
                    </div>
                  )}

                  {/* CASE G5: Barcode Studio */}
                  {activeTool === 'barcode_generator' && (
                    <div className="bg-white border border-slate-200/90 rounded-3xl p-6 md:p-8 shadow-sm max-w-2xl mx-auto text-center space-y-6">
                      <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-amber-50 text-amber-800 text-xs font-bold border border-amber-200">
                        <Barcode size={14} className="text-amber-600" />
                        <span>สร้าง Barcode มาตรฐานสินค้าและคลัง (Pure Vector SVG)</span>
                      </div>

                      <div className="h-44 mx-auto bg-slate-50 border-2 border-dashed border-amber-300 rounded-2xl flex flex-col items-center justify-center p-4 shadow-inner">
                        {liveBarcodeSvg ? (
                          <div dangerouslySetInnerHTML={{ __html: liveBarcodeSvg }} className="max-w-full overflow-hidden" />
                        ) : (
                          <span className="text-xs text-slate-400 font-mono">กำลังประมวลผลบาร์โค้ด...</span>
                        )}
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 text-left">
                        <div>
                          <label className="block text-xs font-bold text-slate-700 mb-1">รหัสบาร์โค้ด (Barcode Value)</label>
                          <input
                            type="text"
                            value={barcodeInputText}
                            onChange={e => setBarcodeInputText(e.target.value)}
                            className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono font-bold"
                          />
                        </div>
                        <div>
                          <label className="block text-xs font-bold text-slate-700 mb-1">มาตรฐานบาร์โค้ด</label>
                          <select
                            value={barcodeFormat}
                            onChange={e => setBarcodeFormat(e.target.value)}
                            className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold"
                          >
                            <option value="CODE128">CODE 128 (ตัวอักษรและตัวเลข)</option>
                            <option value="EAN13">EAN-13 (สินค้าปลีก 13 หลัก)</option>
                            <option value="CODE39">CODE 39 (มาตรฐานอุตสาหกรรม)</option>
                          </select>
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-3 pt-2">
                        <button
                          type="button"
                          onClick={handleGenerate}
                          disabled={isProcessing}
                          className="font-bold text-xs py-3 px-4 rounded-xl bg-amber-600 hover:bg-amber-700 text-white shadow-sm flex items-center justify-center gap-2 cursor-pointer"
                        >
                          <Download size={15} />
                          <span>ดาวน์โหลด SVG บาร์โค้ด</span>
                        </button>
                        <button
                          type="button"
                          onClick={async () => {
                            const bytes = await generateBarcodePdf(barcodeInputText || 'QS20261120001', barcodeFormat);
                            downloadBlob(new Blob([bytes as any], { type: 'application/pdf' }), `barcode_${barcodeInputText || 'code'}.pdf`);
                          }}
                          className="font-bold text-xs py-3 px-4 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-300 flex items-center justify-center gap-2 cursor-pointer"
                        >
                          <FileText size={15} />
                          <span>พิมพ์ลงกระดาษ A4</span>
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                /* LOADED DOCUMENT CANVAS (Visual Preview Cards on #EEF1F6 Soft Desk) */
                <div className={`w-full ${activeTool === 'compare_pdf' && compareResult ? 'max-w-7xl' : 'max-w-5xl'} mx-auto space-y-5`}>
                  {/* CASE 1: Merge PDF Visual Thumbnail Card Gallery — โหมดรวมเป็นไฟล์ PDF */}
                  {isMergeFilesMode && (
                    <div className="bg-[#f5f4f9] border border-purple-200/70 rounded-3xl p-5 md:p-6">
                      <div className="flex flex-wrap items-center justify-between gap-3 mb-5 pb-3.5 border-b border-purple-200/50">
                        <div className="flex items-center gap-2.5 flex-wrap">
                          <span className="text-xs md:text-sm font-extrabold text-slate-800">
                            พรีวิวลำดับไฟล์ PDF ที่จะนำมารวมกัน ({files.length} ไฟล์)
                          </span>
                          <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full border border-purple-200 bg-purple-50 text-purple-700 flex items-center gap-1">
                            <Move size={12} />
                            <span>ลากการ์ดเพื่อสลับลำดับได้ทันที</span>
                          </span>
                        </div>
                        <div className="flex items-center gap-2">
                          <button
                            type="button"
                            onClick={() => sortFilesAlphabetically(true)}
                            title="เรียงตามชื่อไฟล์ ก-ฮ / A-Z"
                            className="inline-flex items-center gap-1.5 px-3 py-1.5 bg-white hover:bg-purple-50 text-slate-700 border border-purple-200/80 rounded-xl text-xs font-semibold shadow-2xs transition-all cursor-pointer"
                          >
                            <ArrowUpDown size={13} className="text-purple-500" />
                            <span>เรียงตามชื่อ A-Z</span>
                          </button>
                          <span className="text-xs text-slate-400">|</span>
                          <span className="text-xs text-slate-500">
                            คลิกลากการ์ดสลับที่ หรือกด + เพื่อเพิ่มไฟล์
                          </span>
                        </div>
                      </div>

                      {(() => {
                        const fileKeys = getStableFileKeys(files);
                        const addIdx = getEffectiveMergeAddIndex(files.length, mergeAddSlotIndex);
                        const slots: MergeSlot[] = files.map((_, idx) => ({ kind: 'file', fileIdx: idx }));
                        slots.splice(addIdx, 0, { kind: 'add' });
                        return (
                          <>
                            <div ref={mergeGridRef} className="pdf-merge-grid">
                              {slots.map((slot) =>
                                slot.kind === 'add' ? (
                                  <div
                                    key="__merge_add_card__"
                                    role="button"
                                    tabIndex={0}
                                    onClick={() => {
                                      if (!mergeJustDraggedRef.current) mergeAddInputRef.current?.click();
                                    }}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter' || e.key === ' ') {
                                        e.preventDefault();
                                        mergeAddInputRef.current?.click();
                                      }
                                    }}
                                    className="pdf-merge-item pdf-add-card sortable-file-card group w-[198px] h-[244px] bg-white/75 hover:bg-white rounded-lg p-4 border-2 border-dashed border-purple-300/80 hover:border-purple-400 transition-colors duration-200 flex flex-col items-center justify-center cursor-pointer select-none"
                                  >
                                    <div className="w-14 h-14 rounded-2xl bg-purple-50 text-purple-500 border border-purple-200 flex items-center justify-center mb-3 group-hover:scale-105 transition-transform">
                                      <Plus size={24} aria-hidden="true" />
                                    </div>
                                    <span className="text-xs font-extrabold text-slate-800">เพิ่มไฟล์ PDF</span>
                                    <span className="text-[11px] text-slate-400 mt-1 text-center">คลิกเพิ่ม หรือลากย้ายตำแหน่งได้</span>
                                  </div>
                                ) : (
                                  <PdfFileThumbnailCard
                                    key={fileKeys[slot.fileIdx]}
                                    file={files[slot.fileIdx]}
                                    index={slot.fileIdx}
                                    total={files.length}
                                    rotation={fileRotations[slot.fileIdx] || 0}
                                    onRotate={rotateSingleFile}
                                    onDelete={deleteFileItem}
                                    onZoom={(f, p, title) => setZoomTarget({ file: f, pageNumber: p, title })}
                                  />
                                )
                              )}
                            </div>
                            <input
                              ref={mergeAddInputRef}
                              type="file"
                              className="hidden"
                              accept=".pdf"
                              multiple
                              onChange={handleAddMoreFiles}
                            />
                          </>
                        );
                      })()}
                    </div>
                  )}

                  {/* CASE 2: Images to PDF Visual Card Grid */}
                  {activeTool === 'img_to_pdf' && (
                    <div className="bg-[#f5f4f9] border border-purple-200/70 rounded-3xl p-5 md:p-6">
                      <div className="flex flex-wrap items-center justify-between gap-3 mb-5 pb-3.5 border-b border-purple-200/50">
                        <span className="text-xs md:text-sm font-extrabold text-slate-800">
                          พรีวิวลำดับรูปภาพที่จะแปลงเป็นหน้า PDF ({files.length} ภาพ)
                        </span>
                        <span className={`text-[11px] font-mono font-bold px-2.5 py-0.5 rounded-full border ${activeTheme.pill}`}>
                          {imgPageSize === 'fit_a4' ? 'ขนาดกระดาษ A4' : 'ขนาดตามภาพจริง'}
                        </span>
                      </div>
                      <div ref={imagesGridRef} className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-4 gap-5">
                        {(() => {
                          const imgKeys = getStableFileKeys(files);
                          return files.map((file, idx) => (
                            <ImagePreviewItem
                              key={imgKeys[idx]}
                              file={file}
                              index={idx}
                              total={files.length}
                              onDelete={deleteFileItem}
                            />
                          ));
                        })()}

                        {/* Add More Images Card */}
                        <label className="no-drag group bg-white/75 hover:bg-white rounded-2xl p-5 border-2 border-dashed border-purple-300/80 hover:border-purple-400 transition-all duration-200 flex flex-col items-center justify-center min-h-[276px] cursor-pointer shadow-2xs hover:shadow-md">
                          <div className="w-14 h-14 rounded-2xl bg-purple-50 text-purple-500 border border-purple-200 flex items-center justify-center mb-3 group-hover:scale-105 transition-transform">
                            <Plus size={24} aria-hidden="true" />
                          </div>
                          <span className="text-xs font-extrabold text-slate-800">เพิ่มรูปภาพต่อท้าย</span>
                          <span className="text-[11px] text-slate-400 mt-1 text-center">PNG, JPG, WEBP</span>
                          <input
                            type="file"
                            className="hidden"
                            accept="image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp"
                            multiple
                            onChange={handleAddMoreFiles}
                          />
                        </label>
                      </div>
                    </div>
                  )}

                  {/* CASE 3: Unlock PDF Encrypted File Sheet (Before Unlocking) */}
                  {activeTool === 'unlock' && !unlockedPreviewFile && (
                    <div className="max-w-md mx-auto my-8 bg-white border border-indigo-200 rounded-3xl p-8 text-center shadow-sm">
                      <div className={`w-14 h-14 rounded-2xl ${activeTheme.iconBox} flex items-center justify-center mx-auto mb-4`}>
                        <KeyRound size={24} aria-hidden="true" />
                      </div>
                      <h3 className="text-sm font-extrabold text-slate-900 truncate" title={files[0].name}>
                        {files[0].name}
                      </h3>
                      
                      <div className="mt-1 mb-5 flex flex-col items-center gap-1.5">
                        <span className="text-xs font-mono text-slate-500">
                          {formatFileSize(files[0].size)}
                        </span>
                        {isCheckingUnlockEncryption ? (
                          <span className="inline-flex items-center gap-1.5 text-xs text-slate-500 font-medium">
                            <RefreshCw size={12} className="animate-spin" /> กำลังตรวจสอบสถานะการเข้ารหัส...
                          </span>
                        ) : unlockEncryptionInfo?.status === 'not_encrypted' ? (
                          <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 text-xs font-bold border border-emerald-200">
                            <CheckCircle2 size={13} className="text-emerald-600" />
                            <span>ไฟล์ปกติ (ไม่ได้เข้ารหัสผ่าน)</span>
                          </div>
                        ) : (
                          <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-amber-100 text-amber-800 text-xs font-bold border border-amber-200">
                            <Lock size={13} className="text-amber-600" />
                            <span>ไฟล์เข้ารหัสผ่านไว้ (User Password Required)</span>
                          </div>
                        )}
                      </div>

                      <div className="text-left space-y-3">
                        {unlockEncryptionInfo?.status === 'not_encrypted' ? (
                          <div className="p-4 bg-emerald-50 rounded-2xl border border-emerald-200 text-xs text-emerald-900 space-y-1">
                            <div className="font-extrabold flex items-center gap-1.5">
                              <CheckCircle2 size={15} className="text-emerald-600" />
                              <span>เอกสารนี้ไม่มีการใส่รหัสผ่าน</span>
                            </div>
                            <p className="text-[11px] text-emerald-700 leading-relaxed">
                              คุณสามารถกดปุ่มด้านล่างเพื่อเปิดดูพรีวิวทุกหน้า และดาวน์โหลดสำเนาเอกสารได้ทันทีโดยไม่ต้องระบุรหัสผ่าน
                            </p>
                          </div>
                        ) : (
                          <>
                            <label htmlFor="unlock-center-pw" className="block text-xs font-bold text-slate-700">
                              กรอกรหัสผ่านเพื่อปลดล็อคไฟล์
                            </label>
                            <div className="relative">
                              <input
                                id="unlock-center-pw"
                                type={unlockShowPassword ? 'text' : 'password'}
                                value={unlockPassword}
                                onChange={e => {
                                  setUnlockPassword(e.target.value);
                                  if (unlockStatus?.startsWith('❌')) setUnlockStatus(null);
                                }}
                                onKeyDown={e => {
                                  if (e.key === 'Enter' && files.length > 0 && unlockPassword && !isProcessing) {
                                    e.preventDefault();
                                    handleGenerate();
                                  }
                                }}
                                placeholder="พิมพ์รหัสผ่านของไฟล์ PDF ที่นี่..."
                                className="w-full border border-indigo-200 rounded-xl p-3 pr-10 text-xs bg-slate-50 focus:bg-white focus:outline-none focus:border-indigo-500 font-medium"
                              />
                              <button
                                type="button"
                                onClick={() => setUnlockShowPassword(!unlockShowPassword)}
                                aria-label={unlockShowPassword ? 'ซ่อนรหัสผ่าน' : 'แสดงรหัสผ่าน'}
                                className="absolute right-3 top-3 text-slate-400 hover:text-slate-700 cursor-pointer"
                              >
                                {unlockShowPassword ? <EyeOff size={16} aria-hidden="true" /> : <Eye size={16} aria-hidden="true" />}
                              </button>
                            </div>
                          </>
                        )}

                        {unlockStatus && (
                          <div
                            className={`p-3 rounded-xl border text-[11px] font-bold flex items-start gap-2 ${
                              unlockStatus.startsWith('✅')
                                ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                                : unlockStatus.startsWith('❌')
                                  ? 'bg-rose-50 border-rose-200 text-rose-700'
                                  : 'bg-teal-50 border-teal-200 text-teal-700'
                            }`}
                          >
                            <span className="leading-relaxed">{unlockStatus}</span>
                          </div>
                        )}

                        <button
                          type="button"
                          onClick={handleGenerate}
                          disabled={
                            isProcessing ||
                            (unlockEncryptionInfo?.status !== 'not_encrypted' && !unlockPassword)
                          }
                          className={`w-full font-bold text-xs py-3.5 px-4 rounded-2xl flex items-center justify-center gap-2 transition-all cursor-pointer ${
                            isProcessing || (unlockEncryptionInfo?.status !== 'not_encrypted' && !unlockPassword)
                              ? 'bg-slate-200 text-slate-400 cursor-not-allowed shadow-none'
                              : activeTheme.btn
                          }`}
                        >
                          {isProcessing ? (
                            <>
                              <RefreshCw size={16} className="animate-spin" aria-hidden="true" />
                              <span>กำลังเปิดเอกสาร...</span>
                            </>
                          ) : unlockEncryptionInfo?.status === 'not_encrypted' ? (
                            <>
                              <Unlock size={16} aria-hidden="true" />
                              <span>เปิดดูและดาวน์โหลดเอกสาร</span>
                            </>
                          ) : (
                            <>
                              <Unlock size={16} aria-hidden="true" />
                              <span>ปลดล็อคและแสดงพรีวิวทันที</span>
                            </>
                          )}
                        </button>
                      </div>
                    </div>
                  )}

                  {/* CASE 3.5: File Repair & Recovery Inspection Card (activeTool === 'repair') */}
                  {activeTool === 'repair' && (
                    <div className="max-w-2xl mx-auto my-6 bg-white border border-teal-200/90 rounded-3xl p-6 md:p-8 shadow-sm">
                      <div className="flex items-center gap-4 mb-6 pb-4 border-b border-slate-100">
                        <div className={`w-14 h-14 rounded-2xl ${activeTheme.iconBox} flex items-center justify-center shrink-0`}>
                          <Wrench size={26} aria-hidden="true" />
                        </div>
                        <div className="min-w-0 flex-1">
                          <h3 className="text-base font-extrabold text-slate-900 truncate" title={files[0].name}>
                            {files[0].name}
                          </h3>
                          <div className="flex items-center gap-2 mt-1 flex-wrap">
                            <span className="text-xs font-mono font-bold text-slate-500">
                              ขนาด: {formatFileSize(files[0].size)}
                            </span>
                            <span className="text-slate-300">•</span>
                            <span className="text-xs font-bold text-teal-700 bg-teal-50 px-2.5 py-0.5 rounded-full border border-teal-200">
                              {files[0].name.toLowerCase().endsWith('.xlsx') || files[0].name.toLowerCase().endsWith('.xlsm') ? 'ไฟล์ Excel Spreadsheet' : 'ไฟล์เอกสาร PDF'}
                            </span>
                          </div>
                        </div>
                      </div>

                      {/* Diagnostic Status Box */}
                      {isDiagnosing ? (
                        <div className="p-6 rounded-2xl bg-slate-50 border border-slate-200 text-center my-4">
                          <RefreshCw size={24} className="animate-spin text-teal-600 mx-auto mb-2" />
                          <p className="text-sm font-bold text-slate-800">กำลังวิเคราะห์โครงสร้างไบต์และตรวจสอบความเสียหาย...</p>
                          <p className="text-xs text-slate-500 mt-1">กำลังสแกนหา Header, XML แผ่นงาน, และตารางดัชนี</p>
                        </div>
                      ) : repairDiagnosis ? (
                        <div className="space-y-4">
                          <div
                            className={`p-4 rounded-2xl border flex items-start gap-3 ${
                              repairDiagnosis.canRepair
                                ? 'bg-emerald-50/90 border-emerald-200 text-emerald-900'
                                : repairDiagnosis.isZeroFill
                                  ? 'bg-rose-50/90 border-rose-200 text-rose-900'
                                  : 'bg-amber-50/90 border-amber-200 text-amber-900'
                            }`}
                          >
                            <div className="shrink-0 mt-0.5">
                              {repairDiagnosis.canRepair ? (
                                <CheckCircle2 size={20} className="text-emerald-600" />
                              ) : repairDiagnosis.isZeroFill ? (
                                <AlertTriangle size={20} className="text-rose-600" />
                              ) : (
                                <Info size={20} className="text-amber-600" />
                              )}
                            </div>
                            <div className="flex-1 min-w-0">
                              <h4 className="text-sm font-extrabold mb-1">{repairDiagnosis.diagnosisTitle}</h4>
                              <ul className="text-xs space-y-1.5 opacity-90">
                                {repairDiagnosis.diagnosisDetails.map((detail, idx) => (
                                  <li key={idx} className="flex items-start gap-1.5">
                                    <span className="opacity-60">•</span>
                                    <span>{detail}</span>
                                  </li>
                                ))}
                              </ul>
                            </div>
                          </div>

                          {/* Stats Pill if repaired */}
                          {repairDiagnosis.canRepair && repairDiagnosis.repairedStats && (
                            <div className="grid grid-cols-2 gap-3 py-1">
                              {repairDiagnosis.repairedStats.sheetsCount !== undefined && (
                                <div className="p-3 bg-teal-50/60 border border-teal-100 rounded-xl text-center">
                                  <div className="text-lg font-black text-teal-800">{repairDiagnosis.repairedStats.sheetsCount}</div>
                                  <div className="text-[11px] font-bold text-teal-600">แผ่นงานที่กู้ได้ (Sheets)</div>
                                </div>
                              )}
                              {repairDiagnosis.repairedStats.pagesCount !== undefined && (
                                <div className="p-3 bg-indigo-50/60 border border-indigo-100 rounded-xl text-center">
                                  <div className="text-lg font-black text-indigo-800">{repairDiagnosis.repairedStats.pagesCount}</div>
                                  <div className="text-[11px] font-bold text-indigo-600">หน้าที่กู้ได้ (Pages)</div>
                                </div>
                              )}
                              {repairDiagnosis.repairedStats.recoveredBytes !== undefined && (
                                <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl text-center">
                                  <div className="text-lg font-black text-slate-800">{formatFileSize(repairDiagnosis.repairedStats.recoveredBytes)}</div>
                                  <div className="text-[11px] font-bold text-slate-500">ขนาดไฟล์ใหม่</div>
                                </div>
                              )}
                            </div>
                          )}

                          {/* Action Button inside card */}
                          {repairDiagnosis.canRepair && (
                            <button
                              type="button"
                              onClick={handleGenerate}
                              disabled={isProcessing}
                              className={`w-full font-bold text-xs py-3.5 px-4 rounded-2xl flex items-center justify-center gap-2 transition-all cursor-pointer shadow-sm ${activeTheme.btn}`}
                            >
                              <Download size={16} aria-hidden="true" />
                              <span>ดาวน์โหลดไฟล์ที่กู้คืน ({repairDiagnosis.repairedFileName})</span>
                            </button>
                          )}

                          {/* Deep Scan (Carve & Deep Byte Inspection) Module */}
                          <div className="mt-5 pt-5 border-t border-slate-100">
                            <div className="bg-gradient-to-br from-slate-900 to-slate-800 text-white rounded-2xl p-4 sm:p-5 shadow-sm">
                              <div className="flex items-start justify-between gap-3 mb-3">
                                <div className="flex items-center gap-2.5">
                                  <div className="w-8 h-8 rounded-xl bg-teal-500/20 text-teal-400 flex items-center justify-center shrink-0 border border-teal-500/30">
                                    <Search size={16} aria-hidden="true" />
                                  </div>
                                  <div>
                                    <h5 className="text-xs font-extrabold text-white flex items-center gap-1.5">
                                      <span>ระบบ Deep Scan (สแกนละเอียด 100% ทุกซอกทุกมุม)</span>
                                      <span className="text-[10px] bg-teal-500/30 text-teal-300 px-2 py-0.5 rounded-full border border-teal-500/40">
                                        Carving Engine
                                      </span>
                                    </h5>
                                    <p className="text-[11px] text-slate-300 mt-0.5">
                                      สแกนทะลุทุกไบต์ของไฟล์ เผื่อมีบางช่วงที่รอดจากการเป็น 0x00 เพื่อดึงเศษข้อมูลที่หลงเหลือและแกะโครงสร้างไฟล์
                                    </p>
                                  </div>
                                </div>
                              </div>

                              {/* Progress bar during Deep Scan */}
                              {isDeepScanning && (
                                <div className="space-y-2.5 py-3">
                                  <div className="flex items-center justify-between text-xs">
                                    <span className="text-teal-300 flex items-center gap-2 font-bold">
                                      <RefreshCw size={14} className="animate-spin text-teal-400" />
                                      <span>กำลังสแกนโครงสร้างไบต์ทีละบล็อก (512 KB)...</span>
                                    </span>
                                    <span className="font-mono font-extrabold text-teal-400 text-sm">
                                      {deepScanProgress}%
                                    </span>
                                  </div>
                                  <div className="w-full bg-slate-700/80 rounded-full h-2.5 overflow-hidden border border-slate-600">
                                    <div
                                      className="bg-gradient-to-r from-teal-400 to-emerald-400 h-2.5 rounded-full transition-all duration-150 ease-out shadow-sm"
                                      style={{ width: `${deepScanProgress}%` }}
                                    />
                                  </div>
                                  <p className="text-[10px] text-slate-400 text-right">
                                    กำลังสแกนข้อมูลขนาด {files[0].size > 0 ? (files[0].size / (1024 * 1024)).toFixed(2) : 0} MB ({files[0].size.toLocaleString()} ไบต์)...
                                  </p>
                                </div>
                              )}

                              {/* Trigger Button when not scanning */}
                              {!isDeepScanning && !deepScanResult && (
                                <button
                                  type="button"
                                  onClick={handleStartDeepScan}
                                  className="w-full mt-2 font-bold text-xs py-3.5 px-4 rounded-xl bg-gradient-to-r from-teal-500 to-emerald-600 hover:from-teal-400 hover:to-emerald-500 text-white shadow-md transition-all flex items-center justify-center gap-2 cursor-pointer active:scale-[0.99]"
                                >
                                  <Search size={15} />
                                  <span>เริ่มระบบ Deep Scan (สแกนละเอียด 100% ทุกซอกทุกมุม)</span>
                                </button>
                              )}

                              {/* Deep Scan Result Display */}
                              {deepScanResult && !isDeepScanning && (
                                <div className="space-y-3 mt-3">
                                  <div
                                    className={`p-3 rounded-xl border flex items-start gap-2.5 ${
                                      deepScanResult.canSalvage
                                        ? 'bg-emerald-950/70 border-emerald-500/50 text-emerald-200'
                                        : deepScanResult.totalNonZeroBytes === 0
                                          ? 'bg-rose-950/70 border-rose-500/50 text-rose-200'
                                          : 'bg-amber-950/70 border-amber-500/50 text-amber-200'
                                    }`}
                                  >
                                    <div className="shrink-0 mt-0.5">
                                      {deepScanResult.canSalvage ? (
                                        <CheckCircle2 size={16} className="text-emerald-400" />
                                      ) : deepScanResult.totalNonZeroBytes === 0 ? (
                                        <AlertTriangle size={16} className="text-rose-400" />
                                      ) : (
                                        <Info size={16} className="text-amber-400" />
                                      )}
                                    </div>
                                    <div className="flex-1 min-w-0">
                                      <p className="text-xs font-bold">{deepScanResult.summaryTitle}</p>
                                    </div>
                                  </div>

                                  {/* Stats 4-Grid */}
                                  <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-center text-xs">
                                    <div className="bg-slate-800/90 border border-slate-700/80 rounded-xl p-2.5">
                                      <div className="text-[10px] text-slate-400">สัดส่วนข้อมูลจริง</div>
                                      <div className="font-mono font-bold text-teal-400 mt-0.5">
                                        {deepScanResult.nonZeroRatio.toFixed(2)}%
                                      </div>
                                    </div>
                                    <div className="bg-slate-800/90 border border-slate-700/80 rounded-xl p-2.5">
                                      <div className="text-[10px] text-slate-400">ข้อมูลที่ไม่ใช่ 0</div>
                                      <div className="font-mono font-bold text-slate-200 mt-0.5">
                                        {formatFileSize(deepScanResult.totalNonZeroBytes)}
                                      </div>
                                    </div>
                                    <div className="bg-slate-800/90 border border-slate-700/80 rounded-xl p-2.5">
                                      <div className="text-[10px] text-slate-400">ZIP Headers (PK)</div>
                                      <div className="font-mono font-bold text-amber-400 mt-0.5">
                                        {deepScanResult.foundPkHeaders} จุด
                                      </div>
                                    </div>
                                    <div className="bg-slate-800/90 border border-slate-700/80 rounded-xl p-2.5">
                                      <div className="text-[10px] text-slate-400">เศษแท็ก XML</div>
                                      <div className="font-mono font-bold text-indigo-300 mt-0.5">
                                        {deepScanResult.foundXmlFragments} จุด
                                      </div>
                                    </div>
                                  </div>

                                  {/* Technical Console Output */}
                                  <div className="bg-black/60 rounded-xl p-3 border border-slate-700/80 font-mono text-[10px] text-emerald-400 max-h-40 overflow-y-auto space-y-1">
                                    {deepScanResult.technicalLogs.map((log, lIdx) => (
                                      <div key={lIdx} className="leading-relaxed flex items-start gap-1.5">
                                        <span className="text-slate-500 shrink-0">&gt;</span>
                                        <span className="text-slate-300">{log}</span>
                                      </div>
                                    ))}
                                  </div>

                                  {/* Salvaged Download Button */}
                                  {deepScanResult.canSalvage && deepScanResult.salvagedBlob && (
                                    <button
                                      type="button"
                                      onClick={handleGenerate}
                                      className="w-full font-bold text-xs py-3.5 px-4 rounded-xl bg-gradient-to-r from-emerald-500 to-teal-500 hover:from-emerald-400 hover:to-teal-400 text-white shadow-md transition-all flex items-center justify-center gap-2 cursor-pointer"
                                    >
                                      <Download size={15} />
                                      <span>ดาวน์โหลดข้อมูลที่กู้ได้ ({deepScanResult.salvagedFileName})</span>
                                    </button>
                                  )}

                                  {/* Re-scan button */}
                                  <button
                                    type="button"
                                    onClick={handleStartDeepScan}
                                    className="w-full text-center text-[11px] text-slate-400 hover:text-slate-200 transition-colors py-1 cursor-pointer"
                                  >
                                    🔄 ทำการสแกน Deep Scan ใหม่อีกครั้ง
                                  </button>
                                </div>
                              )}
                            </div>
                          </div>
                        </div>
                      ) : null}
                    </div>
                  )}

                  {/* CASE 3.5: Organize / Merge By Page Visual Workspace — โหมดรวมเป็นหน้า PDF */}
                  {isMergePagesMode && (
                    <div className="bg-[#f5f4f9] border border-purple-200/70 rounded-3xl p-5 md:p-6">
                      {/* Top Action Bar for Organize PDF */}
                      <div className="flex flex-wrap items-center justify-between gap-3 mb-5 pb-3.5 border-b border-purple-200/50">
                        <div className="flex items-center gap-2.5 flex-wrap">
                          <span className="text-xs md:text-sm font-extrabold text-slate-900 flex items-center gap-2">
                            <Layers size={17} className="text-purple-500" />
                            <span>จัดเรียงและแทรกหน้าเอกสาร ({organizeDocPages.length} หน้า)</span>
                          </span>
                          <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-purple-50 text-purple-700 border border-purple-200 flex items-center gap-1">
                            <GripVertical size={12} />
                            <span>ลากการ์ดเพื่อสลับตำแหน่งได้อย่างอิสระ</span>
                          </span>
                        </div>

                        <div className="flex flex-wrap items-center gap-2">
                          {/* Undo Button */}
                          <button
                            id="organize-undo-btn"
                            type="button"
                            onClick={handleUndoOrganize}
                            disabled={organizeHistory.past.length === 0}
                            title="ย้อนกลับการกระทำล่าสุด (Undo)"
                            className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed text-slate-700 rounded-xl font-bold flex items-center gap-1.5 transition-colors cursor-pointer shadow-2xs"
                          >
                            <Undo2 size={13} /> ย้อนกลับ
                          </button>

                          {/* Redo Button */}
                          <button
                            id="organize-redo-btn"
                            type="button"
                            onClick={handleRedoOrganize}
                            disabled={organizeHistory.future.length === 0}
                            title="ทำซ้ำการกระทำที่ยกเลิก (Redo)"
                            className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 disabled:opacity-40 disabled:cursor-not-allowed text-slate-700 rounded-xl font-bold flex items-center gap-1.5 transition-colors cursor-pointer shadow-2xs"
                          >
                            <Redo2 size={13} /> ทำซ้ำ
                          </button>

                          {/* Reverse Order */}
                          <button
                            type="button"
                            onClick={reverseOrganizePages}
                            title="กลับด้านลำดับหน้าจากหลังมาหน้า"
                            className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-700 rounded-xl font-bold flex items-center gap-1 transition-colors cursor-pointer shadow-2xs"
                          >
                            <ArrowUpDown size={12} /> สลับกลับหลัง
                          </button>

                          {/* Reset Order */}
                          <button
                            type="button"
                            onClick={resetOrganizePages}
                            title="รีเซ็ตกลับไปเป็นลำดับแรกสุด"
                            className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-600 rounded-xl font-bold transition-colors cursor-pointer shadow-2xs"
                          >
                            รีเซ็ต
                          </button>

                          {/* Insert Page Button (เปิดเลือกหลายไฟล์ได้ทันทีเหมือนรวมเป็นไฟล์) */}
                          <button
                            type="button"
                            disabled={isAddingOrganizeFiles}
                            onClick={() =>
                              openOrganizeDirectPicker(
                                getEffectiveMergeAddIndex(organizeDocPages.length, organizeAddSlotIndex)
                              )
                            }
                            className="text-xs px-3.5 py-1.5 bg-gradient-to-r from-purple-400 to-violet-400 hover:from-purple-500 hover:to-violet-500 disabled:opacity-60 text-white rounded-xl font-bold flex items-center gap-1.5 transition-colors cursor-pointer shadow-xs"
                          >
                            {isAddingOrganizeFiles ? (
                              <>
                                <RefreshCw size={13} className="animate-spin" /> กำลังเพิ่ม...
                              </>
                            ) : (
                              <>
                                <Plus size={14} /> แทรกหน้าใหม่
                              </>
                            )}
                          </button>
                        </div>
                      </div>

                      {/* Organize Page Grid */}
                      {isInitializingOrganize ? (
                        <div className="text-slate-500 text-xs py-16 flex items-center justify-center gap-2 font-bold">
                          <RefreshCw size={18} className="animate-spin text-purple-500" />
                          <span>กำลังอ่านไฟล์และสร้างภาพพรีวิวหน้าเอกสาร...</span>
                        </div>
                      ) : organizeDocPages.length === 0 ? (
                        <div className="text-slate-400 text-xs py-16 text-center font-bold">
                          ไม่พบหน้าเอกสาร กรุณาเลือกไฟล์ PDF หรือกดปุ่มแทรกหน้าใหม่
                        </div>
                      ) : (
                        (() => {
                          const addIdx = getEffectiveMergeAddIndex(organizeDocPages.length, organizeAddSlotIndex);
                          const slots: OrganizeSlot[] = organizeDocPages.map((_, idx) => ({ kind: 'page', pageIdx: idx }));
                          slots.splice(addIdx, 0, { kind: 'add' });
                          return (
                            <div ref={organizeGridRef} className="organize-grid-container grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4 sm:gap-5 w-full">
                              {slots.map((slot) => {
                                if (slot.kind === 'add') {
                                  return (
                                    <div
                                      key="__organize_add_card__"
                                      role="button"
                                      tabIndex={0}
                                      onClick={() => {
                                        if (organizeJustDraggedRef.current || isAddingOrganizeFiles) return;
                                        openOrganizeDirectPicker(addIdx);
                                      }}
                                      onKeyDown={(e) => {
                                        if (e.key === 'Enter' || e.key === ' ') {
                                          e.preventDefault();
                                          if (!isAddingOrganizeFiles) openOrganizeDirectPicker(addIdx);
                                        }
                                      }}
                                      className="pdf-organize-item organize-add-card group bg-white/75 hover:bg-white rounded-2xl p-5 border-2 border-dashed border-purple-300/80 hover:border-purple-400 transition-colors duration-200 flex flex-col items-center justify-center min-h-[276px] cursor-pointer select-none shadow-2xs hover:shadow-md"
                                    >
                                      <div className="w-14 h-14 rounded-2xl bg-purple-50 text-purple-500 border border-purple-200 flex items-center justify-center mb-3 group-hover:scale-105 transition-transform">
                                        {isAddingOrganizeFiles ? (
                                          <RefreshCw size={22} className="animate-spin" aria-hidden="true" />
                                        ) : (
                                          <Plus size={24} aria-hidden="true" />
                                        )}
                                      </div>
                                      <span className="text-xs font-extrabold text-slate-800">
                                        {isAddingOrganizeFiles ? 'กำลังเพิ่มหน้า...' : 'เพิ่มไฟล์ / แทรกหน้า'}
                                      </span>
                                      <span className="text-[11px] text-slate-400 mt-1 text-center">คลิกเลือกหลายไฟล์ หรือลากย้ายตำแหน่งได้</span>
                                    </div>
                                  );
                                }
                                const slotIndex = slot.pageIdx;
                                const pageItem = organizeDocPages[slotIndex];
                                return (
                                  <div
                                    key={pageItem.id}
                                    data-page-id={pageItem.id}
                                    className="pdf-organize-item sortable-page-card group relative transition-colors duration-200 bg-white rounded-2xl p-4 sm:p-5 flex flex-col items-center select-none border border-white hover:border-purple-300 shadow-[0_2px_12px_rgba(15,23,42,0.06)] hover:shadow-[0_8px_24px_rgba(168,85,247,0.16)] cursor-grab active:cursor-grabbing"
                                  >
                                    {/* Header: Sequence Badge & Action Buttons */}
                                    <div className="w-full flex items-center justify-between mb-2.5">
                                      <div className="flex items-center gap-1.5">
                                        <span
                                          className="live-slot-badge inline-flex items-center justify-center font-mono font-extrabold text-xs px-2.5 py-0.5 rounded-lg bg-purple-400 text-white shadow-xs"
                                          title={`ลำดับที่ ${slotIndex + 1} ในไฟล์ส่งออก`}
                                        >
                                          <span className="hidden">#{slotIndex + 1}</span>
                                        </span>
                                        <span className="text-slate-400 group-hover:text-purple-500 transition-colors" title="ลากเพื่อย้ายตำแหน่ง">
                                          <GripVertical size={14} />
                                        </span>
                                      </div>

                                      {/* Action Controls */}
                                      <div className="flex items-center gap-1 no-drag">
                                        {/* Rotate 90 deg */}
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            rotateOrganizePage(pageItem.id, 90);
                                          }}
                                          title="หมุน 90° ตามเข็ม"
                                          className="p-1 rounded-lg hover:bg-purple-50 text-slate-400 hover:text-purple-600 cursor-pointer"
                                        >
                                          <RotateCw size={13} />
                                        </button>

                                        {/* Zoom High-Res Preview */}
                                        <button
                                          type="button"
                                          data-testid={`zoom-btn-${slotIndex}`}
                                          onClick={e => {
                                            e.stopPropagation();
                                            handleZoomOrganizePage(pageItem);
                                          }}
                                          title="ดูภาพขยายหน้านี้"
                                          aria-label={`ดูภาพขยายหน้านี้ ลำดับที่ ${slotIndex + 1}`}
                                          className="p-1 rounded-lg bg-slate-100 hover:bg-purple-100 text-slate-600 hover:text-purple-700 transition-colors cursor-pointer"
                                        >
                                          <ZoomIn size={13} />
                                        </button>

                                        {/* Insert After (เลือกหลายไฟล์แทรกต่อจากหน้านี้ทันที) */}
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            openOrganizeDirectPicker(slotIndex + 1);
                                          }}
                                          title="แทรกไฟล์ PDF/รูปภาพต่อจากหน้านี้"
                                          className="p-1 rounded-lg bg-slate-100 hover:bg-purple-100 text-slate-600 hover:text-purple-700 transition-colors cursor-pointer"
                                        >
                                          <Plus size={13} />
                                        </button>

                                        {/* Replace */}
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            setInsertModalState({
                                              isOpen: true,
                                              mode: 'replace',
                                              targetSlot: slotIndex,
                                            });
                                          }}
                                          title="แทนที่หน้านี้ด้วยไฟล์ใหม่"
                                          className="p-1 rounded-lg bg-slate-100 hover:bg-amber-100 text-slate-600 hover:text-amber-700 transition-colors cursor-pointer"
                                        >
                                          <RefreshCw size={13} />
                                        </button>

                                        {/* Delete */}
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            deleteOrganizePage(pageItem.id);
                                          }}
                                          title="ลบหน้านี้ออก"
                                          className="p-1 rounded-lg bg-slate-100 hover:bg-rose-100 text-slate-400 hover:text-rose-600 transition-colors cursor-pointer"
                                        >
                                          <Trash2 size={13} />
                                        </button>
                                      </div>
                                    </div>

                                    {/* Thumbnail Canvas / Image with Click-to-Zoom */}
                                    <div
                                      onClick={e => {
                                        e.stopPropagation();
                                        if (!organizeJustDraggedRef.current) handleZoomOrganizePage(pageItem);
                                      }}
                                      title="คลิกเพื่อดูภาพขยาย"
                                      className="w-[140px] h-[196px] bg-white shadow-[0_2px_10px_rgba(0,0,0,0.10)] border border-slate-200/80 flex items-center justify-center overflow-hidden relative cursor-pointer shrink-0 rounded-sm group/thumb"
                                    >
                                      {pageItem.thumbnailUrl ? (
                                        <img
                                          src={pageItem.thumbnailUrl}
                                          alt={pageItem.label}
                                          className="w-full h-full object-contain pointer-events-none select-none"
                                          style={{
                                            transform: `rotate(${pageItem.rotationDelta}deg)`,
                                            transition: 'transform 0.2s ease-out',
                                          }}
                                        />
                                      ) : (
                                        <div className="flex flex-col items-center justify-center text-slate-400 gap-1 text-[11px] pointer-events-none">
                                          <FileText size={24} />
                                          <span>หน้า {pageItem.sourcePageIndex + 1}</span>
                                        </div>
                                      )}

                                      {/* Hover Zoom Overlay Badge */}
                                      <div className="absolute inset-0 bg-slate-900/20 opacity-0 group-hover/thumb:opacity-100 flex items-center justify-center transition-opacity duration-150 pointer-events-none">
                                        <div className="px-2.5 py-1.5 rounded-xl bg-white/95 text-sky-700 shadow-md backdrop-blur-xs flex items-center gap-1.5 font-bold text-xs">
                                          <ZoomIn size={14} />
                                          <span>ขยายดู</span>
                                        </div>
                                      </div>
                                    </div>

                                    {/* Footer / Description */}
                                    <div className="mt-3 text-center w-full px-1">
                                      <p className="text-xs font-bold text-purple-800">
                                        ลำดับที่ #{slotIndex + 1}
                                      </p>
                                      <p className="text-[10px] font-medium text-slate-500 mt-0.5 truncate" title={pageItem.label}>
                                        {pageItem.label}
                                      </p>
                                      {pageItem.type !== 'original' && (
                                        <span className="inline-block mt-1 text-[9px] font-bold px-1.5 py-0.5 rounded bg-emerald-50 text-emerald-700 border border-emerald-200">
                                          {pageItem.type === 'inserted_image' ? 'ภาพแทรก' : 'PDF แทรก'}
                                        </span>
                                      )}
                                    </div>
                                  </div>
                                );
                              })}
                            </div>
                          );
                        })()
                      )}
                      <input
                        ref={organizeAddInputRef}
                        type="file"
                        className="hidden"
                        accept=".pdf,application/pdf,image/png,image/jpeg,image/webp,.png,.jpg,.jpeg,.webp"
                        multiple
                        onChange={handleOrganizeDirectAddFiles}
                      />
                    </div>
                  )}

                  {/* CASE 3.6: Single Image Preview Card (compress_images, or image uploaded to scan_enhance / ocr_pdf) */}
                  {activeTool !== 'img_to_pdf' && isImageFile(files[0]) && (
                    <div className="bg-white border border-slate-200/90 rounded-3xl p-6 md:p-8 shadow-sm max-w-2xl mx-auto text-center space-y-5">
                      <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-teal-50 text-teal-800 text-xs font-bold border border-teal-200">
                        <FileImage size={14} className="text-teal-600" />
                        <span>พรีวิวไฟล์รูปภาพ ({files[0].name})</span>
                      </div>

                      {singleImagePreviewUrl && (
                        <div className="bg-slate-50 border border-slate-200 rounded-2xl p-4 flex items-center justify-center max-h-96 overflow-hidden">
                          <img
                            src={singleImagePreviewUrl}
                            alt={files[0].name}
                            className="max-h-80 w-auto object-contain rounded-lg shadow-sm"
                          />
                        </div>
                      )}

                      <div className="flex flex-wrap items-center justify-center gap-3 text-xs">
                        <span className="px-3 py-1 rounded-full bg-slate-100 text-slate-700 font-mono font-bold">
                          ขนาดไฟล์เดิม: {formatFileSize(files[0].size)}
                        </span>
                        {imgCompressResult && (
                          <span className="px-3 py-1 rounded-full bg-emerald-100 text-emerald-800 font-bold border border-emerald-200">
                            ลดขนาดแล้วเหลือ {formatFileSize(imgCompressResult.compressedSize)} (-{imgCompressResult.ratio}%)
                          </span>
                        )}
                      </div>
                    </div>
                  )}

                  {/* CASE 3.7: Office Document Preview Card (word_to_pdf / excel_to_pdf / ppt_to_pdf) */}
                  {['word_to_pdf', 'excel_to_pdf', 'ppt_to_pdf'].includes(activeTool) && (
                    <div className="bg-white border border-slate-200/90 rounded-3xl p-8 shadow-sm max-w-xl mx-auto text-center space-y-5 my-4">
                      <div className={`w-16 h-16 rounded-2xl ${activeTheme.iconBox} flex items-center justify-center mx-auto`}>
                        {activeTool === 'excel_to_pdf' ? (
                          <FileSpreadsheet size={28} />
                        ) : activeTool === 'ppt_to_pdf' ? (
                          <Presentation size={28} />
                        ) : (
                          <FileText size={28} />
                        )}
                      </div>
                      <div>
                        <div className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-teal-50 text-teal-800 text-[11px] font-bold border border-teal-200 mb-2">
                          <span>
                            {activeTool === 'word_to_pdf'
                              ? 'Microsoft Word (.DOCX)'
                              : activeTool === 'excel_to_pdf'
                              ? 'Microsoft Excel (.XLSX / .CSV)'
                              : 'Microsoft PowerPoint (.PPTX)'}
                          </span>
                        </div>
                        <h3 className="text-base font-extrabold text-slate-900 truncate" title={files[0].name}>
                          {files[0].name}
                        </h3>
                        <p className="text-xs font-mono text-slate-500 mt-1">
                          ขนาดไฟล์: {formatFileSize(files[0].size)} • พร้อมแปลงเป็น PDF ภายในเครื่องทันที
                        </p>
                      </div>
                      <div className="p-4 bg-slate-50 rounded-2xl border border-slate-200 text-xs text-slate-600 leading-relaxed">
                        ระบบจะสกัดโครงสร้างข้อความและตารางจากไฟล์ต้นฉบับด้วยเอนจิน OpenXML ภายในเบราว์เซอร์ (ไม่ส่งไฟล์ออกนอกเครื่อง) พร้อมฝังฟอนต์สารบรรณไทย Sarabun ลงใน PDF อัตโนมัติ
                      </div>
                    </div>
                  )}

                  {/* CASE 3.7b: Excel Clean & Unhide Workspace Card */}
                  {activeTool === 'excel_clean' && (
                    <div className="bg-white border border-slate-200/90 rounded-3xl p-6 md:p-8 shadow-sm max-w-3xl mx-auto space-y-6 my-4">
                      <div className="flex flex-col sm:flex-row sm:items-center gap-4 pb-5 border-b border-slate-100">
                        <div className={`w-14 h-14 rounded-2xl ${activeTheme.iconBox} flex items-center justify-center shrink-0`}>
                          <FileSpreadsheet size={26} />
                        </div>
                        <div className="min-w-0 flex-1">
                          <div className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full bg-teal-50 text-teal-800 text-[11px] font-bold border border-teal-200 mb-1">
                            <span>Microsoft Excel (.XLSX / .XLSM)</span>
                          </div>
                          <h3 className="text-base font-extrabold text-slate-900 truncate" title={files[0].name}>
                            {files[0].name}
                          </h3>
                          <p className="text-xs font-mono text-slate-500 mt-0.5">
                            ขนาดไฟล์เดิม: {formatFileSize(files[0].size)} • ประมวลผลภายในเครื่อง 100%
                          </p>
                        </div>
                      </div>

                      {!excelCleanResult ? (
                        <div className="space-y-3">
                          <div className="text-xs font-bold text-slate-700">รายการที่ระบบจะดำเนินการให้ไฟล์นี้:</div>
                          <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5 text-xs">
                            {[
                              { on: excelCleanOptions.clearFormatting, title: 'Clear Formatting ส่วนเกินนอกตาราง', desc: 'ล้างเซลล์ว่าง ผสานเซลล์ว่าง และช่วง CF ที่ลามเกินขอบเขตข้อมูล โดยคงเส้นขอบ สี และช่องว่างในตารางครบ 100%' },
                              { on: excelCleanOptions.unhideRows, title: 'ปลด Hide ทุกแถว (Unhide Rows)', desc: 'แสดงแถวที่ถูกซ่อน แถวความสูง 0 และกลุ่มแถวที่ยุบไว้ทั้งหมด' },
                              { on: excelCleanOptions.unhideColumns, title: 'ปลด Hide ทุกคอลัมน์ (Unhide Columns)', desc: 'แสดงคอลัมน์ที่ถูกซ่อน คอลัมน์ความกว้าง 0 และกลุ่มคอลัมน์ที่ยุบไว้' },
                              { on: excelCleanOptions.unhideSheets, title: 'แสดงชีตทั้งหมด (Unhide Sheets)', desc: 'ปลดซ่อนทั้งชีตแบบ Hidden และ VeryHidden' },
                              { on: excelCleanOptions.clearAutoFilters, title: 'ล้างตัวกรองที่ซ่อนแถว (Clear AutoFilter)', desc: 'เคลียร์เงื่อนไขกรองที่ค้างอยู่เพื่อให้แถวที่ปลดซ่อนไม่กลับมาซ่อนอีก (คงปุ่มกรองไว้)' },
                              { on: excelCleanOptions.resetUsedRange, title: 'ปรับขอบเขตข้อมูล (Reset Used Range)', desc: 'รีเซ็ต Used Range และขอบเขต AutoFilter ให้พอดีกับข้อมูลจริง' },
                              { on: excelCleanOptions.cleanBrokenDefinedNames, title: 'ลบชื่ออ้างอิงเสีย (#REF! Names)', desc: 'กำจัด Defined Names ที่เสีย (#REF!) ช่วยลดอาการไฟล์ช้าและเตือนซ้ำ' },
                              { on: true, title: 'คงข้อมูล สูตร และรูปแบบในตาราง 100%', desc: 'ไม่แตะค่าข้อมูล สูตรคำนวณ (<f>) เส้นขอบ สีพื้นหลัง และเซลล์ผสานในตารางจริง' },
                            ].map((item, idx) => (
                              <div
                                key={idx}
                                className={`p-3 rounded-2xl border flex items-start gap-2.5 ${
                                  item.on ? 'bg-teal-50/50 border-teal-200/80 text-slate-800' : 'bg-slate-50 border-slate-200 text-slate-400'
                                }`}
                              >
                                <CheckCircle2 size={15} className={`mt-0.5 shrink-0 ${item.on ? 'text-teal-600' : 'text-slate-300'}`} />
                                <div>
                                  <div className="font-bold">{item.title}</div>
                                  <div className="text-[11px] opacity-80 mt-0.5 leading-relaxed">{item.desc}</div>
                                </div>
                              </div>
                            ))}
                          </div>
                        </div>
                      ) : (
                        <div className="space-y-5">
                          <div className="p-4 rounded-2xl bg-emerald-50 border border-emerald-200 flex flex-wrap items-center justify-between gap-3">
                            <div className="flex items-center gap-2.5">
                              <CheckCircle2 size={20} className="text-emerald-600 shrink-0" />
                              <div>
                                <div className="text-sm font-extrabold text-emerald-950">ทำความสะอาดและปลดซ่อน Excel สำเร็จแล้ว</div>
                                <div className="text-xs text-emerald-800 mt-0.5">
                                  ขนาดไฟล์: <span className="font-mono font-bold">{formatFileSize(excelCleanResult.originalSize)}</span>
                                  {' → '}
                                  <span className="font-mono font-bold">{formatFileSize(excelCleanResult.cleanedSize)}</span>
                                  {excelCleanResult.sizeSavedPct > 0 && (
                                    <span className="ml-1.5 px-1.5 py-0.5 rounded-md bg-emerald-600 text-white text-[10px] font-bold">
                                      ลดลง {excelCleanResult.sizeSavedPct}%
                                    </span>
                                  )}
                                </div>
                              </div>
                            </div>
                            <button
                              type="button"
                              onClick={() => {
                                const isXlsm = /\.xlsm$/i.test(files[0].name);
                                const ext = isXlsm ? 'xlsm' : 'xlsx';
                                const mime = isXlsm
                                  ? 'application/vnd.ms-excel.sheet.macroEnabled.12'
                                  : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
                                const base = files[0].name.replace(/\.(xlsx|xlsm)$/i, '');
                                downloadBlob(new Blob([excelCleanResult.bytes as any], { type: mime }), `cleaned_${base}.${ext}`);
                              }}
                              className="px-3.5 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-bold flex items-center gap-1.5 cursor-pointer shadow-sm"
                            >
                              <Download size={14} />
                              <span>ดาวน์โหลดอีกครั้ง</span>
                            </button>
                          </div>

                          {/* Summary Metrics */}
                          <div className="grid grid-cols-2 sm:grid-cols-5 gap-2.5 text-center">
                            {[
                              { label: 'ชีตที่ปลดซ่อน', val: excelCleanResult.unhiddenSheets },
                              { label: 'แถวที่ปลดซ่อน', val: excelCleanResult.unhiddenRows },
                              { label: 'คอลัมน์ที่ปลดซ่อน', val: excelCleanResult.unhiddenCols },
                              { label: 'เซลล์ส่วนเกินที่ล้าง', val: excelCleanResult.clearedCells },
                              { label: 'แถวว่างท้ายชีตที่ลบ', val: excelCleanResult.removedEmptyRows },
                            ].map((stat, i) => (
                              <div key={i} className="p-3 rounded-2xl bg-slate-50 border border-slate-200/80">
                                <div className="text-lg font-extrabold font-mono text-teal-700">{stat.val.toLocaleString()}</div>
                                <div className="text-[11px] font-semibold text-slate-600 mt-0.5">{stat.label}</div>
                              </div>
                            ))}
                          </div>

                          {/* Extra Cleanup Badges (Filters / Merges / CF / Broken Names) */}
                          {(excelCleanResult.clearedFilters > 0 ||
                            excelCleanResult.removedEmptyMerges > 0 ||
                            excelCleanResult.trimmedCfRules > 0 ||
                            excelCleanResult.removedBrokenNames > 0) && (
                            <div className="flex flex-wrap gap-2 text-[11px] font-semibold">
                              {excelCleanResult.clearedFilters > 0 && (
                                <span className="px-2.5 py-1 rounded-full bg-teal-50 text-teal-800 border border-teal-200">
                                  ล้างตัวกรอง AutoFilter: <strong className="font-mono">{excelCleanResult.clearedFilters.toLocaleString()}</strong>
                                </span>
                              )}
                              {excelCleanResult.removedEmptyMerges > 0 && (
                                <span className="px-2.5 py-1 rounded-full bg-sky-50 text-sky-800 border border-sky-200">
                                  ลบ Merge ว่างส่วนเกิน: <strong className="font-mono">{excelCleanResult.removedEmptyMerges.toLocaleString()}</strong>
                                </span>
                              )}
                              {excelCleanResult.trimmedCfRules > 0 && (
                                <span className="px-2.5 py-1 rounded-full bg-indigo-50 text-indigo-800 border border-indigo-200">
                                  ตัดช่วง CF/Validation เกินจริง: <strong className="font-mono">{excelCleanResult.trimmedCfRules.toLocaleString()}</strong>
                                </span>
                              )}
                              {excelCleanResult.removedBrokenNames > 0 && (
                                <span className="px-2.5 py-1 rounded-full bg-amber-50 text-amber-800 border border-amber-200">
                                  ลบชื่อเสีย #REF!: <strong className="font-mono">{excelCleanResult.removedBrokenNames.toLocaleString()}</strong>
                                </span>
                              )}
                            </div>
                          )}

                          {/* Per-Sheet Table */}
                          <div className="border border-slate-200 rounded-2xl overflow-hidden">
                            <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 text-xs font-bold text-slate-700">
                              สรุปรายชีต ({excelCleanResult.totalSheets} ชีต)
                            </div>
                            <div className="overflow-x-auto">
                              <table className="w-full text-xs text-left">
                                <thead className="bg-slate-50/60 text-[11px] text-slate-500 border-b border-slate-200">
                                  <tr>
                                    <th className="py-2 px-3 font-bold">ชื่อชีต</th>
                                    <th className="py-2 px-3 font-bold">ขอบเขตข้อมูล (เดิม → ใหม่)</th>
                                    <th className="py-2 px-3 font-bold text-right">ปลดซ่อน (แถว/คอลัมน์)</th>
                                    <th className="py-2 px-3 font-bold text-right">ล้างเซลล์ว่าง</th>
                                    <th className="py-2 px-3 font-bold text-right">ข้อมูล / สูตร</th>
                                  </tr>
                                </thead>
                                <tbody className="divide-y divide-slate-100">
                                  {excelCleanResult.sheets.map((sh, idx) => (
                                    <tr key={idx} className="hover:bg-slate-50/70">
                                      <td className="py-2 px-3 font-bold text-slate-800">
                                        <div className="flex items-center gap-1.5">
                                          <span>{sh.name}</span>
                                          {sh.wasHidden && (
                                            <span className="px-1.5 py-0.5 rounded bg-amber-100 text-amber-800 text-[10px] font-bold">
                                              ปลดซ่อนชีต
                                            </span>
                                          )}
                                          {sh.clearedFilters > 0 && (
                                            <span className="px-1.5 py-0.5 rounded bg-teal-100 text-teal-800 text-[10px] font-bold">
                                              ล้างตัวกรอง
                                            </span>
                                          )}
                                        </div>
                                      </td>
                                      <td className="py-2 px-3 font-mono text-[11px] text-slate-600">
                                        {sh.oldDimension} → <span className="font-bold text-teal-700">{sh.newDimension}</span>
                                      </td>
                                      <td className="py-2 px-3 font-mono text-right text-slate-700">
                                        {sh.unhiddenRows} / {sh.unhiddenCols}
                                      </td>
                                      <td className="py-2 px-3 font-mono text-right text-slate-700">
                                        {sh.clearedCells.toLocaleString()}
                                      </td>
                                      <td className="py-2 px-3 font-mono text-right text-slate-600">
                                        {sh.dataCellCount.toLocaleString()} / {sh.formulaCount.toLocaleString()}
                                      </td>
                                    </tr>
                                  ))}
                                </tbody>
                              </table>
                            </div>
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  {/* CASE 3.8: Compare PDFs Side-by-Side Desk */}
                  {activeTool === 'compare_pdf' && (
                    <div className={`bg-white border border-slate-200/90 rounded-3xl p-6 md:p-8 shadow-sm ${compareResult ? 'max-w-none' : 'max-w-4xl'} mx-auto space-y-6`}>
                      <div className="flex flex-wrap items-center justify-between gap-2 pb-4 border-b border-slate-100">
                        <div className="inline-flex items-center gap-2 px-3 py-1 rounded-full bg-teal-50 text-teal-800 text-xs font-bold border border-teal-200">
                          <GitCompare size={14} className="text-teal-600" />
                          <span>เปรียบเทียบเอกสาร PDF แบบหน้าต่อหน้า</span>
                        </div>
                        <span className="text-xs text-slate-400">เลือกไฟล์ต้นฉบับ (A) และฉบับเปรียบเทียบ (B)</span>
                      </div>

                      <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                        <div className="p-5 rounded-2xl bg-slate-50 border border-slate-200 space-y-3">
                          <div className="flex items-center justify-between gap-2">
                            <span className="text-[11px] font-bold uppercase tracking-wider text-teal-700 bg-teal-100 px-2 py-0.5 rounded-md">
                              ไฟล์ฉบับที่ 1 (ต้นฉบับ A)
                            </span>
                            <span className="text-[11px] font-mono text-slate-500">
                              {formatFileSize(files[0].size)}
                            </span>
                          </div>
                          <div className="text-sm font-extrabold text-slate-900 truncate" title={files[0].name}>
                            {files[0].name}
                          </div>
                          <div className="w-full h-56 bg-white rounded-xl border border-slate-200 flex items-center justify-center overflow-hidden p-2">
                            <Document file={files[0]} loading={<span className="text-xs text-slate-400">กำลังโหลดพรีวิว A...</span>}>
                              <Page pageNumber={1} width={155} renderAnnotationLayer={false} renderTextLayer={false} />
                            </Document>
                          </div>
                        </div>

                        <div className="p-5 rounded-2xl bg-slate-50 border border-dashed border-teal-300 space-y-3">
                          <div className="flex items-center justify-between gap-2">
                            <span className="text-[11px] font-bold uppercase tracking-wider text-indigo-700 bg-indigo-100 px-2 py-0.5 rounded-md">
                              ไฟล์ฉบับที่ 2 (ฉบับเทียบ B)
                            </span>
                            {compareFile2 && (
                              <label className="text-[11px] font-bold text-teal-700 hover:underline cursor-pointer">
                                เปลี่ยนไฟล์ B
                                <input
                                  type="file"
                                  accept=".pdf,application/pdf"
                                  className="hidden"
                                  onChange={e => {
                                    const f = e.target.files?.[0];
                                    if (f) {
                                      setCompareFile2(f);
                                      setCompareResult(null);
                                    }
                                  }}
                                />
                              </label>
                            )}
                          </div>
                          {compareFile2 ? (
                            <>
                              <div className="text-sm font-extrabold text-slate-900 truncate" title={compareFile2.name}>
                                {compareFile2.name}
                              </div>
                              <div className="w-full h-56 bg-white rounded-xl border border-slate-200 flex items-center justify-center overflow-hidden p-2">
                                <Document file={compareFile2} loading={<span className="text-xs text-slate-400">กำลังโหลดพรีวิว B...</span>}>
                                  <Page pageNumber={1} width={155} renderAnnotationLayer={false} renderTextLayer={false} />
                                </Document>
                              </div>
                            </>
                          ) : (
                            <label className="h-56 bg-purple-50/45 rounded-xl border-2 border-dashed border-purple-200/90 flex flex-col items-center justify-center gap-2 cursor-pointer text-xs text-purple-700 font-bold hover:bg-purple-50/80 hover:border-purple-300 transition">
                              <UploadCloud size={26} className="text-purple-400" />
                              <span>+ คลิกเลือกไฟล์ PDF ฉบับที่ 2 ที่นี่</span>
                              <input
                                type="file"
                                accept=".pdf,application/pdf"
                                className="hidden"
                                onChange={e => {
                                  const f = e.target.files?.[0];
                                  if (f) {
                                    setCompareFile2(f);
                                    setCompareResult(null);
                                  }
                                }}
                              />
                            </label>
                          )}
                        </div>
                      </div>

                      {compareResult && (
                        <div className="space-y-3" data-testid="compare-viewer">
                          <div className="p-4 rounded-2xl border border-teal-200 bg-teal-50/70 flex flex-wrap items-center justify-between gap-2">
                            <span className="text-sm font-extrabold text-teal-950">{compareResult.summary}</span>
                            <span className="text-xs font-mono font-bold px-2.5 py-1 rounded-full bg-white text-teal-800 border border-teal-200">
                              ต่างกัน {compareResult.diffPercent}%
                            </span>
                          </div>

                          {/* แถบเครื่องมือ: เลื่อนพร้อมกัน + คำอธิบายสี */}
                          <div className="flex flex-wrap items-center justify-between gap-2 px-1">
                            <button
                              type="button"
                              data-testid="compare-sync-toggle"
                              onClick={() => setCompareSyncScroll(v => !v)}
                              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border text-xs font-bold transition cursor-pointer ${
                                compareSyncScroll
                                  ? 'bg-teal-600 border-teal-600 text-white'
                                  : 'bg-white border-slate-300 text-slate-600 hover:border-teal-400'
                              }`}
                            >
                              <Link2 size={13} />
                              <span>{compareSyncScroll ? 'เลื่อนพร้อมกัน: เปิด' : 'เลื่อนพร้อมกัน: ปิด'}</span>
                            </button>
                            <div className="flex flex-wrap items-center gap-3 text-[11px] font-bold text-slate-600">
                              <span className="inline-flex items-center gap-1.5"><span className="w-3 h-3 rounded-sm bg-red-500/30 border border-red-600" />ถูกลบ/แก้ (A)</span>
                              <span className="inline-flex items-center gap-1.5"><span className="w-3 h-3 rounded-sm bg-green-500/30 border border-green-600" />เพิ่ม/แก้ (B)</span>
                              <span className="inline-flex items-center gap-1.5"><span className="w-3 h-3 rounded-sm bg-yellow-400/40 border border-yellow-600" />รูปภาพ/กราฟิก</span>
                            </div>
                          </div>

                          {/* เอกสาร A | B วางคู่กัน */}
                          <div className="grid grid-cols-2 gap-3">
                            {(['A', 'B'] as const).map(side => {
                              const fileName = side === 'A' ? files[0]?.name : (compareFile2 || files[1])?.name;
                              const selected = compareResult.changes.find(c => c.id === selectedCompareChangeId);
                              return (
                                <div key={side} className="rounded-2xl border border-slate-200 bg-white overflow-hidden flex flex-col">
                                  <div className="flex items-center justify-between gap-2 px-3 py-2 border-b border-slate-100 bg-slate-50">
                                    <div className="min-w-0 flex items-center gap-2">
                                      <span className={`shrink-0 text-[10px] font-bold px-1.5 py-0.5 rounded ${side === 'A' ? 'bg-teal-100 text-teal-700' : 'bg-indigo-100 text-indigo-700'}`}>
                                        {side === 'A' ? 'A ต้นฉบับ' : 'B ฉบับเทียบ'}
                                      </span>
                                      <span className="text-xs font-bold text-slate-700 truncate" title={fileName}>{fileName}</span>
                                    </div>
                                    <div className="shrink-0 flex items-center gap-1">
                                      <button
                                        type="button"
                                        title="ซูมออก"
                                        onClick={() => setCompareZoom(z => ({ ...z, [side]: Math.max(50, z[side] - 25) }))}
                                        className="p-1 rounded-md text-slate-500 hover:bg-slate-200 cursor-pointer"
                                      >
                                        <ZoomOut size={14} />
                                      </button>
                                      <span className="w-10 text-center text-[11px] font-mono font-bold text-slate-600">{compareZoom[side]}%</span>
                                      <button
                                        type="button"
                                        title="ซูมเข้า"
                                        onClick={() => setCompareZoom(z => ({ ...z, [side]: Math.min(250, z[side] + 25) }))}
                                        className="p-1 rounded-md text-slate-500 hover:bg-slate-200 cursor-pointer"
                                      >
                                        <ZoomIn size={14} />
                                      </button>
                                    </div>
                                  </div>
                                  <div
                                    ref={el => { compareScrollRefs.current[side] = el; }}
                                    onScroll={() => handleCompareScroll(side)}
                                    data-testid={`compare-pane-${side}`}
                                    className="relative h-[70vh] overflow-auto bg-[#EEF1F6] p-3"
                                  >
                                    {compareResult.pages.map(pg => {
                                      const src = side === 'A' ? pg.imageA : pg.imageB;
                                      const aspect = (side === 'A' ? pg.aspectA : pg.aspectB) || 1.414;
                                      const box = selected && selected.page === pg.page
                                        ? (side === 'A' ? selected.boxA : selected.boxB)
                                        : undefined;
                                      return (
                                        <div
                                          key={pg.page}
                                          ref={el => {
                                            if (el) comparePageRefs.current[side].set(pg.page, el);
                                            else comparePageRefs.current[side].delete(pg.page);
                                          }}
                                          className="relative mx-auto mb-3 bg-white shadow-sm border border-slate-200"
                                          style={{ width: `${compareZoom[side]}%` }}
                                        >
                                          {src ? (
                                            <img src={src} alt={`หน้า ${pg.page} ไฟล์ ${side}`} className="block w-full h-auto select-none" draggable={false} />
                                          ) : (
                                            <div
                                              className="w-full flex items-center justify-center text-xs text-slate-400 bg-slate-50"
                                              style={{ aspectRatio: `1 / ${aspect}` }}
                                            >
                                              {(side === 'A' ? pg.page > compareResult.pageCountA : pg.page > compareResult.pageCountB)
                                                ? `ไม่มีหน้านี้ในไฟล์ ${side}`
                                                : 'ไม่ได้แสดงภาพหน้านี้ (เอกสารยาวเกินไป)'}
                                            </div>
                                          )}
                                          {box && (
                                            <div
                                              className="absolute pointer-events-none rounded-sm border-2 border-teal-500 ring-4 ring-teal-400/30 animate-pulse"
                                              style={{
                                                left: `${box.x * 100}%`,
                                                top: `${box.y * 100}%`,
                                                width: `${box.w * 100}%`,
                                                height: `${box.h * 100}%`,
                                              }}
                                            />
                                          )}
                                          <span className={`absolute top-1.5 right-1.5 text-[10px] font-bold px-1.5 py-0.5 rounded ${pg.changed ? 'bg-amber-100 text-amber-800' : 'bg-slate-100 text-slate-500'}`}>
                                            หน้า {pg.page}{pg.changed ? ' • มีการเปลี่ยนแปลง' : ''}
                                          </span>
                                        </div>
                                      );
                                    })}
                                  </div>
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      )}
                    </div>
                  )}

                  {/* CASE 4: Interactive PDF Page Thumbnails (Split, Rotate, Delete, Page Numbers, Watermark, Compress, Protect, and Unlocked PDF) */}
                  {activeTool !== 'merge' &&
                    activeTool !== 'organize' &&
                    activeTool !== 'img_to_pdf' &&
                    activeTool !== 'repair' &&
                    activeTool !== 'compress_images' &&
                    activeTool !== 'word_to_pdf' &&
                    activeTool !== 'excel_to_pdf' &&
                    activeTool !== 'excel_clean' &&
                    activeTool !== 'ppt_to_pdf' &&
                    activeTool !== 'compare_pdf' &&
                    !isImageFile(files[0]) &&
                    (activeTool !== 'unlock' || unlockedPreviewFile !== null) && (
                    <div className="bg-[#f5f4f9] border border-purple-200/70 rounded-3xl p-5 md:p-6">
                      <div className="flex flex-wrap items-center justify-between gap-3 mb-5 pb-3.5 border-b border-purple-200/50">
                        <div className="flex items-center gap-2.5 flex-wrap">
                          <span className="text-xs md:text-sm font-extrabold text-slate-900">
                            พรีวิวเอกสาร: {(unlockedPreviewFile || files[0]).name} ({numPages || 0} หน้า)
                          </span>
                          {activeTool === 'unlock' && unlockedPreviewFile && (
                            <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800 border border-emerald-200 flex items-center gap-1">
                              <CheckCircle2 size={12} aria-hidden="true" />
                              <span>ปลดล็อคสำเร็จแล้ว</span>
                            </span>
                          )}
                          {activeTool === 'remove_blank' ? (
                            isScanningBlanks ? (
                              <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-purple-100 text-purple-800 border border-purple-200 flex items-center gap-1.5">
                                <RefreshCw size={11} className="animate-spin" aria-hidden="true" />
                                <span>กำลังสแกนตรวจจับหน้าว่าง...</span>
                              </span>
                            ) : selectedPages.length > 0 ? (
                              <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-emerald-100 text-emerald-800 border border-emerald-200 flex items-center gap-1">
                                <Check size={12} strokeWidth={3} aria-hidden="true" />
                                <span>จะลบหน้าว่าง {selectedPages.length} หน้า</span>
                              </span>
                            ) : (
                              <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-600 border border-slate-200">
                                ไม่พบหน้าว่างที่จะลบ
                              </span>
                            )
                          ) : (
                            selectedPages.length > 0 && activeTool !== 'rotate' && (
                              <span className={`text-xs font-bold px-2.5 py-0.5 rounded-full border ${activeTheme.pill}`}>
                                เลือกแล้ว {selectedPages.length} หน้า
                              </span>
                            )
                          )}
                          {activeTool === 'page_numbers' && (
                            <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800 border border-amber-200">
                              แสดงตัวอย่างตำแหน่งเลขหน้าแบบสด
                            </span>
                          )}
                          {activeTool === 'watermark' && (
                            <span className="text-[11px] font-bold px-2.5 py-0.5 rounded-full bg-amber-100 text-amber-800 border border-amber-200">
                              แสดงตัวอย่างลายน้ำแบบสด
                            </span>
                          )}
                        </div>

                        {activeTool === 'rotate' ? (
                          <div className="flex flex-wrap gap-1.5">
                            <button
                              type="button"
                              onClick={() => rotateAllPages(90)}
                              className="text-xs px-3 py-1.5 bg-white hover:bg-sky-600 hover:text-white text-sky-800 border border-sky-200 rounded-xl font-bold flex items-center gap-1 transition-colors cursor-pointer shadow-2xs"
                            >
                              <RotateCw size={12} aria-hidden="true" /> หมุนทุกหน้า +90°
                            </button>
                            <button
                              type="button"
                              onClick={() => rotateAllPages(-90)}
                              className="text-xs px-3 py-1.5 bg-white hover:bg-sky-600 hover:text-white text-sky-800 border border-sky-200 rounded-xl font-bold flex items-center gap-1 transition-colors cursor-pointer shadow-2xs"
                            >
                              <RotateCcw size={12} aria-hidden="true" /> หมุนทุกหน้า -90°
                            </button>
                            <button
                              type="button"
                              onClick={resetAllRotations}
                              className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-600 rounded-xl font-bold transition-colors cursor-pointer shadow-2xs"
                            >
                              รีเซ็ต
                            </button>
                          </div>
                        ) : (activeTool as string) === 'organize' ? (
                          <div className="flex flex-wrap items-center gap-2">
                            <span className="hidden md:inline-flex items-center gap-1.5 text-xs text-sky-700 bg-sky-50 px-2.5 py-1 rounded-xl font-medium border border-sky-200/60">
                              <GripHorizontal size={14} className="text-sky-500" /> ลากการ์ดเพื่อสลับหน้าได้ทันที
                            </span>
                            <button
                              type="button"
                              onClick={reverseOrganizePages}
                              title="กลับด้านลำดับหน้าจากหลังมาหน้า"
                              className="text-xs px-3 py-1.5 bg-white hover:bg-sky-50 hover:text-sky-700 text-slate-700 border border-slate-200 rounded-xl font-bold flex items-center gap-1.5 transition-colors cursor-pointer shadow-2xs"
                            >
                              <ArrowUpDown size={12} aria-hidden="true" /> กลับด้านลำดับ
                            </button>
                            <button
                              type="button"
                              onClick={resetOrganizePages}
                              title="รีเซ็ตลำดับกลับเป็น 1, 2, 3..."
                              className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-600 rounded-xl font-bold transition-colors cursor-pointer shadow-2xs flex items-center gap-1"
                            >
                              <RefreshCw size={12} aria-hidden="true" /> รีเซ็ตลำดับเดิม
                            </button>
                          </div>
                        ) : activeTool === 'remove_blank' ? (
                          <div className="flex flex-wrap gap-1.5">
                            <button
                              type="button"
                              disabled={isScanningBlanks}
                              onClick={() => setSelectedPages([...detectedBlankPages])}
                              className={`text-xs px-3 py-1.5 rounded-xl font-bold border transition-colors cursor-pointer shadow-2xs disabled:opacity-50 ${activeTheme.pill}`}
                            >
                              เลือกหน้าว่างอัตโนมัติ ({detectedBlankPages.length})
                            </button>
                            <button
                              type="button"
                              disabled={isScanningBlanks || selectedPages.length === 0}
                              onClick={deselectAll}
                              className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-600 rounded-xl font-bold transition-colors cursor-pointer shadow-2xs disabled:opacity-50"
                            >
                              ยกเลิกที่เลือก
                            </button>
                          </div>
                        ) : (
                          <div className="flex gap-1.5">
                            <button
                              type="button"
                              onClick={selectAll}
                              className={`text-xs px-3 py-1.5 rounded-xl font-bold border transition-colors cursor-pointer shadow-2xs ${activeTheme.pill}`}
                            >
                              เลือกทุกหน้า
                            </button>
                            <button
                              type="button"
                              onClick={deselectAll}
                              className="text-xs px-3 py-1.5 bg-white border border-slate-200 hover:bg-slate-100 text-slate-600 rounded-xl font-bold transition-colors cursor-pointer shadow-2xs"
                            >
                              ยกเลิกที่เลือก
                            </button>
                          </div>
                        )}
                      </div>

                      <Document
                        file={unlockedPreviewFile || files[0]}
                        onLoadSuccess={onDocumentLoadSuccess}
                        onPassword={handlePreviewPassword(unlockedPreviewFile || files[0])}
                        className="flex justify-center w-full"
                        loading={
                          <div className="text-slate-500 text-xs py-16 flex items-center justify-center gap-2 font-bold">
                            <RefreshCw size={18} className={`animate-spin ${activeTheme.text}`} aria-hidden="true" />
                            <span>กำลังสร้างภาพพรีวิวหน้าเอกสาร PDF...</span>
                          </div>
                        }
                      >
                        <div className="grid grid-cols-[repeat(auto-fill,minmax(180px,1fr))] gap-4 w-full">
                          {((activeTool as string) === 'organize' && organizePages.length > 0
                              ? organizePages
                              : Array.from({ length: numPages || 0 }, (_, i) => i + 1)
                            ).map((pageNumber, slotIndex) => {
                              const originalIndex = pageNumber - 1;
                              const isSelected = selectedPages.includes(pageNumber);
                              const orderIndex = (activeTool as string) === 'organize' ? slotIndex + 1 : -1;
                              const pageRot = pageRotations[originalIndex] || 0;
                              const pnLabel = activeTool === 'page_numbers' ? getFormattedPageNumberLabel(pageNumber) : null;
                              const showWatermarkPreview =
                                activeTool === 'watermark' &&
                                wmText.trim().length > 0 &&
                                (selectedPages.length === 0 || isSelected);
                              const previewFileTarget = unlockedPreviewFile || files[0];

                              return (
                                <div
                                  key={(activeTool as string) === 'organize' ? `org_slot_${pageNumber}` : `page_${pageNumber}`}
                                  draggable={(activeTool as string) === 'organize'}
                                  onDragStart={e => handlePageDragStart(e, slotIndex)}
                                  onDragOver={e => handlePageDragOver(e, slotIndex)}
                                  onDrop={e => handlePageDrop(e, slotIndex)}
                                  onDragEnd={handlePageDragEnd}
                                  onClick={() => {
                                    if (activeTool === 'rotate') {
                                      rotateSinglePage(originalIndex, 90);
                                    } else if ((activeTool as string) !== 'organize') {
                                      togglePageSelection(pageNumber);
                                    }
                                  }}
                                  className={`group relative transition-all duration-200 bg-white rounded-2xl p-3 sm:p-3.5 flex flex-col items-center select-none ${
                                    (activeTool as string) === 'organize'
                                      ? 'sortable-page-card border border-white hover:border-sky-300 shadow-[0_2px_12px_rgba(15,23,42,0.06)] hover:shadow-[0_8px_24px_rgba(14,165,233,0.18)] hover:-translate-y-0.5 cursor-grab active:cursor-grabbing'
                                      : activeTool === 'delete' && isSelected
                                      ? 'ring-2 ring-rose-500 bg-rose-50/40 shadow-md cursor-pointer'
                                      : activeTool === 'remove_blank' && isSelected
                                      ? 'ring-2 ring-emerald-500 bg-emerald-50/35 shadow-md -translate-y-0.5 cursor-pointer'
                                      : activeTool === 'remove_blank' && !detectedBlankPages.includes(pageNumber)
                                      ? 'border border-white shadow-[0_2px_12px_rgba(15,23,42,0.06)] cursor-default'
                                      : activeTool === 'rotate' && pageRot !== 0
                                      ? `ring-2 ${activeTheme.border} shadow-md cursor-pointer`
                                      : isSelected
                                      ? `ring-2 ${activeTheme.border} shadow-[0_8px_24px_rgba(15,23,42,0.12)] -translate-y-0.5 cursor-pointer`
                                      : 'border border-white hover:border-slate-200 shadow-[0_2px_12px_rgba(15,23,42,0.06)] hover:shadow-[0_8px_24px_rgba(15,23,42,0.12)] hover:-translate-y-0.5 cursor-pointer'
                                  }`}
                                >
                                  {/* Top Badges & Controls Header Bar */}
                                  <div className="w-full flex items-center justify-between mb-2.5">
                                    {/* Left: Sequence Badge or Zoom Button */}
                                    {(activeTool as string) === 'organize' ? (
                                      <div className="flex items-center gap-1.5">
                                        <span
                                          className="inline-flex items-center justify-center font-mono font-extrabold text-xs px-2.5 py-0.5 rounded-lg bg-sky-600 text-white shadow-xs"
                                          title={`ลำดับที่ ${slotIndex + 1} ในไฟล์ใหม่`}
                                        >
                                          #{slotIndex + 1}
                                        </span>
                                        <span className="text-slate-400 group-hover:text-sky-600 transition-colors" title="ลากเพื่อย้ายหน้า">
                                          <GripVertical size={14} />
                                        </span>
                                      </div>
                                    ) : (
                                      <button
                                        type="button"
                                        onClick={e => {
                                          e.stopPropagation();
                                          setZoomTarget({
                                            file: previewFileTarget,
                                            pageNumber,
                                            title: `${previewFileTarget.name} — หน้า ${pageNumber}`,
                                          });
                                        }}
                                        title="ดูภาพขยายหน้านี้"
                                        aria-label={`ดูภาพขยายหน้าที่ ${pageNumber}`}
                                        className="p-1.5 rounded-xl bg-white/95 backdrop-blur-xs border border-slate-200/90 text-slate-600 hover:text-indigo-600 hover:border-indigo-200 shadow-xs opacity-0 group-hover:opacity-100 transition-opacity cursor-pointer"
                                      >
                                        <ZoomIn size={13} aria-hidden="true" />
                                      </button>
                                    )}

                                    {/* Right: Quick Action Controls (Rotate 90°, Zoom, Delete - NO ARROWS) */}
                                    {(activeTool as string) === 'organize' ? (
                                      <div className="flex items-center gap-1">
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            rotateSinglePage(originalIndex, 90);
                                          }}
                                          title="หมุน 90° ตามเข็ม"
                                          className="p-1 rounded-lg hover:bg-sky-50 text-slate-400 hover:text-sky-600 cursor-pointer"
                                        >
                                          <RotateCw size={13} />
                                        </button>
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            setZoomTarget({
                                              file: previewFileTarget,
                                              pageNumber,
                                              title: `${previewFileTarget.name} — หน้าต้นฉบับ ${pageNumber} (ลำดับที่ #${slotIndex + 1})`,
                                            });
                                          }}
                                          title="ดูภาพขยายหน้านี้"
                                          className="p-1 rounded-lg bg-slate-100 hover:bg-indigo-100 text-slate-600 hover:text-indigo-700 transition-colors cursor-pointer"
                                        >
                                          <ZoomIn size={13} />
                                        </button>
                                        <button
                                          type="button"
                                          onClick={e => {
                                            e.stopPropagation();
                                            setOrganizePages(prev => prev.filter((_, idx) => idx !== slotIndex));
                                          }}
                                          title="ลบหน้านี้ออก"
                                          className="p-1 rounded-lg bg-slate-100 hover:bg-rose-100 text-slate-400 hover:text-rose-600 transition-colors cursor-pointer"
                                        >
                                          <Trash2 size={13} />
                                        </button>
                                      </div>
                                    ) : (
                                      <div>
                                        {activeTool === 'rotate' && pageRot !== 0 && (
                                          <div className={`text-[10px] font-mono font-bold px-2 py-0.5 rounded-full border shadow-xs ${activeTheme.pill}`}>
                                            {pageRot}°
                                          </div>
                                        )}
                                        {isSelected && activeTool !== 'rotate' && (
                                          <div
                                            className={`${
                                              activeTool === 'delete'
                                                ? 'bg-rose-600 text-white'
                                                : activeTool === 'remove_blank'
                                                ? 'bg-emerald-500 text-white'
                                                : activeTheme.iconBox
                                            } rounded-full w-6 h-6 flex items-center justify-center text-xs font-bold border-2 border-white shadow-sm`}
                                          >
                                            {activeTool === 'delete' ? (
                                              <Trash2 size={12} aria-hidden="true" />
                                            ) : (
                                              <Check size={13} strokeWidth={3} aria-hidden="true" />
                                            )}
                                          </div>
                                        )}
                                      </div>
                                    )}
                                  </div>

                                {/* Inner A4 Paper Sheet Frame */}
                                <div className="w-[140px] h-[196px] bg-white shadow-[0_2px_10px_rgba(0,0,0,0.10)] border border-slate-200/80 flex items-center justify-center overflow-hidden relative pointer-events-none shrink-0 rounded-sm">
                                  <div
                                    style={{
                                      transform: `rotate(${pageRot}deg)`,
                                      transition: 'transform 0.2s ease-out',
                                    }}
                                  >
                                    <Page
                                      pageNumber={pageNumber}
                                      width={140}
                                      devicePixelRatio={Math.max(typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1, 2.5)}
                                      renderAnnotationLayer={false}
                                      renderTextLayer={false}
                                    />
                                  </div>

                                  {/* LIVE OVERLAY 1: Page Number Position & Format Preview */}
                                  {pnLabel && (
                                    <div
                                      className={`absolute z-10 px-1.5 py-0.5 rounded bg-amber-500/90 text-white font-mono font-bold shadow-xs whitespace-nowrap ${getPageNumberPositionClasses(
                                        pnPosition
                                      )}`}
                                      style={{
                                        fontSize: `${Math.max(8, Math.min(12, Math.round(pnFontSize * 0.75)))}px`,
                                      }}
                                    >
                                      {pnLabel}
                                    </div>
                                  )}

                                  {/* LIVE OVERLAY 2: Watermark Text / Logo Preview (Respects Position & Tiled Mode) */}
                                  {activeTool === 'watermark' && (selectedPages.length === 0 || isSelected) && (
                                    wmMode === 'image' && wmImagePreviewUrl ? (
                                      <div
                                        className={`absolute inset-0 z-10 flex p-2 overflow-hidden pointer-events-none ${
                                          wmPosition === 'top-left' ? 'items-start justify-start'
                                          : wmPosition === 'top-right' ? 'items-start justify-end'
                                          : wmPosition === 'bottom-left' ? 'items-end justify-start'
                                          : wmPosition === 'bottom-right' ? 'items-end justify-end'
                                          : 'items-center justify-center'
                                        }`}
                                      >
                                        <img
                                          src={wmImagePreviewUrl}
                                          alt="Watermark Preview"
                                          className="max-w-[55%] max-h-[45%] object-contain"
                                          style={{ opacity: wmOpacity, transform: `rotate(${-wmRotation}deg)` }}
                                        />
                                      </div>
                                    ) : showWatermarkPreview ? (
                                      wmPosition === 'tiled' ? (
                                        <div className="absolute inset-0 z-10 grid grid-cols-2 grid-rows-3 place-items-center overflow-hidden pointer-events-none p-1">
                                          {Array.from({ length: 6 }).map((_, ti) => (
                                            <span
                                              key={ti}
                                              className="font-extrabold select-none whitespace-nowrap text-center"
                                              style={{
                                                color: wmColor,
                                                opacity: wmOpacity,
                                                transform: `rotate(${-wmRotation}deg)`,
                                                fontSize: `${Math.max(7, Math.min(13, Math.round(wmFontSize * 0.18)))}px`,
                                              }}
                                            >
                                              {wmText}
                                            </span>
                                          ))}
                                        </div>
                                      ) : (
                                        <div
                                          className={`absolute inset-0 z-10 flex p-2 overflow-hidden pointer-events-none ${
                                            wmPosition === 'top-left' ? 'items-start justify-start'
                                            : wmPosition === 'top-right' ? 'items-start justify-end'
                                            : wmPosition === 'bottom-left' ? 'items-end justify-start'
                                            : wmPosition === 'bottom-right' ? 'items-end justify-end'
                                            : 'items-center justify-center'
                                          }`}
                                        >
                                          <span
                                            className="font-extrabold select-none whitespace-nowrap text-center px-1"
                                            style={{
                                              color: wmColor,
                                              opacity: wmOpacity,
                                              transform: `rotate(${-wmRotation}deg)`,
                                              fontSize: `${Math.max(10, Math.min(28, Math.round(wmFontSize * 0.32)))}px`,
                                            }}
                                          >
                                            {wmText}
                                          </span>
                                        </div>
                                      )
                                    ) : null
                                  )}

                                  {/* LIVE OVERLAY 2.5: Live Visual Crop Margin Frame (iLovePDF Style) */}
                                  {activeTool === 'crop_margins' && (() => {
                                    const topPct = Math.min(45, (cropMargins.topMm / 297) * 100);
                                    const bottomPct = Math.min(45, (cropMargins.bottomMm / 297) * 100);
                                    const leftPct = Math.min(45, (cropMargins.leftMm / 210) * 100);
                                    const rightPct = Math.min(45, (cropMargins.rightMm / 210) * 100);
                                    return (
                                      <div className="absolute inset-0 z-10 pointer-events-none">
                                        {/* Trimmed outer zones (red tint) */}
                                        {topPct > 0 && <div className="absolute top-0 left-0 right-0 bg-rose-500/35" style={{ height: `${topPct}%` }} />}
                                        {bottomPct > 0 && <div className="absolute bottom-0 left-0 right-0 bg-rose-500/35" style={{ height: `${bottomPct}%` }} />}
                                        {leftPct > 0 && <div className="absolute left-0 bg-rose-500/35" style={{ top: `${topPct}%`, bottom: `${bottomPct}%`, width: `${leftPct}%` }} />}
                                        {rightPct > 0 && <div className="absolute right-0 bg-rose-500/35" style={{ top: `${topPct}%`, bottom: `${bottomPct}%`, width: `${rightPct}%` }} />}
                                        {/* Kept inner area dashed frame */}
                                        <div
                                          className="absolute border-2 border-dashed border-emerald-500 shadow-[inset_0_0_0_1px_rgba(255,255,255,0.6)]"
                                          style={{
                                            top: `${topPct}%`,
                                            bottom: `${bottomPct}%`,
                                            left: `${leftPct}%`,
                                            right: `${rightPct}%`,
                                          }}
                                        />
                                      </div>
                                    );
                                  })()}

                                  {/* LIVE OVERLAY 3: Delete Page Red Overlay */}
                                  {activeTool === 'delete' && isSelected && (
                                    <div className="absolute inset-0 z-10 bg-rose-500/15 flex items-center justify-center">
                                      <div className="w-10 h-10 rounded-full bg-rose-600 text-white flex items-center justify-center shadow-md">
                                        <Trash2 size={18} aria-hidden="true" />
                                      </div>
                                    </div>
                                  )}

                                  {/* LIVE OVERLAY 4: Remove Blank Page Checkmark Overlay */}
                                  {activeTool === 'remove_blank' && isSelected && (
                                    <div className="absolute inset-0 z-10 bg-emerald-500/15 flex flex-col items-center justify-center gap-1.5">
                                      <div className="w-11 h-11 rounded-full bg-emerald-500 text-white flex items-center justify-center shadow-md border-2 border-white">
                                        <Check size={22} strokeWidth={3} aria-hidden="true" />
                                      </div>
                                      <span className="px-2 py-0.5 rounded-full bg-emerald-600/95 text-white text-[10px] font-bold shadow-xs">
                                        หน้าว่าง • จะลบ
                                      </span>
                                    </div>
                                  )}
                                </div>

                                {/* Centered Label Underneath Paper Sheet */}
                                <div className="mt-3 text-center w-full px-1">
                                  {(activeTool as string) === 'organize' ? (
                                    <div>
                                      <p className="text-xs font-bold text-sky-800">
                                        ลำดับใหม่ #{slotIndex + 1}
                                      </p>
                                      <p className="text-[10px] font-medium text-slate-500 mt-0.5">
                                        หน้าต้นฉบับ: หน้า {pageNumber}
                                      </p>
                                    </div>
                                  ) : (
                                    <>
                                      <p className="text-xs font-semibold text-slate-700 truncate" title={files[0].name}>
                                        {numPages === 1 ? files[0].name : `หน้า ${pageNumber}`}
                                      </p>
                                      {numPages && numPages > 1 && (
                                        <p className="text-[10px] text-slate-400 truncate mt-0.5" title={files[0].name}>
                                          {files[0].name}
                                        </p>
                                      )}
                                    </>
                                  )}
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      </Document>
                    </div>
                  )}

                  {/* Converted Images Output Gallery (For PDF to Images) */}
                  {activeTool === 'pdf_to_img' && p2iImages.length > 0 && (
                    <div className="bg-[#f5f4f9] border border-purple-200/70 rounded-3xl p-5 md:p-6">
                      <div className="flex justify-between items-center mb-5 pb-3.5 border-b border-slate-200/80">
                        <h4 className="font-extrabold text-slate-900 text-xs md:text-sm flex items-center gap-1.5">
                          <CheckCircle2 size={16} className="text-emerald-600" aria-hidden="true" />
                          <span>รูปภาพที่แปลงเสร็จเรียบร้อย ({p2iImages.length} หน้า)</span>
                        </h4>
                        {p2iZipBlob && (
                          <button
                            type="button"
                            onClick={() => downloadBlob(p2iZipBlob, 'images_pdf.zip')}
                            className={`text-xs px-3.5 py-2 rounded-xl font-bold flex items-center gap-1.5 transition-all cursor-pointer ${activeTheme.btn}`}
                          >
                            <Archive size={14} aria-hidden="true" /> ดาวน์โหลดทั้งหมดเป็น ZIP
                          </button>
                        )}
                      </div>
                      <div className="grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-4 gap-5">
                        {p2iImages.map(img => (
                          <div
                            key={img.name}
                            className="bg-white rounded-2xl p-5 shadow-[0_2px_12px_rgba(15,23,42,0.06)] flex flex-col items-center"
                          >
                            <div className="w-[140px] h-[196px] bg-white shadow-[0_2px_10px_rgba(0,0,0,0.10)] border border-slate-200/80 flex items-center justify-center overflow-hidden mb-3">
                              <img
                                src={img.dataUrl}
                                alt={img.name}
                                className="w-full h-full object-contain"
                              />
                            </div>
                            <p className="text-xs font-semibold text-slate-700 truncate w-full text-center" title={img.name}>
                              {img.name}
                            </p>
                            <button
                              type="button"
                              onClick={() => downloadBlob(img.blob, img.name)}
                              className="mt-3 w-full py-1.5 text-xs bg-teal-50 border border-teal-200 hover:bg-teal-600 hover:text-white rounded-xl text-teal-800 font-bold transition-colors flex items-center justify-center gap-1 cursor-pointer"
                            >
                              <Download size={12} aria-hidden="true" /> ดาวน์โหลดรูปนี้
                            </button>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                </div>
              )}
            </div>
          </main>

          {/* PANE 3: RIGHT LIVE SETTINGS INSPECTOR & ACTION DOCK (ซ่อนในโหมดใบเสนอราคา — ปุ่มดาวน์โหลดอยู่ในฟอร์มแล้ว) */}
          {activeTool !== 'quotation_maker' && (
          <aside className="w-full md:w-[270px] lg:w-[310px] xl:w-[350px] shrink-0 bg-white border-t md:border-t-0 md:border-l border-slate-200/90 flex flex-col md:h-full md:min-h-0">
            {/* Inspector Header */}
            <div className="px-4 sm:px-5 py-3.5 sm:py-4 border-b border-slate-200/80 flex items-center justify-between shrink-0">
              <div className="flex items-center gap-2">
                <div className={`w-7 h-7 rounded-lg ${activeTheme.softBg} ${activeTheme.text} flex items-center justify-center`}>
                  <Sliders size={14} aria-hidden="true" />
                </div>
                <div>
                  <h2 className="text-xs font-extrabold text-slate-900">ตั้งค่าเครื่องมือ</h2>
                  <p className="text-[10px] text-slate-500">
                    {isMergeFilesMode
                      ? 'รวมเป็นไฟล์ PDF'
                      : isMergePagesMode
                      ? 'รวมเป็นหน้า / จัดเรียงหน้า'
                      : currentToolMeta.step2Label}
                  </p>
                </div>
              </div>
              <span className={`text-[10px] font-mono font-bold px-2 py-0.5 rounded-full border ${activeTheme.pill}`}>
                {isMergePagesMode && organizeDocPages.length > 0
                  ? `${organizeDocPages.length} หน้า`
                  : files.length > 0
                  ? `${files.length} ไฟล์`
                  : 'พร้อมทำงาน'}
              </span>
            </div>

            {/* Inspector Scrollable Controls Body */}
            <div className="md:flex-1 md:overflow-y-auto p-4 sm:p-5 space-y-5 text-xs md:min-h-0">

              {/* 2. MERGE & ORGANIZE PDF INSPECTOR (เมนูเลือกโหมดฝั่งขวา: รวมเป็นไฟล์ / รวมเป็นหน้า) */}
              {activeTool === 'merge' && (
                <div className="space-y-4">
                  {/* เมนูเลือกโหมดฝั่งขวา */}
                  <div className="space-y-2">
                    <span className="block font-extrabold text-slate-800 text-xs">รูปแบบการรวมเอกสาร</span>
                    <div className="grid grid-cols-2 gap-2">
                      <button
                        type="button"
                        onClick={() => setMergeMode('files')}
                        className={`p-3 rounded-2xl border text-left transition-all cursor-pointer flex flex-col gap-1 ${
                          mergeMode === 'files'
                            ? 'bg-purple-50 border-purple-400 text-purple-950 ring-1 ring-purple-400 shadow-xs'
                            : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50 hover:border-slate-300'
                        }`}
                      >
                        <div className="flex items-center gap-1.5 font-extrabold text-xs">
                          <Layers size={14} className={mergeMode === 'files' ? 'text-purple-500' : 'text-slate-400'} />
                          <span>รวมเป็นไฟล์</span>
                        </div>
                        <span className="text-[10px] leading-snug opacity-80">
                          ต่อไฟล์ PDF ทั้งฉบับ ลากสลับลำดับไฟล์
                        </span>
                      </button>

                      <button
                        type="button"
                        onClick={() => setMergeMode('pages')}
                        className={`p-3 rounded-2xl border text-left transition-all cursor-pointer flex flex-col gap-1 ${
                          mergeMode === 'pages'
                            ? 'bg-purple-50 border-purple-400 text-purple-950 ring-1 ring-purple-400 shadow-xs'
                            : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50 hover:border-slate-300'
                        }`}
                      >
                        <div className="flex items-center gap-1.5 font-extrabold text-xs">
                          <ArrowUpDown size={14} className={mergeMode === 'pages' ? 'text-purple-500' : 'text-slate-400'} />
                          <span>รวมเป็นหน้า</span>
                        </div>
                        <span className="text-[10px] leading-snug opacity-80">
                          ลากสลับ ลบ หมุน แทรกทีละหน้าอิสระ
                        </span>
                      </button>
                    </div>
                  </div>

                  {/* ตัวเลือกและข้อมูลของโหมด: รวมเป็นไฟล์ PDF */}
                  {mergeMode === 'files' && (
                    <div className="space-y-4 pt-2 border-t border-slate-100">
                      <div className={`p-4 ${activeTheme.softBg} border ${activeTheme.border} rounded-2xl space-y-1.5`}>
                        <span className="block font-extrabold text-slate-900">รวมเป็นไฟล์ PDF หลายฉบับ</span>
                        <p className="text-slate-600 leading-relaxed">
                          เลือกไฟล์ PDF ตั้งแต่ 2 ไฟล์ขึ้นไป ระบบจะนำทุกหน้ามาต่อกันตามลำดับไฟล์ที่คุณจัดเรียงไว้
                        </p>
                      </div>
                      <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-xl flex items-center justify-between">
                        <span className="font-semibold text-slate-600">จำนวนไฟล์ที่เลือกแล้ว</span>
                        <span className={`font-mono font-extrabold text-sm ${activeTheme.text}`}>{files.length} ไฟล์</span>
                      </div>
                    </div>
                  )}

                  {/* ตัวเลือกและข้อมูลของโหมด: รวมเป็นหน้า PDF (ฟังก์ชันจัดเรียง PDF เดิม) */}
                  {mergeMode === 'pages' && (
                    <div className="space-y-4 pt-2 border-t border-slate-100">
                      <div className={`p-3.5 ${activeTheme.softBg} border ${activeTheme.border} rounded-2xl space-y-1.5`}>
                        <p className="font-extrabold text-purple-950 flex items-center gap-1.5 text-xs">
                          <GripHorizontal size={14} className="text-purple-500" /> รวมและจัดเรียงทีละหน้าได้อิสระ
                        </p>
                        <p className="text-slate-600 text-[11px] leading-relaxed">
                          ลากการ์ดหน้าเอกสารเพื่อสลับลำดับ ลบ หมุน หรือใช้ปุ่ม + เพื่อแทรกหน้า PDF และรูปภาพใหม่ได้ทันที
                        </p>
                      </div>

                      {/* Document & Page Count Summary */}
                      <div className="p-3.5 bg-slate-50 border border-slate-200 rounded-xl flex items-center justify-between">
                        <span className="font-semibold text-slate-600">จำนวนหน้ารวมในเอกสาร</span>
                        <span className="font-mono font-extrabold text-sm text-purple-700">{organizeDocPages.length} หน้า</span>
                      </div>

                      {/* Image Fit Policy Options */}
                      <div className="pt-2 border-t border-slate-100 space-y-2">
                        <label className="block font-bold text-slate-800 text-xs">
                          ขนาดหน้ากระดาษเมื่อแทรกรูปภาพ
                        </label>
                        <div className="grid grid-cols-2 gap-2 text-xs">
                          <button
                            type="button"
                            onClick={() => setOrganizeImageFitPolicy('fit_a4')}
                            className={`p-2.5 rounded-xl border text-left font-semibold transition-all cursor-pointer ${
                              organizeImageFitPolicy === 'fit_a4'
                                ? 'bg-purple-50 border-purple-400 text-purple-900 ring-1 ring-purple-400'
                                : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                            }`}
                          >
                            <div className="font-bold">ขนาด A4 มาตรฐาน</div>
                            <div className="text-[10px] text-slate-400 mt-0.5">ปรับพอดีหน้า รักษาอัตราส่วน</div>
                          </button>
                          <button
                            type="button"
                            onClick={() => setOrganizeImageFitPolicy('original_size')}
                            className={`p-2.5 rounded-xl border text-left font-semibold transition-all cursor-pointer ${
                              organizeImageFitPolicy === 'original_size'
                                ? 'bg-purple-50 border-purple-400 text-purple-900 ring-1 ring-purple-400'
                                : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                            }`}
                          >
                            <div className="font-bold">ขนาดต้นฉบับ</div>
                            <div className="text-[10px] text-slate-400 mt-0.5">ตามสัดส่วนพิกเซลของภาพ</div>
                          </button>
                        </div>
                      </div>

                      {/* History Action Buttons */}
                      <div className="pt-2 border-t border-slate-100 space-y-2">
                        <span className="block font-bold text-slate-700 text-[11px]">จัดการประวัติการแก้ไข</span>
                        <div className="grid grid-cols-2 gap-2">
                          <button
                            type="button"
                            disabled={organizeHistory.past.length === 0}
                            onClick={handleUndoOrganize}
                            className="py-2 px-3 bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl font-bold flex items-center justify-center gap-1.5 transition-colors cursor-pointer disabled:opacity-40 shadow-2xs"
                          >
                            <Undo2 size={13} /> ย้อนกลับ (Undo)
                          </button>
                          <button
                            type="button"
                            disabled={organizeHistory.future.length === 0}
                            onClick={handleRedoOrganize}
                            className="py-2 px-3 bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl font-bold flex items-center justify-center gap-1.5 transition-colors cursor-pointer disabled:opacity-40 shadow-2xs"
                          >
                            <Redo2 size={13} /> ทำซ้ำ (Redo)
                          </button>
                        </div>
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* 3. SPLIT PDF INSPECTOR (iLovePDF 3-Mode Standard) */}
              {activeTool === 'split' && (
                <div className="space-y-4">
                  <div>
                    <span className="block font-bold text-slate-800 mb-1.5">รูปแบบการแยกหน้า (Split Mode)</span>
                    <div className="grid grid-cols-3 gap-1.5 bg-slate-100 p-1 rounded-xl border border-slate-200">
                      {[
                        { id: 'ranges', label: 'ช่วงหน้า' },
                        { id: 'fixed', label: 'ทุก N หน้า' },
                        { id: 'burst', label: 'แยกทุกหน้า' },
                      ].map(m => (
                        <button
                          key={m.id}
                          type="button"
                          onClick={() => setSplitMode(m.id as 'ranges' | 'fixed' | 'burst')}
                          className={`py-1.5 px-2 rounded-lg text-[11px] font-bold transition-all cursor-pointer ${
                            splitMode === m.id
                              ? 'bg-sky-600 text-white shadow-xs'
                              : 'text-slate-600 hover:bg-white'
                          }`}
                        >
                          {m.label}
                        </button>
                      ))}
                    </div>
                  </div>

                  {splitMode === 'ranges' && (
                    <div className="space-y-2.5">
                      <div>
                        <label htmlFor="split-ranges-input" className="block font-bold text-slate-800 mb-1.5">
                          หมายเลขหน้าหรือช่วงหน้าที่ต้องการแยก
                        </label>
                        <input
                          id="split-ranges-input"
                          type="text"
                          value={rangesStr}
                          onChange={e => setRangesStr(e.target.value)}
                          placeholder="เช่น 1-2, 5 หรือคลิกที่รูปหน้า"
                          className="w-full border border-slate-200 rounded-xl p-2.5 text-xs font-mono focus:outline-none focus:border-sky-500 bg-slate-50 focus:bg-white transition-colors"
                        />
                        <p className="text-[11px] text-slate-500 mt-1.5 leading-relaxed">
                          หากมีเพียง 1 ช่วง (เช่น <code>1-2</code>) ระบบจะดาวน์โหลดเป็นไฟล์ <code>.pdf</code> ทันที! หากมีหลายช่วงจะรวมเป็น <code>.zip</code>
                        </p>
                      </div>
                      <label className="flex items-center gap-2 p-2.5 rounded-xl bg-sky-50/70 border border-sky-200/80 cursor-pointer text-[11px] font-semibold text-sky-950">
                        <input
                          type="checkbox"
                          checked={splitMergeRanges}
                          onChange={e => setSplitMergeRanges(e.target.checked)}
                          className="accent-sky-600 rounded"
                        />
                        <span>รวมทุกช่วงที่เลือกให้เป็นไฟล์ PDF เดียว</span>
                      </label>
                    </div>
                  )}

                  {splitMode === 'fixed' && (
                    <div className="space-y-2.5">
                      <label htmlFor="split-fixed-input" className="block font-bold text-slate-800">
                        แบ่งเอกสารออกเป็นชุด ชุดละกี่หน้า
                      </label>
                      <div className="grid grid-cols-4 gap-1.5">
                        {[1, 2, 5, 10].map(n => (
                          <button
                            key={n}
                            type="button"
                            onClick={() => setSplitFixedEvery(n)}
                            className={`py-1.5 rounded-lg text-xs font-bold border transition cursor-pointer ${
                              splitFixedEvery === n
                                ? 'bg-sky-600 text-white border-sky-600'
                                : 'bg-white text-slate-700 border-slate-200 hover:bg-sky-50'
                            }`}
                          >
                            {n} หน้า
                          </button>
                        ))}
                      </div>
                      <input
                        id="split-fixed-input"
                        type="number"
                        min={1}
                        max={numPages || 500}
                        value={splitFixedEvery}
                        onFocus={e => e.target.select()}
                        onChange={e => setSplitFixedEvery(Math.max(1, parseInt(e.target.value, 10) || 1))}
                        className="w-full border border-slate-200 rounded-xl p-2.5 text-sm font-mono font-bold bg-slate-50 focus:bg-white focus:border-sky-500"
                      />
                      <p className="text-[11px] text-slate-500 leading-relaxed">
                        {numPages
                          ? `จากทั้งหมด ${numPages} หน้า จะถูกแบ่งเป็น ${Math.ceil(numPages / Math.max(1, splitFixedEvery))} ไฟล์ย่อย`
                          : 'เช่น ใส่ 2 สำหรับเอกสาร 6 หน้า จะได้ 3 ไฟล์ย่อย (หน้า 1-2, 3-4, 5-6)'}
                      </p>
                    </div>
                  )}

                  {splitMode === 'burst' && (
                    <div className="p-3.5 bg-sky-50 border border-sky-200/80 rounded-2xl space-y-1.5">
                      <p className="font-extrabold text-sky-950 text-xs">แยกทุกหน้าเป็นไฟล์ PDF เดี่ยว</p>
                      <p className="text-[11px] text-slate-600 leading-relaxed">
                        {numPages
                          ? `ระบบจะแยกเอกสารทั้งหมด ${numPages} หน้า ออกเป็นไฟล์เดี่ยว ${numPages} ไฟล์ บรรจุในไฟล์ ZIP พร้อมใช้งานทันที`
                          : 'ระบบจะแยกทุกหน้าในเอกสารออกเป็นไฟล์ PDF เดี่ยว 1 หน้าต่อ 1 ไฟล์'}
                      </p>
                    </div>
                  )}
                </div>
              )}

              {/* 3.1 BURST PDF INSPECTOR */}
              {activeTool === 'burst' && (
                <div className="space-y-4">
                  <div className="p-3.5 bg-rose-50 border border-rose-200/80 rounded-2xl space-y-2">
                    <p className="font-extrabold text-rose-950 text-xs flex items-center gap-1.5">
                      <Scissors size={14} className="text-rose-600" /> แตกทุกหน้าออกเป็น 1 ไฟล์เดี่ยวทันที
                    </p>
                    <p className="text-slate-600 text-[11px] leading-relaxed">
                      ระบบจะตัดแยกหน้าทั้งหมดในไฟล์ PDF ฉบับนี้ออกเป็นไฟล์เดี่ยวๆ ให้ครบทุกหน้า (เช่น เอกสาร 100 หน้า จะแตกเป็น 100 ไฟล์) พร้อมตั้งชื่อไฟล์ตามลำดับหน้าและบรรจุเป็นไฟล์ ZIP ดาวน์โหลดใน 1 วินาที
                    </p>
                  </div>
                  {numPages && (
                    <div className="flex items-center justify-between p-3 bg-slate-50 rounded-xl border border-slate-200 text-xs">
                      <span className="font-semibold text-slate-700">จำนวนหน้าทั้งหมดที่ตรวจพบ:</span>
                      <span className="font-mono font-extrabold text-rose-600 bg-rose-100 px-2 py-0.5 rounded-lg">
                        {numPages} หน้า ({numPages} ไฟล์)
                      </span>
                    </div>
                  )}
                </div>
              )}

              {/* 4. DELETE PAGES INSPECTOR */}
              {activeTool === 'delete' && (
                <div className="space-y-4">
                  <div>
                    <label htmlFor="delete-pages-input" className="block font-bold text-slate-800 mb-1.5">
                      หมายเลขหน้าที่ต้องการลบออก
                    </label>
                    <input
                      id="delete-pages-input"
                      type="text"
                      value={deleteStr}
                      onChange={e => setDeleteStr(e.target.value)}
                      placeholder="เช่น 1, 3 (หรือคลิกที่รูปหน้า)"
                      className="w-full border border-slate-200 rounded-xl p-2.5 text-xs font-mono focus:outline-none focus:border-sky-500 bg-slate-50 focus:bg-white transition-colors"
                    />
                    <p className="text-[11px] text-slate-500 mt-2 leading-relaxed">
                      หน้าที่ระบุจะถูกตัดออกจากเอกสาร และรันลำดับหน้าส่วนที่เหลือใหม่โดยอัตโนมัติ
                    </p>
                  </div>
                </div>
              )}

              {/* 6. ROTATE PAGES INSPECTOR */}
              {activeTool === 'rotate' && (
                <div className="space-y-4">
                  <div>
                    <span className="block font-bold text-slate-800 mb-2">หมุนปรับทิศทางทั้งเอกสาร</span>
                    <div className="grid grid-cols-2 gap-2">
                      <button
                        type="button"
                        disabled={files.length === 0}
                        onClick={() => rotateAllPages(90)}
                        className="py-2.5 px-3 bg-sky-50 hover:bg-sky-600 hover:text-white disabled:opacity-40 text-sky-900 border border-sky-200 rounded-xl font-bold flex items-center justify-center gap-1.5 transition-colors cursor-pointer"
                      >
                        <RotateCw size={13} aria-hidden="true" /> หมุนขวา +90°
                      </button>
                      <button
                        type="button"
                        disabled={files.length === 0}
                        onClick={() => rotateAllPages(-90)}
                        className="py-2.5 px-3 bg-sky-50 hover:bg-sky-600 hover:text-white disabled:opacity-40 text-sky-900 border border-sky-200 rounded-xl font-bold flex items-center justify-center gap-1.5 transition-colors cursor-pointer"
                      >
                        <RotateCcw size={13} aria-hidden="true" /> หมุนซ้าย -90°
                      </button>
                    </div>
                  </div>
                  <p className="text-[11px] text-slate-500 leading-relaxed">
                    สามารถคลิกที่รูปแต่ละหน้าในพื้นที่แสดงเอกสารตรงกลางเพื่อหมุนเฉพาะบางหน้าได้
                  </p>
                </div>
              )}

              {/* 7. IMAGES TO PDF INSPECTOR */}
              {activeTool === 'img_to_pdf' && (
                <div className="space-y-4">
                  <div>
                    <span className="block font-bold text-slate-800 mb-2">ขนาดหน้ากระดาษ PDF</span>
                    <div className="space-y-2">
                      <label
                        className={`flex items-start gap-2.5 p-3.5 rounded-2xl border cursor-pointer transition-all ${
                          imgPageSize === 'fit_a4'
                            ? `${activeTheme.softBg} ${activeTheme.border} ring-2 ring-teal-500/20`
                            : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                        }`}
                      >
                        <input
                          type="radio"
                          name="imgPageSize"
                          value="fit_a4"
                          checked={imgPageSize === 'fit_a4'}
                          onChange={() => setImgPageSize('fit_a4')}
                          className="mt-0.5 accent-teal-600"
                        />
                        <div>
                          <div className="font-bold text-slate-900">พอดีกระดาษมาตรฐาน A4</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            จัดกึ่งกลางและปรับสัดส่วนให้พิมพ์ลง A4 ได้ทันที
                          </div>
                        </div>
                      </label>

                      <label
                        className={`flex items-start gap-2.5 p-3.5 rounded-2xl border cursor-pointer transition-all ${
                          imgPageSize === 'original'
                            ? `${activeTheme.softBg} ${activeTheme.border} ring-2 ring-teal-500/20`
                            : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                        }`}
                      >
                        <input
                          type="radio"
                          name="imgPageSize"
                          value="original"
                          checked={imgPageSize === 'original'}
                          onChange={() => setImgPageSize('original')}
                          className="mt-0.5 accent-teal-600"
                        />
                        <div>
                          <div className="font-bold text-slate-900">ขนาดตามสัดส่วนภาพจริง (Original)</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            ความกว้างและความสูงของหน้าเท่ากับขนาดภาพต้นฉบับ
                          </div>
                        </div>
                      </label>
                    </div>
                  </div>
                </div>
              )}

              {/* 8. PDF TO IMAGES INSPECTOR */}
              {activeTool === 'pdf_to_img' && (
                <div className="space-y-4">
                  <div>
                    <span className="block font-bold text-slate-800 mb-2">นามสกุลไฟล์ภาพ (Format)</span>
                    <div className="grid grid-cols-2 gap-2">
                      {[
                        { id: 'png', label: 'PNG (คมชัดสูงสุด)' },
                        { id: 'jpeg', label: 'JPG (ขนาดเล็ก)' },
                      ].map(fmt => (
                        <button
                          key={fmt.id}
                          type="button"
                          onClick={() => setP2iFormat(fmt.id as 'png' | 'jpeg')}
                          className={`py-2.5 px-3 rounded-xl border font-bold text-center cursor-pointer transition-all ${
                            p2iFormat === fmt.id
                              ? `${activeTheme.softBg} ${activeTheme.border} ${activeTheme.text} shadow-2xs`
                              : 'bg-slate-50 text-slate-600 border-slate-200 hover:bg-white'
                          }`}
                        >
                          {fmt.label}
                        </button>
                      ))}
                    </div>
                  </div>

                  <div>
                    <span className="block font-bold text-slate-800 mb-2">ความละเอียดภาพ (Resolution)</span>
                    <div className="grid grid-cols-2 gap-2">
                      {[
                        { scale: 1.5, label: '150 DPI (มาตรฐาน)' },
                        { scale: 2.5, label: '300 DPI (คมชัดสูง)' },
                      ].map(res => (
                        <button
                          key={res.scale}
                          type="button"
                          onClick={() => setP2iScale(res.scale)}
                          className={`py-2.5 px-3 rounded-xl border font-bold text-center cursor-pointer transition-all ${
                            p2iScale === res.scale
                              ? `${activeTheme.softBg} ${activeTheme.border} ${activeTheme.text} shadow-2xs`
                              : 'bg-slate-50 text-slate-600 border-slate-200 hover:bg-white'
                          }`}
                        >
                          {res.label}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              )}

              {/* 9. COMPRESS PDF INSPECTOR (iLovePDF 3-Level Compression) */}
              {activeTool === 'compress' && (
                <div className="space-y-4">
                  <div>
                    <span className="block font-bold text-slate-800 mb-2">ระดับการบีบอัด (Compression Level)</span>
                    <div className="space-y-2">
                      <label
                        className={`flex items-start gap-2.5 p-3 rounded-2xl border cursor-pointer transition-all ${
                          compressLevel === 'extreme'
                            ? `${activeTheme.softBg} ${activeTheme.border} ring-2 ring-teal-500/20`
                            : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                        }`}
                      >
                        <input
                          type="radio"
                          name="compressLevel"
                          value="extreme"
                          checked={compressLevel === 'extreme'}
                          onChange={() => setCompressLevel('extreme')}
                          className="mt-0.5 accent-teal-600"
                        />
                        <div>
                          <div className="font-bold text-slate-900">บีบอัดสุดขีด (Extreme Compression)</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            ขนาดไฟล์เล็กที่สุด ลดความละเอียดภาพ เหมาะสำหรับอัปโหลดเว็บราชการที่จำกัดขนาดเข้มงวด
                          </div>
                        </div>
                      </label>

                      <label
                        className={`flex items-start gap-2.5 p-3 rounded-2xl border cursor-pointer transition-all ${
                          compressLevel === 'strong'
                            ? `${activeTheme.softBg} ${activeTheme.border} ring-2 ring-teal-500/20`
                            : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                        }`}
                      >
                        <input
                          type="radio"
                          name="compressLevel"
                          value="strong"
                          checked={compressLevel === 'strong'}
                          onChange={() => setCompressLevel('strong')}
                          className="mt-0.5 accent-teal-600"
                        />
                        <div>
                          <div className="font-bold text-slate-900 flex items-center gap-1.5">
                            <span>บีบอัดสมดุล (Recommended)</span>
                            <span className="text-[9px] px-1.5 py-0.5 rounded bg-teal-600 text-white font-bold">แนะนำ</span>
                          </div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            ลดขนาดได้มากพร้อมคงความคมชัดให้อ่านและพิมพ์ได้สวยงาม
                          </div>
                        </div>
                      </label>

                      <label
                        className={`flex items-start gap-2.5 p-3 rounded-2xl border cursor-pointer transition-all ${
                          compressLevel === 'basic'
                            ? `${activeTheme.softBg} ${activeTheme.border} ring-2 ring-teal-500/20`
                            : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                        }`}
                      >
                        <input
                          type="radio"
                          name="compressLevel"
                          value="basic"
                          checked={compressLevel === 'basic'}
                          onChange={() => setCompressLevel('basic')}
                          className="mt-0.5 accent-teal-600"
                        />
                        <div>
                          <div className="font-bold text-slate-900">บีบอัดเบา / Lossless (คงความคมชัด 100%)</div>
                          <div className="text-[11px] text-slate-500 mt-0.5">
                            จัดโครงสร้าง Object Streams โดยไม่ลดความละเอียดตัวอักษร เหมาะกับสัญญาและงบการเงิน
                          </div>
                        </div>
                      </label>
                    </div>
                  </div>

                  {compressResult && (
                    <div className="p-4 bg-emerald-50 border border-emerald-200 rounded-2xl text-emerald-950 space-y-1">
                      <div className="font-extrabold flex items-center justify-between">
                        <span>ลดขนาดไฟล์สำเร็จ!</span>
                        <span className="bg-emerald-600 text-white px-2 py-0.5 rounded-full text-[10px] font-mono">
                          -{compressResult.ratio}%
                        </span>
                      </div>
                      <div className="text-[11px] font-mono text-emerald-800">
                        {formatFileSize(compressResult.originalSize)} → {formatFileSize(compressResult.compressedSize)}
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* CROP MARGINS INSPECTOR (With Live Visual Frame Preview & Presets) */}
              {activeTool === 'crop_margins' && (
                <div className="space-y-4">
                  <div className="p-3 bg-emerald-50 rounded-xl border border-emerald-200 text-xs text-emerald-950 leading-relaxed">
                    ✂️ <strong>พรีวิวกรอบตัดขอบแบบสด:</strong> พื้นที่สีแดงบนตัวอย่างเอกสารด้านซ้ายคือขอบที่จะถูกตัดออก และเส้นประสีเขียวคือเนื้อหาที่เก็บไว้
                  </div>
                  <div>
                    <span className="block text-[11px] font-bold text-slate-600 mb-1.5">ค่าลัดมาตรฐาน (Quick Presets)</span>
                    <div className="grid grid-cols-4 gap-1.5">
                      {[0, 10, 20, 30].map(mm => (
                        <button
                          key={mm}
                          type="button"
                          onClick={() => setCropMargins({ topMm: mm, bottomMm: mm, leftMm: mm, rightMm: mm })}
                          className="py-1.5 px-2 rounded-lg text-[11px] font-bold bg-slate-100 hover:bg-sky-100 hover:text-sky-800 text-slate-700 border border-slate-200 transition cursor-pointer"
                        >
                          {mm === 0 ? 'รีเซ็ต' : `${mm} มม.`}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">ขอบบน (Top mm)</label>
                      <input
                        type="number"
                        min="0"
                        max="100"
                        value={cropMargins.topMm}
                        onChange={(e) => setCropMargins(prev => ({ ...prev, topMm: Number(e.target.value) || 0 }))}
                        className="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm font-semibold"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">ขอบล่าง (Bottom mm)</label>
                      <input
                        type="number"
                        min="0"
                        max="100"
                        value={cropMargins.bottomMm}
                        onChange={(e) => setCropMargins(prev => ({ ...prev, bottomMm: Number(e.target.value) || 0 }))}
                        className="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm font-semibold"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">ขอบซ้าย (Left mm)</label>
                      <input
                        type="number"
                        min="0"
                        max="100"
                        value={cropMargins.leftMm}
                        onChange={(e) => setCropMargins(prev => ({ ...prev, leftMm: Number(e.target.value) || 0 }))}
                        className="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm font-semibold"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">ขอบขวา (Right mm)</label>
                      <input
                        type="number"
                        min="0"
                        max="100"
                        value={cropMargins.rightMm}
                        onChange={(e) => setCropMargins(prev => ({ ...prev, rightMm: Number(e.target.value) || 0 }))}
                        className="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm font-semibold"
                      />
                    </div>
                  </div>
                </div>
              )}

              {/* REMOVE BLANK PAGES INSPECTOR */}
              {activeTool === 'remove_blank' && (
                <div className="space-y-4">
                  <div className={`p-4 ${activeTheme.softBg} rounded-2xl border ${activeTheme.border} text-xs text-purple-950 leading-relaxed`}>
                    ✨ <strong>ตรวจจับหน้าขาวอัตโนมัติ:</strong> ระบบจะสแกนและติ๊กเครื่องหมายถูก <span className="inline-flex items-center justify-center w-4 h-4 rounded-full bg-emerald-500 text-white align-text-bottom"><Check size={10} strokeWidth={3} /></span> เฉพาะหน้าว่างเปล่าให้อัตโนมัติ (หน้าที่มีเนื้อหาจะไม่ถูกลบ) คุณสามารถคลิกหน้าว่างเพื่อยกเลิกการลบเฉพาะหน้าได้
                  </div>
                  {files.length > 0 && (
                    <div className="p-4 bg-white rounded-2xl border border-slate-200 text-xs space-y-2.5">
                      <div className="font-bold text-slate-800 flex items-center justify-between">
                        <span>ผลการตรวจจับหน้าว่าง</span>
                        {!isScanningBlanks && (
                          <span className={`font-mono font-extrabold text-[11px] px-2 py-0.5 rounded-full ${
                            selectedPages.length > 0
                              ? 'bg-emerald-100 text-emerald-800'
                              : 'bg-slate-100 text-slate-600'
                          }`}>
                            {selectedPages.length} หน้า
                          </span>
                        )}
                      </div>
                      {isScanningBlanks ? (
                        <div className="flex items-center gap-2 text-purple-700 font-semibold py-1">
                          <RefreshCw size={14} className="animate-spin" />
                          <span>กำลังสแกนหน้าว่างในเอกสาร...</span>
                        </div>
                      ) : selectedPages.length > 0 ? (
                        <>
                          <div className="text-emerald-700 font-semibold leading-relaxed">
                            ✓ หน้าว่างที่จะถูกลบ: {selectedPages.map(p => `หน้า ${p}`).join(', ')}
                          </div>
                          {numPages !== null && (
                            <div className="text-slate-600 pt-1 border-t border-slate-100 flex items-center justify-between">
                              <span>คงเหลือหลังลบ:</span>
                              <span className="font-mono font-bold text-slate-800">
                                {Math.max(1, numPages - selectedPages.length)} หน้า
                              </span>
                            </div>
                          )}
                        </>
                      ) : (
                        <div className="text-slate-500 font-medium">
                          {detectedBlankPages.length > 0
                            ? 'ยกเลิกการเลือกหน้าว่างทั้งหมดแล้ว — คลิกหน้าว่างที่ต้องการลบหรือกดปุ่มเลือกหน้าว่างอัตโนมัติ'
                            : 'ไม่พบหน้าว่างในเอกสารนี้ (ทุกหน้ามีเนื้อหาและจะไม่ถูกลบ)'}
                        </div>
                      )}
                    </div>
                  )}
                  {removeBlankResult && (
                    <div className="p-3.5 bg-emerald-50 rounded-2xl border border-emerald-200 text-xs space-y-1">
                      <div className="font-bold text-emerald-900">ลบหน้าว่างและดาวน์โหลดแล้ว</div>
                      <div className="text-emerald-700">
                        ลบออก {removeBlankResult.removedPages.length} หน้า • คงเหลือ {removeBlankResult.remainingCount} หน้า
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* N-UP INSPECTOR */}
              {activeTool === 'n_up' && (
                <div className="space-y-4">
                  <label className="block text-xs font-bold text-slate-800">เลือกรูปแบบการจัดวาง (Layout)</label>
                  <div className="grid grid-cols-2 gap-3">
                    <button
                      type="button"
                      onClick={() => setNUpLayout('2-up')}
                      className={`p-4 rounded-2xl border text-left transition-all cursor-pointer ${
                        nUpLayout === '2-up'
                          ? 'bg-indigo-50 border-indigo-500 ring-2 ring-indigo-500/20 text-indigo-900'
                          : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                      }`}
                    >
                      <div className="font-bold text-sm">2 หน้าใน 1 แผ่น (2-Up)</div>
                      <div className="text-[11px] text-slate-500 mt-1">กระดาษแนวนอน (A4 Landscape) ซ้าย-ขวา</div>
                    </button>
                    <button
                      type="button"
                      onClick={() => setNUpLayout('4-up')}
                      className={`p-4 rounded-2xl border text-left transition-all cursor-pointer ${
                        nUpLayout === '4-up'
                          ? 'bg-indigo-50 border-indigo-500 ring-2 ring-indigo-500/20 text-indigo-900'
                          : 'bg-white border-slate-200 text-slate-700 hover:border-slate-300'
                      }`}
                    >
                      <div className="font-bold text-sm">4 หน้าใน 1 แผ่น (4-Up)</div>
                      <div className="text-[11px] text-slate-500 mt-1">กระดาษแนวตั้ง (A4 Portrait) ตาราง 2x2</div>
                    </button>
                  </div>
                </div>
              )}

              {/* LONG IMAGE INSPECTOR */}
              {activeTool === 'long_image' && (
                <div className="space-y-4">
                  <div className="p-4 bg-purple-50 rounded-2xl border border-purple-200 text-xs text-purple-900 leading-relaxed">
                    🖼️ <strong>แปลงทุกหน้าต่อกันเป็นรูปภาพยาว:</strong> รวมทุกหน้าของเอกสารออกมาเป็นรูปภาพเดียวในแนวดิ่ง ความละเอียดคมชัดสูง เหมาะสำหรับส่งแชทหรือพิมพ์แบบม้วน
                  </div>
                  {longImageResult && (
                    <div className="space-y-2">
                      <div className="text-xs text-slate-600 font-semibold">
                        สร้างภาพยาวสำเร็จ ({longImageResult.pageCount} หน้า • กว้าง {longImageResult.width}px • สูง {longImageResult.height}px)
                      </div>
                      <a
                        href={longImageResult.url}
                        target="_blank"
                        rel="noreferrer"
                        className="inline-block text-xs text-indigo-600 hover:underline font-bold"
                      >
                        🔍 คลิกดูรูปภาพยาวเต็มจอ
                      </a>
                    </div>
                  )}
                </div>
              )}

              {/* GRAYSCALE INSPECTOR */}
              {activeTool === 'grayscale' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    🖨️ <strong>แปลงเป็นเอกสารขาวดำ (Grayscale):</strong> ระบบจะคำนวณและลดทอนค่าสี RGB ทุกพิกเซลให้กลายเป็นโทนสีเทามาตรฐาน (Luminance BT.601) ช่วยประหยัดหมึกพิมพ์สีและลดภาระเครื่องพิมพ์สำนักงาน
                  </div>
                </div>
              )}

              {/* EXTRACT TEXT INSPECTOR */}
              {activeTool === 'extract_text' && (
                <div className="space-y-4">
                  <div className="p-4 bg-sky-50 rounded-2xl border border-sky-200 text-xs text-sky-900 leading-relaxed">
                    📄 <strong>สกัดตัวหนังสือทั้งหมด:</strong> ระบบจะดึงข้อความจากทุกหน้า เรียงตามลำดับการอ่าน (บน → ล่าง, ซ้าย → ขวา) พร้อมระบุเลขหน้าคั่น — กด "ดูตัวอย่างข้อความ" เพื่อตรวจก่อน หรือกดปุ่มด้านล่างเพื่อดาวน์โหลด <code>.txt</code>
                  </div>
                  <button
                    type="button"
                    data-testid="extract-text-preview"
                    onClick={openTextPreview}
                    disabled={extractBusy || !files[0]}
                    className="w-full font-bold text-sm py-3 px-5 rounded-2xl bg-white border-2 border-sky-300 hover:bg-sky-50 disabled:opacity-60 text-sky-800 shadow-sm flex items-center justify-center gap-2 cursor-pointer"
                  >
                    {extractBusy
                      ? <><RefreshCw size={17} className="animate-spin" /><span>กำลังดึงข้อความ…</span></>
                      : <><Eye size={17} /><span>ดูตัวอย่างข้อความ</span></>}
                  </button>
                  {textPreviewOpen && extractedTextResult && (
                    <TextPreviewModal
                      text={extractedTextResult.text}
                      title="ตัวอย่างข้อความที่ดึงได้"
                      fileName={`${(files[0]?.name || 'document').replace(/\.[^/.]+$/, '')}_text.txt`}
                      summary={`${extractedTextResult.charCount.toLocaleString()} ตัวอักษร • ${extractedTextResult.pageCount} หน้า`}
                      onCopy={copyTextSafe}
                      onDownload={() => downloadExtractedText(extractedTextResult.text)}
                      onClose={closeTextPreview}
                    />
                  )}
                  {extractedTextResult && (
                    <div className="p-4 bg-white rounded-2xl border border-slate-200 text-xs space-y-2.5">
                      <div className="flex items-center justify-between gap-2">
                        <div className="font-bold text-slate-800">สรุปการสกัดข้อความ:</div>
                        <button
                          type="button"
                          onClick={async () => {
                            await copyTextSafe(extractedTextResult.text);
                            setCopiedTextToast(true);
                            setTimeout(() => setCopiedTextToast(false), 2000);
                          }}
                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg bg-sky-50 hover:bg-sky-100 text-sky-800 border border-sky-200 text-[11px] font-bold cursor-pointer"
                        >
                          <Copy size={12} />
                          <span>{copiedTextToast ? 'คัดลอกแล้ว!' : 'คัดลอกทั้งหมด'}</span>
                        </button>
                      </div>
                      <div className="text-emerald-700 font-semibold">
                        ✅ สกัดสำเร็จ {extractedTextResult.charCount.toLocaleString()} ตัวอักษร จากทั้งหมด {extractedTextResult.pageCount} หน้า
                      </div>
                      <div className="max-h-80 overflow-y-auto p-3 bg-slate-50 rounded-xl border border-slate-200 text-[11px] leading-relaxed whitespace-pre-wrap break-words text-slate-700" data-testid="extract-text-full">
                        {extractedTextResult.text}
                      </div>
                      <button
                        type="button"
                        onClick={() => setTextPreviewOpen(true)}
                        className="w-full py-1.5 px-2.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-[11px] flex items-center justify-center gap-1 cursor-pointer"
                      >
                        <Eye size={12} /> เปิดดูแบบเต็มจอ
                      </button>
                    </div>
                  )}
                </div>
              )}

              {/* HEADER & FOOTER INSPECTOR */}
              {activeTool === 'header_footer' && (
                <div className="space-y-4">
                  <div className="p-3 bg-amber-50 rounded-xl border border-amber-200 text-xs text-amber-900">
                    💡 ตัวแปรอัตโนมัติ: <code>{'{page}'}</code> = เลขหน้า, <code>{'{pages}'}</code> = จำนวนหน้าทั้งหมด, <code>{'{date}'}</code> = วันที่ปัจจุบัน
                  </div>
                  <div>
                    <span className="block font-bold text-xs text-slate-800 mb-2">ข้อความหัวกระดาษ (Header)</span>
                    <div className="grid grid-cols-3 gap-2">
                      <input
                        type="text"
                        placeholder="หัวซ้าย..."
                        value={headerFooterOptions.headerLeft || ''}
                        onChange={(e) => setHeaderFooterOptions(prev => ({ ...prev, headerLeft: e.target.value }))}
                        className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-xl"
                      />
                      <input
                        type="text"
                        placeholder="หัวกลาง..."
                        value={headerFooterOptions.headerCenter || ''}
                        onChange={(e) => setHeaderFooterOptions(prev => ({ ...prev, headerCenter: e.target.value }))}
                        className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-xl"
                      />
                      <input
                        type="text"
                        placeholder="หัวขวา..."
                        value={headerFooterOptions.headerRight || ''}
                        onChange={(e) => setHeaderFooterOptions(prev => ({ ...prev, headerRight: e.target.value }))}
                        className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-xl"
                      />
                    </div>
                  </div>
                  <div>
                    <span className="block font-bold text-xs text-slate-800 mb-2">ข้อความท้ายกระดาษ (Footer)</span>
                    <div className="grid grid-cols-3 gap-2">
                      <input
                        type="text"
                        placeholder="ท้ายซ้าย..."
                        value={headerFooterOptions.footerLeft || ''}
                        onChange={(e) => setHeaderFooterOptions(prev => ({ ...prev, footerLeft: e.target.value }))}
                        className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-xl"
                      />
                      <input
                        type="text"
                        placeholder="ท้ายกลาง..."
                        value={headerFooterOptions.footerCenter || ''}
                        onChange={(e) => setHeaderFooterOptions(prev => ({ ...prev, footerCenter: e.target.value }))}
                        className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-xl"
                      />
                      <input
                        type="text"
                        placeholder="ท้ายขวา..."
                        value={headerFooterOptions.footerRight || ''}
                        onChange={(e) => setHeaderFooterOptions(prev => ({ ...prev, footerRight: e.target.value }))}
                        className="px-2.5 py-1.5 text-xs border border-slate-300 rounded-xl"
                      />
                    </div>
                  </div>
                </div>
              )}

              {/* STAMP IMAGE INSPECTOR */}
              {activeTool === 'stamp_image' && (
                <div className="space-y-4">
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1.5">เลือกภาพตรายาง (PNG โปร่งใส หรือ JPG)</label>
                    <input
                      type="file"
                      accept="image/png, image/jpeg"
                      onChange={(e) => {
                        const file = e.target.files?.[0];
                        if (file) {
                          setStampFile(file);
                          setStampPreviewUrl(URL.createObjectURL(file));
                        }
                      }}
                      className="w-full text-xs text-slate-600 file:mr-3 file:py-1.5 file:px-3 file:rounded-xl file:border-0 file:text-xs file:font-bold file:bg-indigo-50 file:text-indigo-700 hover:file:bg-indigo-100 cursor-pointer"
                    />
                  </div>
                  {stampPreviewUrl && (
                    <div className="p-3 bg-slate-50 border border-slate-200 rounded-xl flex items-center gap-3">
                      <img src={stampPreviewUrl} alt="Stamp Preview" className="w-16 h-16 object-contain bg-white rounded border" />
                      <div className="text-xs text-slate-600">
                        <div className="font-bold text-slate-800">{stampFile?.name}</div>
                        <div>ขนาดไฟล์: {formatFileSize(stampFile?.size || 0)}</div>
                      </div>
                    </div>
                  )}
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1.5">ตำแหน่งประทับตรายาง</label>
                    <div className="grid grid-cols-3 gap-2">
                      {[
                        { id: 'top-left', label: 'มุมบนซ้าย' },
                        { id: 'center', label: 'กึ่งกลางหน้า' },
                        { id: 'top-right', label: 'มุมบนขวา' },
                        { id: 'bottom-left', label: 'มุมล่างซ้าย' },
                        { id: 'bottom-right', label: 'มุมล่างขวา' },
                      ].map(pos => (
                        <button
                          key={pos.id}
                          type="button"
                          onClick={() => setStampOptions(prev => ({ ...prev, position: pos.id as any }))}
                          className={`py-2 px-2 rounded-xl text-xs font-bold border transition-all cursor-pointer ${
                            stampOptions.position === pos.id
                              ? 'bg-rose-50 border-rose-500 text-rose-800 ring-2 ring-rose-500/20'
                              : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                          }`}
                        >
                          {pos.label}
                        </button>
                      ))}
                    </div>
                  </div>
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">ขนาดตรายาง ({stampOptions.scalePercent}%)</label>
                      <input
                        type="range"
                        min="10"
                        max="100"
                        value={stampOptions.scalePercent}
                        onChange={(e) => setStampOptions(prev => ({ ...prev, scalePercent: Number(e.target.value) }))}
                        className="w-full accent-rose-600"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-bold text-slate-700 mb-1">ความโปร่งใส ({Math.round(stampOptions.opacity * 100)}%)</label>
                      <input
                        type="range"
                        min="0.1"
                        max="1.0"
                        step="0.05"
                        value={stampOptions.opacity}
                        onChange={(e) => setStampOptions(prev => ({ ...prev, opacity: Number(e.target.value) }))}
                        className="w-full accent-rose-600"
                      />
                    </div>
                  </div>
                </div>
              )}

              
              {/* RESIZE PAGES INSPECTOR */}
              {activeTool === 'resize_pages' && (
                <div className="space-y-4">
                  <div className="p-4 bg-sky-50 rounded-2xl border border-sky-200 text-xs text-sky-900 leading-relaxed">
                    📐 <strong>ปรับขนาดหน้าพร้อมย่อ/ขยายเนื้อหาตามสัดส่วน:</strong> ปรับขนาดกระดาษทุกหน้าเป็นมาตรฐานสากลโดยรักษาอัตราส่วนและจัดกึ่งกลาง ไม่ตัดเนื้อหาทิ้ง
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-2">เลือกขนาดกระดาษเป้าหมาย</label>
                    <div className="grid grid-cols-2 gap-2">
                      {[
                        { id: 'a4', label: 'A4 (210×297 มม.)' },
                        { id: 'a3', label: 'A3 (297×420 มม.)' },
                        { id: 'a5', label: 'A5 (148×210 มม.)' },
                        { id: 'letter', label: 'US Letter' },
                        { id: 'legal', label: 'US Legal' }
                      ].map(sz => (
                        <button
                          key={sz.id}
                          type="button"
                          onClick={() => setResizePageFormat(sz.id as any)}
                          className={`py-2.5 px-2 rounded-xl text-xs font-bold border transition-all cursor-pointer ${
                            resizePageFormat === sz.id ? 'bg-sky-50 border-sky-500 text-sky-900 ring-2 ring-sky-500/20' : 'bg-white border-slate-200 text-slate-600 hover:bg-slate-50'
                          }`}
                        >
                          {sz.label}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              )}

              {/* SPLIT BY SIZE INSPECTOR */}
              {activeTool === 'split_by_size' && (
                <div className="space-y-4">
                  <div className="p-4 bg-sky-50 rounded-2xl border border-sky-200 text-xs text-sky-900 leading-relaxed">
                    📦 <strong>แบ่งตามโควตาขนาดไฟล์ (MB):</strong> เหมาะสำหรับระบบราชการหรืออีเมลที่จำกัดขนาดไฟล์ไม่เกิน 10MB
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">ขนาดไฟล์สูงสุดต่อชุด: {splitMaxMb} MB</label>
                    <input
                      type="range"
                      min="2"
                      max="50"
                      step="1"
                      value={splitMaxMb}
                      onChange={(e) => setSplitMaxMb(Number(e.target.value))}
                      className="w-full accent-sky-600"
                    />
                    <div className="flex justify-between text-[10px] text-slate-400 mt-1">
                      <span>2 MB (ส่งอีเมลง่าย)</span>
                      <span>10 MB (ระบบราชการ)</span>
                      <span>50 MB</span>
                    </div>
                  </div>
                </div>
              )}
              {/* DOCUMENT TEMPLATES INSPECTOR */}
              {activeTool === 'doc_templates' && (
                <div className="space-y-4">
                  <div className="p-4 bg-amber-50 rounded-2xl border border-amber-200 text-xs text-amber-900 leading-relaxed">
                    📁 <strong>แม่แบบเอกสารธุรกิจ 17 แบบ:</strong> เลือกเทมเพลตมาตรฐาน เช่น สัญญาจ้าง หนังสือมอบอำนาจ เพื่อพิมพ์นำไปใช้งานได้ทันที
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">เลือกเทมเพลตเอกสาร</label>
                    <select
                      value={selectedTemplate}
                      onChange={(e) => setSelectedTemplate(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold text-slate-700"
                    >
                      <option value="power_of_attorney">หนังสือมอบอำนาจ (Power of Attorney)</option>
                      <option value="employment_contract">สัญญาจ้างงานมาตรฐาน (Employment Contract)</option>
                      <option value="salary_cert">หนังสือรับรองเงินเดือนและรายได้ (Salary Certificate)</option>
                      <option value="rent_contract">สัญญาเช่าอาคารและสถานที่ (Rental Agreement)</option>
                      <option value="receipt_voucher">ใบเสร็จรับเงิน / ใบสำคัญรับ (Receipt Voucher)</option>
                      <option value="vat_pp30">แบบแสดงรายการภาษีมูลค่าเพิ่ม (ภ.พ. 30)</option>
                      <option value="service_agreement">สัญญาจ้างบริการและที่ปรึกษา (Service Agreement)</option>
                      <option value="mou_agreement">บันทึกข้อตกลงความร่วมมือ (MOU)</option>
                      <option value="pdpa_consent">หนังสือยินยอมให้ประมวลผลข้อมูลส่วนบุคคล (PDPA Consent)</option>
                      <option value="termination_notice">หนังสือบอกเลิกสัญญา (Notice of Termination)</option>
                      <option value="billing_note">ใบแจ้งหนี้ / ใบวางบิล (Billing Note / Invoice)</option>
                      <option value="temp_receipt">ใบเสร็จรับเงินชั่วคราว (Temporary Receipt)</option>
                      <option value="payment_voucher">ใบสำคัญจ่ายเงิน (Payment Voucher)</option>
                      <option value="settlement_contract">สัญญาประนีประนอมยอมความ (Settlement Agreement)</option>
                      <option value="leave_request">แบบฟอร์มขออนุมัติการลาหยุดงาน (Leave Request Form)</option>
                      <option value="loan_agreement">สัญญากู้ยืมเงินเพื่อเป็นหลักฐาน (Loan Agreement)</option>
                      <option value="work_experience_cert">หนังสือรับรองการผ่านงาน (Certificate of Employment)</option>
                    </select>
                  </div>
                </div>
              )}

              {/* QR GENERATOR INSPECTOR */}
              {activeTool === 'qr_generator' && (
                <div className="space-y-4">
                  <div className="p-4 bg-amber-50 rounded-2xl border border-amber-200 text-xs text-amber-900 leading-relaxed">
                    📱 <strong>สร้าง QR Code คมชัดสูง:</strong> รองรับลิงก์เว็บไซต์, พร้อมเพย์มาตรฐาน Thai QR Payment (EMVCo + CRC16) และ Wi-Fi
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1.5">ประเภท QR Code</label>
                    <select
                      value={qrMode}
                      onChange={e => setQrMode(e.target.value as 'text' | 'promptpay' | 'wifi')}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold"
                    >
                      <option value="text">ลิงก์ / ข้อความทั่วไป</option>
                      <option value="promptpay">พร้อมเพย์ (PromptPay ไทย)</option>
                      <option value="wifi">เชื่อมต่อ Wi-Fi</option>
                    </select>
                  </div>
                  {qrMode === 'text' && (
                    <div>
                      <label className="block text-xs font-bold text-slate-800 mb-1">ข้อความหรือ URL สำหรับ QR Code</label>
                      <input
                        type="text"
                        value={qrInputText}
                        onChange={(e) => setQrInputText(e.target.value)}
                        placeholder="https://..."
                        className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono"
                      />
                    </div>
                  )}
                  {qrMode === 'promptpay' && (
                    <div className="space-y-3">
                      <div>
                        <label className="block text-xs font-bold text-slate-800 mb-1">เลขพร้อมเพย์</label>
                        <input
                          type="text"
                          inputMode="numeric"
                          value={qrPromptPayId}
                          onChange={e => setQrPromptPayId(e.target.value)}
                          placeholder="081-234-5678 / เลข 13 หลัก"
                          className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-bold text-slate-800 mb-1">จำนวนเงิน (บาท)</label>
                        <input
                          type="text"
                          inputMode="decimal"
                          value={qrPromptPayAmount}
                          onChange={e => setQrPromptPayAmount(e.target.value)}
                          placeholder="เว้นว่าง = ไม่กำหนดยอด"
                          className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono"
                        />
                      </div>
                    </div>
                  )}
                  {qrMode === 'wifi' && (
                    <div className="space-y-3">
                      <div>
                        <label className="block text-xs font-bold text-slate-800 mb-1">ชื่อ Wi-Fi (SSID)</label>
                        <input
                          type="text"
                          value={qrWifiSsid}
                          onChange={e => setQrWifiSsid(e.target.value)}
                          placeholder="เช่น Office_5G"
                          className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs"
                        />
                      </div>
                      {qrWifiSecurity !== 'nopass' && (
                        <div>
                          <label className="block text-xs font-bold text-slate-800 mb-1">รหัสผ่าน Wi-Fi</label>
                          <input
                            type="text"
                            value={qrWifiPassword}
                            onChange={e => setQrWifiPassword(e.target.value)}
                            placeholder="รหัสผ่าน"
                            className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono"
                          />
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}

              {/* BARCODE GENERATOR INSPECTOR */}
              {activeTool === 'barcode_generator' && (
                <div className="space-y-4">
                  <div className="p-4 bg-amber-50 rounded-2xl border border-amber-200 text-xs text-amber-900 leading-relaxed">
                    🏷️ <strong>สร้าง Barcode มาตรฐานสินค้า:</strong> รองรับ CODE128, EAN-13, CODE39 สำหรับงานคลังสินค้าและเอกสาร
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">รหัสบาร์โค้ด</label>
                    <input
                      type="text"
                      value={barcodeInputText}
                      onChange={(e) => setBarcodeInputText(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono font-bold"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">มาตรฐานบาร์โค้ด</label>
                    <select
                      value={barcodeFormat}
                      onChange={(e) => setBarcodeFormat(e.target.value)}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold"
                    >
                      <option value="code128">CODE 128 (ตัวอักษรและตัวเลข)</option>
                      <option value="ean13">EAN-13 (สินค้าค้าปลีก 13 หลัก)</option>
                      <option value="code39">CODE 39 (มาตรฐานอุตสาหกรรม)</option>
                    </select>
                  </div>
                </div>
              )}

              {/* BANK STATEMENT & PDF TO EXCEL INSPECTOR */}
              {activeTool === 'bank_statement' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    📊 <strong>แปลง PDF / สเตทเมนต์เป็น Excel:</strong> สกัดตารางรายการ วันที่ จำนวนเงิน และข้อความจากเอกสาร PDF ส่งออกเป็นไฟล์ .xlsx (OpenXML) แยกคอลัมน์ให้อัตโนมัติ
                  </div>
                  <div className="p-3 bg-white rounded-xl border border-slate-200 text-xs space-y-1">
                    <span className="font-bold text-slate-800">โหมดการแปลง:</span>
                    <p className="text-[11px] text-slate-500">สกัดตารางอัตโนมัติ (Auto-Detect Columns & Numbers) พร้อมเปิดใช้งานใน Microsoft Excel และ Google Sheets ได้ทันที</p>
                  </div>
                </div>
              )}

              {/* OCR PDF INSPECTOR (Real Tesseract.js + Searchable PDF Builder) */}
              {activeTool === 'ocr_pdf' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    🔍 <strong>อ่านข้อความและสร้าง Searchable PDF (Tesseract OCR):</strong> สแกนตัวอักษรภาษาไทย/อังกฤษจากภาพสแกนและ PDF พร้อมฝังชั้นข้อความให้ค้นหา (Ctrl+F) และคัดลอกได้จริง
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">ภาษาที่ใช้ตรวจจับ OCR</label>
                    <select
                      value={ocrLang}
                      onChange={e => setOcrLang(e.target.value as 'tha+eng' | 'tha' | 'eng')}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold text-slate-700"
                    >
                      <option value="tha+eng">ภาษาไทย + ภาษาอังกฤษ (แนะนำ)</option>
                      <option value="tha">เฉพาะภาษาไทย (Thai Only)</option>
                      <option value="eng">เฉพาะภาษาอังกฤษ (English Only)</option>
                    </select>
                  </div>

                  {ocrProgress && (
                    <div className="p-3 bg-indigo-50 border border-indigo-200 rounded-xl space-y-1.5">
                      <div className="flex justify-between text-[11px] font-bold text-indigo-900">
                        <span className="truncate">{ocrProgress.status}</span>
                        <span className="font-mono">{ocrProgress.pct}%</span>
                      </div>
                      <div className="w-full h-2 bg-indigo-100 rounded-full overflow-hidden">
                        <div className="h-full bg-indigo-600 transition-all duration-300" style={{ width: `${ocrProgress.pct}%` }} />
                      </div>
                    </div>
                  )}

                  {extractedTextResult && (
                    <div className="p-4 bg-white rounded-2xl border border-slate-200 text-xs space-y-2.5">
                      <div className="flex items-center justify-between gap-2">
                        <div className="font-bold text-slate-800">ผลลัพธ์ OCR:</div>
                        {ocrEngineUsed && (
                          <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded-full bg-teal-100 text-teal-800">
                            {ocrEngineUsed === 'tesseract' ? 'Tesseract OCR' : ocrEngineUsed === 'hybrid' ? 'Hybrid OCR' : 'PDF Text Layer'}
                          </span>
                        )}
                      </div>
                      <div className="text-emerald-700 font-semibold">
                        ✅ ประมวลผลสำเร็จ ({extractedTextResult.charCount.toLocaleString()} ตัวอักษร • {extractedTextResult.pageCount} หน้า)
                      </div>
                      <div className="max-h-40 overflow-y-auto p-2.5 bg-slate-50 rounded-xl border border-slate-200 font-mono text-[11px] whitespace-pre-wrap text-slate-700">
                        {extractedTextResult.text.slice(0, 600)}{extractedTextResult.text.length > 600 ? '...' : ''}
                      </div>
                      <div className="grid grid-cols-2 gap-2 pt-1">
                        <button
                          type="button"
                          onClick={() => {
                            const txtBlob = new Blob([extractedTextResult.text], { type: 'text/plain;charset=utf-8' });
                            downloadBlob(txtBlob, `${(files[0]?.name || 'document').replace(/\.[^/.]+$/, '')}_ocr.txt`);
                          }}
                          className="py-1.5 px-2.5 rounded-lg bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-[11px] flex items-center justify-center gap-1 cursor-pointer"
                        >
                          <Download size={12} /> ดาวน์โหลด .TXT
                        </button>
                        <button
                          type="button"
                          onClick={async () => {
                            await copyTextSafe(extractedTextResult.text);
                            setCopiedTextToast(true);
                            setTimeout(() => setCopiedTextToast(false), 2000);
                          }}
                          className="py-1.5 px-2.5 rounded-lg bg-teal-50 hover:bg-teal-100 text-teal-800 border border-teal-200 font-bold text-[11px] flex items-center justify-center gap-1 cursor-pointer"
                        >
                          <Copy size={12} /> {copiedTextToast ? 'คัดลอกแล้ว!' : 'คัดลอกข้อความ'}
                        </button>
                      </div>
                      {ocrSearchablePdfBlob && (
                        <button
                          type="button"
                          onClick={() => downloadBlob(ocrSearchablePdfBlob, `searchable_ocr_${(files[0]?.name || 'doc').replace(/\.[^/.]+$/, '')}.pdf`)}
                          className="w-full py-2 px-3 rounded-lg bg-teal-600 hover:bg-teal-700 text-white font-bold text-[11px] flex items-center justify-center gap-1.5 cursor-pointer"
                        >
                          <FileText size={12} /> ดาวน์โหลด Searchable PDF อีกครั้ง
                        </button>
                      )}
                    </div>
                  )}
                </div>
              )}

              {/* COMPRESS IMAGES INSPECTOR */}
              {activeTool === 'compress_images' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    🖼️ <strong>ลดขนาดรูปภาพ (Compress Image):</strong> ปรับลดคุณภาพและความละเอียดของภาพเพื่อลดขนาดไฟล์ โดยยังคงความคมชัดสำหรับการใช้งาน
                  </div>
                  <div>
                    <label className="flex justify-between text-xs font-bold text-slate-800 mb-1">
                      <span>ระดับคุณภาพของภาพ:</span>
                      <span className="font-mono text-teal-600 font-bold">{imgCompressQuality}%</span>
                    </label>
                    <input
                      type="range"
                      min="20"
                      max="95"
                      step="5"
                      value={imgCompressQuality}
                      onChange={(e) => setImgCompressQuality(Number(e.target.value))}
                      className="w-full accent-teal-600 cursor-pointer"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">ความละเอียดสูงสุด (Max Dimension)</label>
                    <select
                      value={imgCompressMaxDim}
                      onChange={(e) => setImgCompressMaxDim(Number(e.target.value))}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold text-slate-700"
                    >
                      <option value={1280}>HD 720p (1280 px) - ขนาดเล็กมาก</option>
                      <option value={1920}>Full HD (1920 px) - สมดุลแนะนำ</option>
                      <option value={2560}>2K Quad HD (2560 px) - คมชัดสูง</option>
                    </select>
                  </div>
                  {imgCompressResult && (
                    <div className="p-4 bg-emerald-50 rounded-2xl border border-emerald-200 text-xs space-y-1">
                      <div className="font-extrabold text-emerald-900">บีบอัดรูปภาพสำเร็จ (-{imgCompressResult.ratio}%)</div>
                      <div className="text-emerald-700 font-mono">
                        {formatFileSize(imgCompressResult.originalSize)} → {formatFileSize(imgCompressResult.compressedSize)}
                      </div>
                    </div>
                  )}
                </div>
              )}

              {/* COMPARE PDF INSPECTOR */}
              {activeTool === 'compare_pdf' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    ⚖️ <strong>เปรียบเทียบเอกสาร PDF:</strong> ตรวจสอบความแตกต่างระหว่างเอกสารฉบับเดิมและฉบับปรับปรุง ค้นหาจุดที่มีการแก้ไขหรือตัดทอน
                  </div>
                  <div className="space-y-2">
                    <label className="block text-xs font-bold text-slate-800">เลือกไฟล์ฉบับที่ 2 เพื่อเปรียบเทียบ</label>
                    <input
                      type="file"
                      accept=".pdf"
                      onChange={(e) => {
                        const f = e.target.files?.[0];
                        if (f) {
                          setCompareFile2(f);
                          setCompareResult(null);
                        }
                      }}
                      className="w-full text-xs text-slate-600 file:mr-2 file:py-1.5 file:px-3 file:rounded-xl file:border-0 file:text-xs file:font-bold file:bg-teal-50 file:text-teal-700 hover:file:bg-teal-100 cursor-pointer"
                    />
                    {compareFile2 && (
                      <div className="p-2.5 bg-slate-50 border border-slate-200 rounded-xl text-xs text-slate-700 font-mono truncate" title={compareFile2.name}>
                        ไฟล์เทียบ: {compareFile2.name} ({(compareFile2.size / 1024).toFixed(1)} KB)
                      </div>
                    )}
                    {compareResult && (
                      <div className="p-3 bg-emerald-50 border border-emerald-200 rounded-xl text-xs text-emerald-900 font-bold">
                        {compareResult.summary}
                      </div>
                    )}
                  </div>

                  {/* รายงานการเปลี่ยนแปลง: คลิกเพื่อเลื่อนไปดูจุดที่เปลี่ยนทั้งสองฝั่ง */}
                  {compareResult && (() => {
                    const q = compareSearch.trim().toLowerCase();
                    const visible = compareResult.changes.filter(c =>
                      !q ||
                      (c.textA || '').toLowerCase().includes(q) ||
                      (c.textB || '').toLowerCase().includes(q) ||
                      COMPARE_KIND_META[c.kind].label.includes(q)
                    );
                    const pagesWithChanges = [...new Set(visible.map(c => c.page))];
                    return (
                      <div className="space-y-3" data-testid="compare-change-report">
                        <input
                          type="text"
                          value={compareSearch}
                          onChange={e => setCompareSearch(e.target.value)}
                          placeholder="ค้นหาข้อความในรายการเปลี่ยนแปลง..."
                          className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs focus:outline-none focus:border-teal-500 focus:ring-2 focus:ring-teal-500/20"
                        />
                        <div className="text-xs font-extrabold text-slate-800">
                          รายงานการเปลี่ยนแปลง ({compareResult.changes.length})
                          {q && <span className="ml-1 font-semibold text-slate-500">• พบ {visible.length} รายการ</span>}
                        </div>
                        <div className="max-h-[50vh] overflow-y-auto space-y-3 pr-1">
                          {compareResult.changes.length === 0 && (
                            <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 text-xs text-slate-500">ไม่พบความแตกต่าง</div>
                          )}
                          {pagesWithChanges.map(pageNo => (
                            <div key={pageNo} className="space-y-1.5">
                              <div className="text-[11px] font-bold text-slate-500">หน้า {pageNo}</div>
                              {visible.filter(c => c.page === pageNo).map(c => {
                                const meta = COMPARE_KIND_META[c.kind];
                                const active = c.id === selectedCompareChangeId;
                                return (
                                  <button
                                    key={c.id}
                                    type="button"
                                    data-testid="compare-change-item"
                                    onClick={() => jumpToCompareChange(c)}
                                    className={`w-full text-left p-2.5 rounded-xl border text-xs transition cursor-pointer space-y-1 ${
                                      active ? 'border-teal-500 bg-teal-50 ring-2 ring-teal-500/20' : 'border-slate-200 bg-white hover:border-teal-300'
                                    }`}
                                  >
                                    <span className={`inline-block text-[10px] font-bold px-1.5 py-0.5 rounded border ${meta.badge}`}>{meta.label}</span>
                                    {c.textA && (
                                      <div className="text-red-700 line-through decoration-red-400/70 line-clamp-3 break-words">{c.textA}</div>
                                    )}
                                    {c.textB && (
                                      <div className="text-green-800 line-clamp-3 break-words">{c.textB}</div>
                                    )}
                                    {c.kind === 'graphic' && <div className="text-slate-600">รูปภาพ/กราฟิกในบริเวณนี้เปลี่ยน</div>}
                                    {c.kind === 'page_added' && <div className="text-slate-600">มีหน้านี้เฉพาะในไฟล์ B</div>}
                                    {c.kind === 'page_removed' && <div className="text-slate-600">มีหน้านี้เฉพาะในไฟล์ A</div>}
                                  </button>
                                );
                              })}
                            </div>
                          ))}
                        </div>
                        {compareResult.changes.length > 0 && (
                          <button
                            type="button"
                            data-testid="compare-report-btn"
                            disabled={isBuildingCompareReport}
                            onClick={downloadCompareReport}
                            className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl bg-teal-600 hover:bg-teal-700 disabled:opacity-60 text-white text-xs font-bold cursor-pointer"
                          >
                            <Download size={14} />
                            <span>{isBuildingCompareReport ? 'กำลังสร้างรายงาน...' : 'ดาวน์โหลดรายงานเปรียบเทียบ (PDF)'}</span>
                          </button>
                        )}
                      </div>
                    );
                  })()}
                </div>
              )}

              {/* SCAN ENHANCE INSPECTOR */}
              {activeTool === 'scan_enhance' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    📸 <strong>ปรับภาพถ่ายเป็นเอกสารสแกน:</strong> ปรับคอนทราสต์และความสว่างให้พื้นหลังขาวสะอาด ตัวหนังสือเข้มคมชัด เสมือนเข้าเครื่องสแกนเนอร์
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">โหมดการปรับแต่ง</label>
                    <div className="grid grid-cols-3 gap-1.5">
                      {[
                        { id: 'high', label: 'คอนทราสต์สูง' },
                        { id: 'bw', label: 'ขาวดำสะอาด' },
                        { id: 'normal', label: 'คงโทนสี' }
                      ].map(item => (
                        <button
                          key={item.id}
                          type="button"
                          onClick={() => setScanContrastLevel(item.id as any)}
                          className={`py-2 px-1 text-[11px] rounded-xl border font-bold text-center transition-all ${
                            scanContrastLevel === item.id
                              ? 'bg-teal-600 text-white border-teal-600 shadow-2xs'
                              : 'bg-white text-slate-600 border-slate-200 hover:bg-slate-50'
                          }`}
                        >
                          {item.label}
                        </button>
                      ))}
                    </div>
                  </div>
                </div>
              )}

              {/* PDF TO WORD INSPECTOR */}
              {activeTool === 'pdf_to_word' && (
                <div className="space-y-4">
                  <div className="p-4 bg-purple-50/70 rounded-2xl border border-purple-200/80 text-xs text-purple-950 leading-relaxed">
                    📝 <strong>แปลง PDF เป็น Word (.docx) แบบแก้ไขข้อความได้จริง:</strong>
                    <ul className="mt-1.5 space-y-1 text-[11px] text-purple-900 list-disc pl-4">
                      <li><strong>คงรูปแบบเดิม (แก้ไขได้):</strong> คงเส้น ตาราง กรอบ สีพื้น โลโก้เดิม และวางข้อความเป็น <strong>กล่องข้อความ Word มาตรฐาน (DrawingML TextBox)</strong> คลิกพิมพ์แก้ได้ทันทีทั้งฟอนต์ไทย (Angsana, TH Sarabun) และอังกฤษ</li>
                      <li><strong>จัดข้อความใหม่ (Reflow):</strong> ดึงข้อความเรียงเป็นย่อหน้าต่อเนื่อง เหมาะกับนำไปจัดหน้าใหม่</li>
                      <li><strong>รองรับไฟล์สแกนอัตโนมัติ:</strong> หากเป็นหน้าภาพสแกน ระบบจะอ่านอักษร OCR (ไทย+อังกฤษ) แล้วแปลงเป็นข้อความที่แก้ไขได้ให้อัตโนมัติ</li>
                    </ul>
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1.5">รูปแบบเอกสาร Word</label>
                    <div className="grid grid-cols-2 gap-2">
                      <button
                        type="button"
                        onClick={() => setPdfToWordLayout('reflow')}
                        className={`py-2.5 px-3 text-xs rounded-xl border font-bold transition-all ${
                          pdfToWordLayout === 'reflow'
                            ? 'bg-purple-50 text-purple-900 border-purple-400 ring-1 ring-purple-400'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-purple-50/40'
                        }`}
                      >
                        จัดข้อความใหม่ (Reflow)
                      </button>
                      <button
                        type="button"
                        onClick={() => setPdfToWordLayout('exact')}
                        className={`py-2.5 px-3 text-xs rounded-xl border font-bold transition-all ${
                          pdfToWordLayout === 'exact'
                            ? 'bg-purple-50 text-purple-900 border-purple-400 ring-1 ring-purple-400'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-purple-50/40'
                        }`}
                      >
                        คงรูปแบบเดิม (แก้ไขได้)
                      </button>
                    </div>
                  </div>
                  {isProcessing && pdfToWordProgress && (
                    <div className="p-3 rounded-xl bg-purple-50 border border-purple-200 text-xs text-purple-800 font-medium flex items-center gap-2">
                      <span className="w-2 h-2 rounded-full bg-purple-500 animate-pulse shrink-0" />
                      <span>{pdfToWordProgress}</span>
                    </div>
                  )}
                </div>
              )}

              {/* PDF TO EXCEL INSPECTOR */}
              {activeTool === 'pdf_to_excel' && (
                <div className="space-y-4">
                  <div className="p-4 bg-purple-50/70 rounded-2xl border border-purple-200/80 text-xs text-purple-950 leading-relaxed">
                    📊 <strong>แปลง PDF เป็น Excel (.xlsx) อัจฉริยะ:</strong>
                    <ul className="mt-1.5 space-y-1 text-[11px] text-purple-900 list-disc pl-4">
                      <li><strong>ตรวจจับเส้นตารางอัตโนมัติ:</strong> แยกหัวเอกสาร, หัวตารางผสานเซลล์, คอลัมน์ และแถวข้อมูลได้อย่างแม่นยำ</li>
                      <li><strong>รองรับทั้งไฟล์ดิจิทัลและไฟล์สแกน:</strong> หากเป็นภาพสแกน (รวมถึงกระดาษสี เช่น รายงานภาษีซื้อ) ระบบจะรัน OCR ไทย+อังกฤษให้อัตโนมัติ</li>
                      <li><strong>พร้อมใช้งานบัญชีทันที:</strong> จัดฟอนต์ TH Sarabun New, ฟอร์แมตตัวเลข <code className="font-mono">#,##0.00</code>, ตรึงหัวตาราง และใส่สูตร <code className="font-mono">=SUM(...)</code> ให้ครบ</li>
                    </ul>
                  </div>

                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1.5">โหมดอ่านเอกสารสแกน (OCR)</label>
                    <div className="grid grid-cols-2 gap-2">
                      <button
                        type="button"
                        onClick={() => setPdfToExcelOcrMode('offline')}
                        className={`py-2 px-2.5 text-xs rounded-xl border font-bold transition-all text-left ${
                          pdfToExcelOcrMode === 'offline'
                            ? 'bg-purple-50 text-purple-900 border-purple-400 ring-1 ring-purple-400'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-purple-50/40'
                        }`}
                      >
                        <div>ออฟไลน์ในเครื่อง</div>
                        <div className="text-[10px] font-normal text-slate-500 mt-0.5">ฟรี 100% ไม่ส่งข้อมูลออกนอก</div>
                      </button>
                      <button
                        type="button"
                        onClick={() => setPdfToExcelOcrMode('ai')}
                        className={`py-2 px-2.5 text-xs rounded-xl border font-bold transition-all text-left ${
                          pdfToExcelOcrMode === 'ai'
                            ? 'bg-purple-50 text-purple-900 border-purple-400 ring-1 ring-purple-400'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-purple-50/40'
                        }`}
                      >
                        <div>AI Vision (Gemini)</div>
                        <div className="text-[10px] font-normal text-purple-700 mt-0.5">แม่นยำ 99.9% ภาษาไทยเป๊ะ</div>
                      </button>
                    </div>
                  </div>

                  {pdfToExcelOcrMode === 'ai' && (
                    <div className="p-3 rounded-xl bg-white border border-purple-200 space-y-2">
                      {hasEnvGeminiKey ? (
                        <div className="text-[11px] text-emerald-700 font-semibold">
                          ✓ เชื่อมต่อ Gemini API Key ของระบบแล้ว พร้อมใช้งานทันที
                        </div>
                      ) : (
                        <>
                          <div className="flex items-center justify-between gap-2">
                            <label className="text-[11px] font-bold text-slate-800">Gemini API Key (จำไว้ในเครื่องนี้)</label>
                            <a
                              href="https://aistudio.google.com/apikey"
                              target="_blank"
                              rel="noreferrer"
                              className="text-[10px] font-semibold text-purple-700 underline hover:text-purple-900"
                            >
                              ขอคีย์ฟรีที่นี่ ↗
                            </a>
                          </div>
                          <input
                            type="password"
                            value={pdfToExcelGeminiKey}
                            onChange={(e) => {
                              const v = e.target.value;
                              setPdfToExcelGeminiKey(v);
                              try {
                                if (v.trim()) localStorage.setItem('qs_gemini_api_key', v.trim());
                                else localStorage.removeItem('qs_gemini_api_key');
                              } catch { /* ignore */ }
                            }}
                            placeholder="AIzaSy..."
                            className="w-full px-3 py-2 text-xs rounded-lg border border-slate-200 focus:outline-none focus:border-purple-400 focus:ring-2 focus:ring-purple-100 font-mono"
                          />
                          <div className="text-[10px] text-slate-500 leading-relaxed">
                            หรือตั้งค่า <code className="font-mono">VITE_GEMINI_API_KEY</code> ใน Vercel เพื่อใช้งานทั้งทีมโดยไม่ต้องกรอกซ้ำ
                          </div>
                        </>
                      )}
                    </div>
                  )}

                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1.5">การจัดเรียงชีต (หลายหน้า)</label>
                    <div className="grid grid-cols-2 gap-2">
                      <button
                        type="button"
                        onClick={() => setPdfToExcelSheetMode('merge')}
                        className={`py-2.5 px-3 text-xs rounded-xl border font-bold transition-all ${
                          pdfToExcelSheetMode === 'merge'
                            ? 'bg-purple-50 text-purple-900 border-purple-400 ring-1 ring-purple-400'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-purple-50/40'
                        }`}
                      >
                        รวมทุกหน้าเป็นชีตเดียว
                      </button>
                      <button
                        type="button"
                        onClick={() => setPdfToExcelSheetMode('per_page')}
                        className={`py-2.5 px-3 text-xs rounded-xl border font-bold transition-all ${
                          pdfToExcelSheetMode === 'per_page'
                            ? 'bg-purple-50 text-purple-900 border-purple-400 ring-1 ring-purple-400'
                            : 'bg-white text-slate-700 border-slate-200 hover:bg-purple-50/40'
                        }`}
                      >
                        แยกชีตทีละหน้า
                      </button>
                    </div>
                  </div>

                  <label className="flex items-start gap-2.5 p-3 rounded-xl bg-white border border-purple-200/80 cursor-pointer hover:bg-purple-50/40 transition-colors">
                    <input
                      type="checkbox"
                      checked={pdfToExcelAutoSum}
                      onChange={(e) => setPdfToExcelAutoSum(e.target.checked)}
                      className="mt-0.5 rounded border-purple-300 text-purple-600 focus:ring-purple-400"
                    />
                    <div className="text-xs">
                      <div className="font-bold text-slate-800">ใส่สูตรรวมยอด =SUM(...) อัตโนมัติ</div>
                      <div className="text-[11px] text-slate-500 mt-0.5">คำนวณยอดรวมในคอลัมน์ตัวเลขเงิน/ภาษีพร้อมเส้นขอบคู่ด้านล่าง</div>
                    </div>
                  </label>

                  {isProcessing && pdfToExcelProgress && (
                    <div className="p-3 rounded-xl bg-purple-50 border border-purple-200 text-xs text-purple-800 font-medium flex items-center gap-2">
                      <span className="w-2 h-2 rounded-full bg-purple-500 animate-pulse shrink-0" />
                      <span>{pdfToExcelProgress}</span>
                    </div>
                  )}

                  {pdfToExcelSummary && !isProcessing && (
                    <div className="p-3.5 rounded-2xl bg-emerald-50/80 border border-emerald-200 text-xs text-emerald-950 space-y-2">
                      <div className="font-bold flex items-center justify-between">
                        <span>✓ แปลงเป็น Excel สำเร็จ</span>
                        <span className="text-[11px] px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-800">
                          {pdfToExcelSummary.engineUsed === 'gemini_ai'
                            ? 'AI Vision (Gemini)'
                            : pdfToExcelSummary.engineUsed === 'ocr'
                            ? 'OCR ไทย+อังกฤษ'
                            : pdfToExcelSummary.engineUsed === 'hybrid'
                            ? 'ดิจิทัล + OCR'
                            : 'ข้อความดิจิทัล'}
                        </span>
                      </div>
                      <div className="grid grid-cols-3 gap-2 text-[11px] text-emerald-900">
                        <div className="bg-white/80 rounded-lg p-2 border border-emerald-100 text-center">
                          <div className="font-bold text-sm">{pdfToExcelSummary.pageCount}</div>
                          <div className="text-emerald-700">หน้า PDF</div>
                        </div>
                        <div className="bg-white/80 rounded-lg p-2 border border-emerald-100 text-center">
                          <div className="font-bold text-sm">{pdfToExcelSummary.dataRowCount}</div>
                          <div className="text-emerald-700">แถวข้อมูล</div>
                        </div>
                        <div className="bg-white/80 rounded-lg p-2 border border-emerald-100 text-center">
                          <div className="font-bold text-sm">{pdfToExcelSummary.colCount}</div>
                          <div className="text-emerald-700">คอลัมน์</div>
                        </div>
                      </div>
                      {pdfToExcelSummary.columnTotals.length > 0 && (
                        <div className="pt-1.5 border-t border-emerald-200/70 space-y-1">
                          <div className="text-[11px] font-bold text-emerald-800">ยอดรวมที่คำนวณได้ (=SUM):</div>
                          {pdfToExcelSummary.columnTotals.map((ct) => (
                            <div key={ct.colIndex} className="flex items-center justify-between text-[11px] bg-white/80 rounded-lg px-2.5 py-1.5 border border-emerald-100">
                              <span className="text-slate-700 truncate pr-2">{ct.header.replace(/\n/g, ' ')}</span>
                              <span className="font-mono font-bold text-emerald-900">
                                {ct.sum.toLocaleString('th-TH', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                              </span>
                            </div>
                          ))}
                        </div>
                      )}
                    </div>
                  )}
                </div>
              )}

              {/* WORD / EXCEL / PPT TO PDF INSPECTOR */}
              {activeTool === 'word_to_pdf' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    📄 <strong>แปลง Word เป็น PDF:</strong> จัดหน้าตามรูปแบบในไฟล์ Word — ขนาดกระดาษ ระยะขอบ หัว/ท้ายกระดาษและเลขหน้า สไตล์ ตัวหนา/เอียง/สี การจัดแนว แท็บ รายการลำดับ ตาราง (เส้นขอบ เซลล์ผสาน สีพื้น) รูปภาพ และกรอบข้อความ อยู่ตำแหน่งเดิม
                  </div>
                </div>
              )}
              {activeTool === 'excel_to_pdf' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    📊 <strong>แปลง Excel เป็น PDF:</strong> แปลงตารางคำนวณ .xlsx เป็นไฟล์ PDF พร้อมสไตล์ตารางและเส้นกริดสลับสีอ่านง่าย
                  </div>
                </div>
              )}
              {activeTool === 'excel_clean' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    ✨ <strong>ล้างรูปแบบ & ปลดซ่อน Excel:</strong> ลบเฉพาะเซลล์/รูปแบบส่วนเกินนอกขอบเขตตาราง ปลดซ่อนแถว/คอลัมน์/ชีต ล้างตัวกรองค้าง และลบชื่อเสีย #REF! โดยคงเส้นขอบ สี และสูตรในตารางข้อมูลไว้ครบ 100%
                  </div>
                  <div className="space-y-2">
                    <div className="text-xs font-bold text-slate-800">เลือกการทำงาน</div>
                    {([
                      { key: 'clearFormatting', label: 'Clear Formatting ส่วนเกินนอกขอบเขตตาราง' },
                      { key: 'unhideRows', label: 'ปลด Hide ทุกแถว (Unhide Rows)' },
                      { key: 'unhideColumns', label: 'ปลด Hide ทุกคอลัมน์ (Unhide Columns)' },
                      { key: 'unhideSheets', label: 'แสดงชีตทั้งหมด (Unhide Sheets)' },
                      { key: 'clearAutoFilters', label: 'ล้างตัวกรองที่ซ่อนแถว (Clear AutoFilters)' },
                      { key: 'resetUsedRange', label: 'ปรับขอบเขตข้อมูล (Reset Used Range)' },
                      { key: 'cleanBrokenDefinedNames', label: 'ลบชื่ออ้างอิงเสีย (#REF! Defined Names)' },
                    ] as const).map(opt => (
                      <label
                        key={opt.key}
                        className="flex items-start gap-2.5 p-2.5 rounded-xl border border-slate-200 hover:bg-slate-50 cursor-pointer text-xs text-slate-700"
                      >
                        <input
                          type="checkbox"
                          checked={excelCleanOptions[opt.key]}
                          onChange={e =>
                            setExcelCleanOptions(prev => ({ ...prev, [opt.key]: e.target.checked }))
                          }
                          className="mt-0.5 rounded border-slate-300 text-teal-600 focus:ring-teal-500 cursor-pointer"
                        />
                        <span className="font-semibold leading-snug">{opt.label}</span>
                      </label>
                    ))}
                  </div>
                </div>
              )}
              {activeTool === 'ppt_to_pdf' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    🖥️ <strong>แปลง PowerPoint เป็น PDF:</strong> แปลงสไลด์ .pptx เป็น PDF ตามขนาดสไลด์และรูปแบบเดิม (พื้นหลัง รูปภาพ รูปร่าง ตาราง ฟอนต์ที่ฝังในไฟล์/ในเครื่อง) — ครั้งแรกเบราว์เซอร์อาจถามสิทธิ์ใช้ฟอนต์ในเครื่อง ให้กดอนุญาต
                  </div>
                </div>
              )}

              {/* TRANSLATE PDF INSPECTOR */}
              {activeTool === 'translate_pdf' && (
                <div className="space-y-4">
                  <div className="p-4 bg-teal-50 rounded-2xl border border-teal-200 text-xs text-teal-900 leading-relaxed">
                    🌐 <strong>แปลโดยรักษารูปแบบฟอร์มเดิม:</strong> ลบข้อความต้นฉบับออกจากไฟล์ แล้ววางคำแปลที่ตำแหน่ง ขนาด สี และน้ำหนักตัวอักษรเดิม —
                    เส้น ตาราง ช่องกรอก รูป โลโก้ และพื้นสีไม่ถูกแตะ ย่อหน้าแปลทั้งประโยคแล้วจัดลงบรรทัดเดิม ตัวเลข/วันที่/รหัสคงเดิม
                    <div className="mt-1.5 text-[11px] text-teal-700">ต้องเชื่อมต่ออินเทอร์เน็ต — ข้อความในเอกสารจะถูกส่งไปยังบริการแปลภาษา (Google Translate / MyMemory)</div>
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">ภาษาเป้าหมาย (Target Language)</label>
                    <select
                      value={translateTargetLang}
                      onChange={(e) => setTranslateTargetLang(e.target.value)}
                      data-testid="translate-lang"
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white font-bold text-slate-700"
                    >
                      <option value="th">ภาษาไทย (Thai)</option>
                      <option value="en">ภาษาอังกฤษ (English)</option>
                      <option value="zh">ภาษาจีน (Chinese)</option>
                      <option value="ja">ภาษาญี่ปุ่น (Japanese)</option>
                    </select>
                  </div>
                  <button
                    type="button"
                    data-testid="translate-preview"
                    onClick={openTranslatePreview}
                    disabled={translateBusy || !files[0]}
                    className="w-full font-bold text-sm py-3 px-5 rounded-2xl bg-gradient-to-r from-teal-600 to-emerald-600 hover:from-teal-700 hover:to-emerald-700 disabled:opacity-60 text-white shadow-md flex items-center justify-center gap-2 cursor-pointer"
                  >
                    {translateBusy
                      ? <><RefreshCw size={17} className="animate-spin" /><span>{translateProgress || 'กำลังแปล…'}</span></>
                      : <><Eye size={17} /><span>ดูตัวอย่างคำแปล</span></>}
                  </button>
                  {translateResult && translateResult.key === translateKey() && (
                    <div className="p-3.5 bg-white rounded-2xl border border-teal-200 space-y-2 text-xs" data-testid="translate-summary">
                      <div className="flex items-center justify-between gap-2">
                        <span className="font-extrabold text-teal-900">แปลแล้ว {translateResult.stats.translated} ข้อความ</span>
                        <span className="text-[10px] font-mono font-bold px-2 py-0.5 rounded-full bg-teal-100 text-teal-800">
                          {translateResult.engine === 'google' ? 'Google Translate' : translateResult.engine === 'mymemory' ? 'MyMemory' : '-'}
                        </span>
                      </div>
                      {translateResult.stats.keptOriginal > 0 && (
                        <div className="text-[11px] text-amber-700">คงข้อความต้นฉบับไว้ {translateResult.stats.keptOriginal} บรรทัด (แปลไม่ได้ หรืออยู่ในส่วนที่แก้จากต้นทางไม่ได้)</div>
                      )}
                      {translateResult.stats.ocrPages > 0 && (
                        <div className="text-[11px] text-sky-800">อ่านจากภาพสแกน (OCR) {translateResult.stats.ocrPages} หน้า — ข้อความเดิมในภาพถูกปิดด้วยสีกระดาษแล้ววางคำแปลที่บรรทัดเดิม (ตรา/ลายเซ็น/รูปไม่ถูกแตะ) ความแม่นยำขึ้นกับความชัดของภาพ</div>
                      )}
                      <div className="max-h-48 overflow-y-auto divide-y divide-slate-100 border border-slate-100 rounded-xl">
                        {translateResult.pairs.slice(0, 60).map((p, i) => (
                          <div key={i} className="px-2.5 py-1.5 grid grid-cols-1 gap-0.5">
                            <span className="text-[11px] text-slate-500">{p.source}</span>
                            <span className="text-[11px] text-emerald-900 font-medium">{p.target}</span>
                          </div>
                        ))}
                      </div>
                    </div>
                  )}
                  {translatePreview && (
                    <PdfPreviewModal
                      bytes={translatePreview.bytes}
                      title="ตัวอย่างเอกสารที่แปลแล้ว"
                      fileName={translatePreview.fileName}
                      onDownload={() => handleProcessSuccess(new Blob([translatePreview.bytes as any], { type: 'application/pdf' }), translatePreview.fileName, 'แปลภาษาเอกสาร PDF')}
                      onClose={closeTranslatePreview}
                    />
                  )}
                </div>
              )}

              {/* EDIT PDF TEXT INSPECTOR */}
              {activeTool === 'edit_pdf_text' && (
                <div className="space-y-3">
                  <div className="p-4 bg-violet-50 rounded-2xl border border-violet-200 text-xs text-violet-900 leading-relaxed">
                    ✏️ <strong>แก้ไขข้อความใน PDF:</strong> แก้ไขคำผิด ตัวเลข หรือข้อความเดิม โดยระบบจะลบข้อความเดิมและพิมพ์ข้อความใหม่ทับตำแหน่งเดิม
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">หน้าที่ต้องการแก้ไข</label>
                    <input
                      type="number"
                      min="1"
                      max={numPages || 100}
                      value={editTextPage}
                      onChange={(e) => setEditTextPage(Math.max(1, Number(e.target.value)))}
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-mono"
                    />
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">ข้อความใหม่ที่ต้องการใส่แทนที่</label>
                    <input
                      type="text"
                      value={editTextReplacement}
                      onChange={(e) => setEditTextReplacement(e.target.value)}
                      placeholder="ระบุข้อความใหม่..."
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs font-bold"
                    />
                  </div>
                </div>
              )}


              {/* RETOUCH WATERMARKS INSPECTOR */}
              {activeTool === 'retouch_watermarks' && (
                <div className="space-y-4">
                  <div className="p-4 bg-violet-50 rounded-2xl border border-violet-200 text-xs text-violet-900 leading-relaxed">
                    🖌️ <strong>รีทัชลบลายน้ำภาพสแกน:</strong> ปรับลบหรือฟอกขาวคราปลายน้ำที่หลอมรวมอยู่ในภาพสแกน โดยยังคงลายเส้นของเอกสารหลักไว้
                  </div>
                  <div>
                    <label className="flex justify-between text-xs font-bold text-slate-800 mb-1">
                      <span>ขนาดแปรงรีทัช:</span>
                      <span className="font-mono text-violet-600">{retouchBrushSize}px</span>
                    </label>
                    <input
                      type="range"
                      min="20"
                      max="120"
                      value={retouchBrushSize}
                      onChange={(e) => setRetouchBrushSize(Number(e.target.value))}
                      className="w-full accent-violet-600 cursor-pointer"
                    />
                  </div>
                </div>
              )}


              {/* REMOVE METADATA INSPECTOR */}
              {activeTool === 'remove_metadata' && (
                <div className="space-y-3">
                  <div className="p-4 bg-indigo-50 rounded-2xl border border-indigo-200 text-xs text-indigo-900 leading-relaxed">
                    🛡️ <strong>ล้างประวัติข้อมูลเมตาทั้งหมด (PDPA Clean):</strong> ระบบจะล้าง Title, Author, Subject, Keywords และชื่อโปรแกรมที่สร้างเอกสารให้กลายเป็นค่าว่าง ป้องกันข้อมูลส่วนบุคคลและความลับองค์กรรั่วไหล
                  </div>
                  <label className="flex items-start gap-2 p-3 bg-white rounded-xl border border-slate-200 text-xs text-slate-700 cursor-pointer" data-testid="meta-blur-option">
                    <input
                      type="checkbox"
                      checked={metaBlurSensitive}
                      onChange={e => { setMetaBlurSensitive(e.target.checked); setMetaBlurResult(null); }}
                      className="mt-0.5 accent-indigo-600"
                    />
                    <span>
                      <strong className="text-slate-900">เบลอข้อมูลส่วนบุคคลในเอกสารด้วย</strong>
                      <span className="block text-[11px] text-slate-500 leading-relaxed">
                        เลขประจำตัวผู้เสียภาษี/บัตรประชาชน (ช่องกล่องตัวเลขและเลข 13 หลัก) และเบอร์โทรศัพท์ — ลบตัวเลขจริงออกจากไฟล์ (คัดลอก/ค้นหาไม่ได้) แล้ววางภาพเบลอทับตำแหน่งเดิม
                      </span>
                    </span>
                  </label>
                  {metaBlurResult && (
                    <div data-testid="meta-blur-result" className={`p-3 rounded-xl border text-[11px] leading-relaxed ${metaBlurResult.unremoved ? 'bg-amber-50 border-amber-200 text-amber-900' : 'bg-emerald-50 border-emerald-200 text-emerald-900'}`}>
                      {metaBlurResult.regions
                        ? <>เบลอแล้ว {metaBlurResult.regions} จุด — ลบตัวเลขจริงออก {metaBlurResult.removed} ตัว{metaBlurResult.unremoved ? ` (⚠ ลบไม่ได้ ${metaBlurResult.unremoved} ตัว — มีภาพเบลอทับ แต่ข้อความเดิมยังคัดลอกได้)` : ''}</>
                        : 'ไม่พบเลขประจำตัวหรือเบอร์โทรในเอกสาร — ล้างเฉพาะข้อมูลเมตา'}
                    </div>
                  )}
                  {existingMetaPreview && (
                    <div className="p-3 bg-white rounded-xl border border-slate-200 text-[11px] space-y-1" data-testid="meta-preview">
                      <div className="flex items-center justify-between gap-2 mb-1">
                        <div className="font-bold text-slate-800">ข้อมูลเมตาปัจจุบันที่ตรวจพบในไฟล์:</div>
                        <button
                          type="button"
                          data-testid="meta-reveal-toggle"
                          onClick={() => setMetaRevealed(v => !v)}
                          aria-pressed={metaRevealed}
                          title={metaRevealed ? 'ซ่อนข้อมูล (เบลอ)' : 'แสดงข้อมูลชั่วคราว'}
                          className="shrink-0 flex items-center gap-1 px-2 py-0.5 rounded-md border border-slate-300 text-slate-600 hover:bg-slate-50 font-semibold cursor-pointer"
                        >
                          {metaRevealed ? <EyeOff size={12} aria-hidden="true" /> : <Eye size={12} aria-hidden="true" />}
                          {metaRevealed ? 'ซ่อน' : 'แสดง'}
                        </button>
                      </div>
                      {([
                        ['Title', existingMetaPreview.title],
                        ['Author', existingMetaPreview.author],
                        ['Subject', existingMetaPreview.subject],
                        ['Keywords', existingMetaPreview.keywords],
                        ['Creator', existingMetaPreview.creator],
                        ['Producer', existingMetaPreview.producer],
                      ] as const).map(([label, value]) => (
                        <div key={label} className="text-slate-600 flex gap-1 min-w-0">
                          <span className="shrink-0">{label}:</span>
                          {value ? (
                            <span
                              data-testid="meta-value"
                              aria-label={metaRevealed ? undefined : `${label} (ซ่อนไว้)`}
                              className={`font-mono text-slate-900 break-all transition-[filter] duration-150 ${metaRevealed ? '' : 'blur-[5px] select-none'}`}
                            >
                              {metaRevealed ? value : value.replace(/\S/g, '•').slice(0, 40) || '•'}
                            </span>
                          ) : (
                            <span className="font-mono text-slate-400">(ว่าง)</span>
                          )}
                        </div>
                      ))}
                      {!metaRevealed && (
                        <div className="pt-1 text-[10px] text-slate-500">🔒 เบลอไว้เพื่อความเป็นส่วนตัว (PDPA) — กด "แสดง" เพื่อดูชั่วคราว</div>
                      )}
                    </div>
                  )}
                </div>
              )}

              {/* 10. PAGE NUMBERS INSPECTOR */}
              {activeTool === 'page_numbers' && (
                <div className="space-y-4">
                  <div>
                    <span className="block font-bold text-slate-800 mb-1.5">รูปแบบเลขหน้า</span>
                    <div className="space-y-1.5">
                      {[
                        { id: 'page_of_total_th', label: 'หน้า 1 / 10 (ภาษาไทย)' },
                        { id: 'page_th', label: 'หน้า 1 (เฉพาะเลขหน้าไทย)' },
                        { id: 'page_of_total_en', label: 'Page 1 of 10 (สากล)' },
                        { id: 'page_en', label: 'Page 1 (เฉพาะเลขหน้าสากล)' },
                        { id: 'raw_number', label: '1 (ตัวเลขล้วน)' },
                      ].map(item => (
                        <label
                          key={item.id}
                          className={`flex items-center justify-between px-3 py-2 rounded-xl border cursor-pointer transition-all ${
                            pnFormat === item.id
                              ? `${activeTheme.softBg} ${activeTheme.border} font-bold text-slate-900`
                              : 'bg-white border-slate-200 text-slate-600 hover:border-slate-300'
                          }`}
                        >
                          <div className="flex items-center gap-2">
                            <input
                              type="radio"
                              name="pnFormat"
                              value={item.id}
                              checked={pnFormat === item.id}
                              onChange={() => setPnFormat(item.id as any)}
                              className="accent-amber-600"
                            />
                            <span>{item.label}</span>
                          </div>
                        </label>
                      ))}
                    </div>
                  </div>

                  <div>
                    <span className="block font-bold text-slate-800 mb-1.5">ตำแหน่งบนหน้ากระดาษ</span>
                    <div className="grid grid-cols-3 gap-1.5 bg-slate-50 p-2 rounded-2xl border border-slate-200">
                      {[
                        { pos: 'top-left', label: 'ซ้ายบน' },
                        { pos: 'top-center', label: 'กลางบน' },
                        { pos: 'top-right', label: 'ขวาบน' },
                        { pos: 'bottom-left', label: 'ซ้ายล่าง' },
                        { pos: 'bottom-center', label: 'กลางล่าง' },
                        { pos: 'bottom-right', label: 'ขวาล่าง' },
                      ].map(item => (
                        <button
                          key={item.pos}
                          type="button"
                          onClick={() => setPnPosition(item.pos as any)}
                          className={`py-2 px-2 text-[11px] rounded-xl border font-bold cursor-pointer transition-all ${
                            pnPosition === item.pos
                              ? `${activeTheme.btn} border-transparent`
                              : 'bg-white text-slate-700 border-slate-200 hover:border-amber-300'
                          }`}
                        >
                          {item.label}
                        </button>
                      ))}
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-3 pt-1">
                    <div>
                      <label htmlFor="pn-font-size" className="block font-bold text-slate-800 mb-1">
                        ขนาด: <span className={`font-mono ${activeTheme.text}`}>{pnFontSize}pt</span>
                      </label>
                      <input
                        id="pn-font-size"
                        type="range"
                        min="8"
                        max="20"
                        value={pnFontSize}
                        onChange={e => setPnFontSize(parseInt(e.target.value, 10))}
                        className="w-full accent-amber-500 cursor-pointer"
                      />
                    </div>
                    <div>
                      <label htmlFor="pn-start-page" className="block font-bold text-slate-800 mb-1">
                        เริ่มที่หน้า
                      </label>
                      <input
                        id="pn-start-page"
                        type="number"
                        min="1"
                        max={numPages || 999}
                        value={pnStartPage}
                        onChange={e => setPnStartPage(Math.max(1, parseInt(e.target.value, 10) || 1))}
                        className="w-full border border-slate-200 rounded-xl p-1.5 text-xs font-mono bg-slate-50 text-center focus:outline-none focus:bg-white focus:border-amber-500"
                      />
                    </div>
                  </div>
                </div>
              )}

              {/* 11. WATERMARK INSPECTOR (Text + Image Logo + 6 Positions incl. Tiled) */}
              {activeTool === 'watermark' && (
                <div className="space-y-4">
                  {/* Type toggle: Text vs Image Logo */}
                  <div className="grid grid-cols-2 gap-1.5 bg-slate-100 p-1 rounded-xl border border-slate-200">
                    <button
                      type="button"
                      onClick={() => setWmMode('text')}
                      className={`py-1.5 px-2 rounded-lg text-xs font-bold transition cursor-pointer ${
                        wmMode === 'text' ? 'bg-amber-600 text-white shadow-xs' : 'text-slate-600 hover:bg-white'
                      }`}
                    >
                      ลายน้ำข้อความ
                    </button>
                    <button
                      type="button"
                      onClick={() => setWmMode('image')}
                      className={`py-1.5 px-2 rounded-lg text-xs font-bold transition cursor-pointer ${
                        wmMode === 'image' ? 'bg-amber-600 text-white shadow-xs' : 'text-slate-600 hover:bg-white'
                      }`}
                    >
                      ลายน้ำโลโก้/รูปภาพ
                    </button>
                  </div>

                  {wmMode === 'text' ? (
                    <div>
                      <label htmlFor="watermark-text-input" className="block font-bold text-slate-800 mb-1.5">
                        ข้อความลายน้ำ
                      </label>
                      <input
                        id="watermark-text-input"
                        type="text"
                        value={wmText}
                        onChange={e => setWmText(e.target.value)}
                        placeholder="เช่น สำเนาถูกต้อง, CONFIDENTIAL"
                        className="w-full border border-slate-200 rounded-xl p-2.5 text-xs focus:outline-none focus:border-amber-500 bg-slate-50 focus:bg-white"
                      />
                      <div className="flex flex-wrap gap-1.5 mt-2">
                        {['สำเนาถูกต้อง', 'CONFIDENTIAL', 'DRAFT', 'เอกสารยกเลิก'].map(preset => (
                          <button
                            key={preset}
                            type="button"
                            onClick={() => setWmText(preset)}
                            className={`text-[11px] px-2.5 py-1 rounded-lg border font-bold transition-all cursor-pointer ${
                              wmText === preset
                                ? `${activeTheme.softBg} ${activeTheme.border} ${activeTheme.text}`
                                : 'bg-slate-50 border-slate-200 text-slate-600 hover:bg-white'
                            }`}
                          >
                            {preset}
                          </button>
                        ))}
                      </div>
                    </div>
                  ) : (
                    <div className="space-y-2">
                      <label className="block font-bold text-slate-800 text-xs">อัปโหลดรูปโลโก้ลายน้ำ (PNG/JPG)</label>
                      <input
                        type="file"
                        accept="image/png,image/jpeg,image/webp"
                        onChange={e => {
                          const f = e.target.files?.[0];
                          if (f) {
                            setWmImageFile(f);
                            if (wmImagePreviewUrl) URL.revokeObjectURL(wmImagePreviewUrl);
                            setWmImagePreviewUrl(URL.createObjectURL(f));
                          }
                        }}
                        className="w-full text-xs text-slate-600 file:mr-2 file:py-1.5 file:px-3 file:rounded-xl file:border-0 file:text-xs file:font-bold file:bg-amber-50 file:text-amber-700 hover:file:bg-amber-100 cursor-pointer"
                      />
                      {wmImagePreviewUrl && (
                        <div className="p-2 bg-slate-50 rounded-xl border border-slate-200 flex items-center gap-2.5">
                          <img src={wmImagePreviewUrl} alt="Logo" className="w-10 h-10 object-contain bg-white rounded border" />
                          <span className="text-[11px] font-bold text-slate-700 truncate">{wmImageFile?.name}</span>
                        </div>
                      )}
                    </div>
                  )}

                  {/* Position Grid */}
                  <div>
                    <span className="block font-bold text-slate-800 mb-1.5 text-xs">ตำแหน่งวางลายน้ำ</span>
                    <div className="grid grid-cols-3 gap-1.5 bg-slate-50 p-1.5 rounded-xl border border-slate-200">
                      {[
                        { id: 'center', label: 'กลางหน้า' },
                        { id: 'tiled', label: 'เต็มหน้า (Tiled)' },
                        { id: 'top-left', label: 'ซ้ายบน' },
                        { id: 'top-right', label: 'ขวาบน' },
                        { id: 'bottom-left', label: 'ซ้ายล่าง' },
                        { id: 'bottom-right', label: 'ขวาล่าง' },
                      ].map(pos => (
                        <button
                          key={pos.id}
                          type="button"
                          onClick={() => setWmPosition(pos.id as WatermarkPosition)}
                          className={`py-1.5 px-1.5 text-[10px] rounded-lg border font-bold cursor-pointer transition ${
                            wmPosition === pos.id
                              ? 'bg-amber-600 text-white border-amber-600'
                              : 'bg-white text-slate-700 border-slate-200 hover:border-amber-300'
                          }`}
                        >
                          {pos.label}
                        </button>
                      ))}
                    </div>
                  </div>

                  <div className="space-y-3 pt-1">
                    {wmMode === 'text' && (
                      <div>
                        <label htmlFor="wm-fontsize" className="flex justify-between font-bold text-slate-800 mb-1">
                          <span>ขนาดตัวอักษร</span>
                          <span className={`font-mono ${activeTheme.text}`}>{wmFontSize}px</span>
                        </label>
                        <input
                          id="wm-fontsize"
                          type="range"
                          min="20"
                          max="100"
                          value={wmFontSize}
                          onChange={e => setWmFontSize(parseInt(e.target.value, 10))}
                          className="w-full accent-amber-500 cursor-pointer"
                        />
                      </div>
                    )}

                    <div>
                      <label htmlFor="wm-opacity" className="flex justify-between font-bold text-slate-800 mb-1">
                        <span>ความโปร่งใส</span>
                        <span className={`font-mono ${activeTheme.text}`}>{Math.round(wmOpacity * 100)}%</span>
                      </label>
                      <input
                        id="wm-opacity"
                        type="range"
                        min="0.05"
                        max="1.0"
                        step="0.05"
                        value={wmOpacity}
                        onChange={e => setWmOpacity(parseFloat(e.target.value))}
                        className="w-full accent-amber-500 cursor-pointer"
                      />
                    </div>

                    <div>
                      <label htmlFor="wm-rotation" className="flex justify-between font-bold text-slate-800 mb-1">
                        <span>องศาการเอียง</span>
                        <span className={`font-mono ${activeTheme.text}`}>{wmRotation}°</span>
                      </label>
                      <input
                        id="wm-rotation"
                        type="range"
                        min="-90"
                        max="90"
                        step="5"
                        value={wmRotation}
                        onChange={e => setWmRotation(parseInt(e.target.value, 10))}
                        className="w-full accent-amber-500 cursor-pointer"
                      />
                    </div>

                    {wmMode === 'text' && (
                      <div className="flex items-center justify-between pt-1">
                        <label htmlFor="wm-color" className="font-bold text-slate-800">
                          สีตราประทับลายน้ำ
                        </label>
                        <input
                          id="wm-color"
                          type="color"
                          value={wmColor}
                          onChange={e => setWmColor(e.target.value)}
                          className="w-9 h-9 rounded-xl border border-slate-200 cursor-pointer p-0.5 bg-white"
                        />
                      </div>
                    )}
                  </div>
                </div>
              )}

              {/* 12. REMOVE WATERMARK INSPECTOR */}
              {activeTool === 'remove_watermark' && (
                <div className="space-y-3">
                  <div className={`p-4 ${activeTheme.softBg} border ${activeTheme.border} rounded-2xl space-y-1.5`}>
                    <p className="font-extrabold text-slate-900">ถอดเลเยอร์ลายน้ำดิจิทัล (Byte-Safe)</p>
                    <p className="text-slate-600 leading-relaxed">
                      ตรวจสอบและถอด Watermark Object, Stamp และ Annotation Layer ออกจากโครงสร้าง PDF โดยรักษาสตรีมฟอนต์และเนื้อหาเดิม 100%
                    </p>
                  </div>
                  <div>
                    <label className="block text-xs font-bold text-slate-800 mb-1">
                      คำลายน้ำเฉพาะที่ต้องการลบ (ไม่บังคับ)
                    </label>
                    <input
                      type="text"
                      value={removeWmKeyword}
                      onChange={e => setRemoveWmKeyword(e.target.value)}
                      placeholder="เช่น ใช้สำหรับตรวจสอบความถูกต้อง, สำเนาถูกต้อง, DRAFT"
                      className="w-full px-3 py-2 border border-slate-300 rounded-xl text-xs bg-white"
                    />
                    <p className="text-[11px] text-slate-500 mt-1.5 leading-relaxed">
                      รองรับทั้งภาษาไทย (CID/ToUnicode) และภาษาอังกฤษ • หากไม่เลือกหน้าจะลบทุกหน้าอัตโนมัติ
                    </p>
                  </div>
                  {removeStatus && (
                    <div
                      className={`p-3.5 rounded-xl font-bold flex items-start gap-2 border ${
                        removeStatus.includes('เรียบร้อยแล้ว')
                          ? 'bg-emerald-50 border-emerald-200 text-emerald-950'
                          : 'bg-amber-50 border-amber-200 text-slate-900'
                      }`}
                    >
                      {removeStatus.includes('เรียบร้อยแล้ว') ? (
                        <CheckCircle2 size={15} className="text-emerald-600 shrink-0 mt-0.5" aria-hidden="true" />
                      ) : (
                        <Info size={15} className="text-amber-600 shrink-0 mt-0.5" aria-hidden="true" />
                      )}
                      <span>{removeStatus}</span>
                    </div>
                  )}
                </div>
              )}

              {/* 13. PROTECT PDF INSPECTOR */}
              {activeTool === 'protect' && (
                <div className="space-y-4">
                  <div>
                    <label htmlFor="protect-pw" className="block font-bold text-slate-800 mb-1.5">
                      ตั้งรหัสผ่านเปิดไฟล์ (Password)
                    </label>
                    <div className="relative">
                      <input
                        id="protect-pw"
                        type={protectShowPassword ? 'text' : 'password'}
                        value={protectPassword}
                        onChange={e => setProtectPassword(e.target.value)}
                        placeholder="ระบุรหัสผ่าน..."
                        className="w-full border border-slate-200 rounded-xl p-2.5 pr-9 text-xs bg-slate-50 focus:bg-white focus:outline-none focus:border-indigo-500"
                      />
                      <button
                        type="button"
                        onClick={() => setProtectShowPassword(!protectShowPassword)}
                        aria-label={protectShowPassword ? 'ซ่อนรหัสผ่าน' : 'แสดงรหัสผ่าน'}
                        className="absolute right-2.5 top-2.5 text-slate-400 hover:text-slate-700 cursor-pointer"
                      >
                        {protectShowPassword ? <EyeOff size={15} aria-hidden="true" /> : <Eye size={15} aria-hidden="true" />}
                      </button>
                    </div>
                  </div>

                  <div>
                    <label htmlFor="protect-confirm-pw" className="block font-bold text-slate-800 mb-1.5">
                      ยืนยันรหัสผ่านอีกครั้ง
                    </label>
                    <input
                      id="protect-confirm-pw"
                      type={protectShowPassword ? 'text' : 'password'}
                      value={protectConfirmPassword}
                      onChange={e => setProtectConfirmPassword(e.target.value)}
                      placeholder="ระบุรหัสผ่านซ้ำอีกครั้ง..."
                      className={`w-full border rounded-xl p-2.5 text-xs bg-slate-50 focus:bg-white focus:outline-none ${
                        protectConfirmPassword && protectPassword !== protectConfirmPassword
                          ? 'border-rose-500 focus:border-rose-600'
                          : 'border-slate-200 focus:border-indigo-500'
                      }`}
                    />
                    {protectConfirmPassword && protectPassword !== protectConfirmPassword && (
                      <p className="text-[11px] text-rose-600 font-bold mt-1">
                        รหัสผ่านทั้งสองช่องไม่ตรงกัน
                      </p>
                    )}
                  </div>

                  <div>
                    <span className="block font-bold text-slate-800 mb-1.5">มาตรฐานการเข้ารหัส</span>
                    <div className="grid grid-cols-2 gap-2">
                      {[
                        { id: 'AES-256', label: 'AES-256 bit' },
                        { id: 'RC4', label: 'RC4 128-bit' },
                      ].map(alg => (
                        <button
                          key={alg.id}
                          type="button"
                          onClick={() => setProtectAlgorithm(alg.id as 'AES-256' | 'RC4')}
                          className={`py-2.5 px-3 rounded-xl border font-mono font-bold text-center cursor-pointer transition-all ${
                            protectAlgorithm === alg.id
                              ? `${activeTheme.softBg} ${activeTheme.border} ${activeTheme.text} shadow-2xs`
                              : 'bg-slate-50 text-slate-600 border-slate-200 hover:bg-white'
                          }`}
                        >
                          {alg.label}
                        </button>
                      ))}
                    </div>
                  </div>

                  {protectStatus && (
                    <div
                      className={`p-3 rounded-xl border text-[11px] font-bold flex items-start gap-2 ${
                        protectStatus.startsWith('✅')
                          ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                          : protectStatus.startsWith('❌')
                            ? 'bg-rose-50 border-rose-200 text-rose-700'
                            : 'bg-sky-50 border-sky-200 text-sky-700'
                      }`}
                    >
                      <span className="leading-relaxed">{protectStatus}</span>
                    </div>
                  )}
                </div>
              )}

              {/* 14. UNLOCK PDF INSPECTOR */}
              {activeTool === 'unlock' && (
                <div className="space-y-4">
                  {unlockEncryptionInfo?.status === 'not_encrypted' ? (
                    <div className="p-3.5 bg-emerald-50 rounded-2xl border border-emerald-200 text-xs text-emerald-900 space-y-1.5 shadow-2xs">
                      <div className="font-extrabold flex items-center gap-1.5 text-emerald-800">
                        <CheckCircle2 size={15} className="text-emerald-600" />
                        <span>ไฟล์ไม่ได้เข้ารหัสผ่าน (Unencrypted)</span>
                      </div>
                      <p className="text-[11px] text-emerald-700 leading-relaxed">
                        เอกสารนี้สามารถเปิดอ่านได้ทันทีโดยไม่ต้องใช้รหัสผ่าน กดปุ่ม "เปิดดูและดาวน์โหลดเอกสาร" ด้านล่างได้เลย
                      </p>
                    </div>
                  ) : (
                    <div>
                      <label htmlFor="unlock-pw" className="block font-bold text-slate-800 mb-1.5">
                        รหัสผ่านปัจจุบันของไฟล์
                      </label>
                      <div className="relative">
                        <input
                          id="unlock-pw"
                          type={unlockShowPassword ? 'text' : 'password'}
                          value={unlockPassword}
                          onChange={e => {
                            setUnlockPassword(e.target.value);
                            if (unlockStatus?.startsWith('❌')) setUnlockStatus(null);
                          }}
                          onKeyDown={e => {
                            if (e.key === 'Enter' && files.length > 0 && unlockPassword && !isProcessing) {
                              e.preventDefault();
                              handleGenerate();
                            }
                          }}
                          placeholder="กรอกรหัสผ่านเดิมเพื่อถอดล็อค..."
                          className="w-full border border-slate-200 rounded-xl p-2.5 pr-9 text-xs bg-slate-50 focus:bg-white focus:outline-none focus:border-indigo-500"
                        />
                        <button
                          type="button"
                          onClick={() => setUnlockShowPassword(!unlockShowPassword)}
                          aria-label={unlockShowPassword ? 'ซ่อนรหัสผ่าน' : 'แสดงรหัสผ่าน'}
                          className="absolute right-2.5 top-2.5 text-slate-400 hover:text-slate-700 cursor-pointer"
                        >
                          {unlockShowPassword ? <EyeOff size={15} aria-hidden="true" /> : <Eye size={15} aria-hidden="true" />}
                        </button>
                      </div>
                      <p className="text-[11px] text-slate-500 mt-2 leading-relaxed">
                        เมื่อปลดล็อคสำเร็จ ระบบจะแสดงพรีวิวทุกหน้าบนกระดานทันที และดาวน์โหลดไฟล์ที่ถอดรหัสแล้วให้อัตโนมัติ
                      </p>
                    </div>
                  )}

                  {unlockStatus && (
                    <div
                      className={`p-3 rounded-xl border text-[11px] font-bold flex items-start gap-2 ${
                        unlockStatus.startsWith('✅')
                          ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                          : unlockStatus.startsWith('❌')
                            ? 'bg-rose-50 border-rose-200 text-rose-700'
                            : 'bg-teal-50 border-teal-200 text-teal-700'
                      }`}
                    >
                      <span className="leading-relaxed">{unlockStatus}</span>
                    </div>
                  )}
                </div>
              )}

              {activeTool === 'repair' && (
                <div className="space-y-4">
                  <div className="bg-slate-50 border border-slate-200/90 rounded-2xl p-4">
                    <span className="block text-xs font-extrabold text-slate-800 mb-2 flex items-center gap-1.5">
                      <Wrench size={14} className="text-teal-600" />
                      <span>สถานะการวิเคราะห์ไฟล์</span>
                    </span>

                    {isDiagnosing ? (
                      <div className="flex items-center gap-2 text-xs font-bold text-teal-700 py-2">
                        <RefreshCw size={14} className="animate-spin text-teal-600" />
                        <span>กำลังสแกนโครงสร้างไบต์...</span>
                      </div>
                    ) : repairDiagnosis ? (
                      <div className="space-y-2">
                        <div className="flex items-center justify-between text-xs pb-2 border-b border-slate-200/80">
                          <span className="text-slate-500">ประเภทไฟล์:</span>
                          <span className="font-extrabold text-slate-800 uppercase">{repairDiagnosis.fileType}</span>
                        </div>
                        <div className="flex items-center justify-between text-xs pb-2 border-b border-slate-200/80">
                          <span className="text-slate-500">การกู้คืน:</span>
                          <span
                            className={`font-extrabold px-2 py-0.5 rounded-full text-[10px] ${
                              repairDiagnosis.canRepair || deepScanResult?.canSalvage
                                ? 'bg-emerald-100 text-emerald-800'
                                : repairDiagnosis.isZeroFill
                                  ? 'bg-rose-100 text-rose-800'
                                  : 'bg-amber-100 text-amber-800'
                            }`}
                          >
                            {deepScanResult?.canSalvage || repairDiagnosis.canRepair ? 'ซ่อมแซมได้' : 'ไม่สามารถกู้ได้'}
                          </span>
                        </div>
                        {deepScanResult && (
                          <div className="flex items-center justify-between text-xs pb-2 border-b border-slate-200/80">
                            <span className="text-slate-500">Deep Scan:</span>
                            <span className="font-mono font-extrabold text-teal-700">
                              {deepScanResult.nonZeroRatio.toFixed(2)}% ข้อมูล
                            </span>
                          </div>
                        )}
                        {repairDiagnosis.repairedStats?.sheetsCount !== undefined && (
                          <div className="flex items-center justify-between text-xs pb-2 border-b border-slate-200/80">
                            <span className="text-slate-500">จำนวนแผ่นงาน:</span>
                            <span className="font-extrabold text-teal-700">{repairDiagnosis.repairedStats.sheetsCount} Sheets</span>
                          </div>
                        )}
                        {repairDiagnosis.repairedStats?.pagesCount !== undefined && (
                          <div className="flex items-center justify-between text-xs pb-2 border-b border-slate-200/80">
                            <span className="text-slate-500">จำนวนหน้า:</span>
                            <span className="font-extrabold text-indigo-700">{repairDiagnosis.repairedStats.pagesCount} Pages</span>
                          </div>
                        )}
                      </div>
                    ) : (
                      <p className="text-xs text-slate-500">ยังไม่มีข้อมูลการวิเคราะห์</p>
                    )}
                  </div>

                  <div className="p-3.5 bg-teal-50/50 border border-teal-100 rounded-2xl text-[11px] text-teal-900 leading-relaxed space-y-1.5">
                    <p className="font-bold flex items-center gap-1">
                      <Sparkles size={13} className="text-teal-600" />
                      <span>ระบบตรวจซ่อมแซมอัตโนมัติ:</span>
                    </p>
                    <p className="opacity-90">
                      • <strong>Excel (.xlsx):</strong> กู้คืนโครงสร้าง ZIP, สกัดแผ่นงาน XML ดิบ และประกอบ Workbook ใหม่
                    </p>
                    <p className="opacity-90">
                      • <strong>PDF (.pdf):</strong> สร้างตารางดัชนี XRef ใหม่ ซ่อมแซม Trailer และตัดขยะไบต์ต้นไฟล์
                    </p>
                  </div>
                </div>
              )}
            </div>

            {/* Bottom Sticky Action Dock */}
            <div className="sticky bottom-0 md:static p-4 border-t border-slate-200/80 bg-[#F8FAFC] shrink-0 z-10">
                <button
                  type="button"
                  data-testid="generate-pdf-btn"
                  onClick={handleGenerate}
                  disabled={isActionDisabled}
                  className={`w-full font-bold text-xs py-3.5 px-4 rounded-2xl flex items-center justify-center gap-2 transition-all cursor-pointer ${
                    isActionDisabled
                      ? 'bg-slate-200 text-slate-400 cursor-not-allowed shadow-none'
                      : activeTheme.btn
                  }`}
                >
                  {isProcessing ? (
                    <>
                      <RefreshCw size={16} className="animate-spin" aria-hidden="true" />
                      <span>กำลังประมวลผลเอกสาร...</span>
                    </>
                  ) : (
                    <>
                      <Download size={16} aria-hidden="true" />
                      <span>
                        {activeTool === 'img_to_pdf' && files.length > 0
                          ? `${currentToolMeta.ctaLabel} (${files.length} ภาพ)`
                          : isMergeFilesMode && files.length > 0
                          ? `รวมไฟล์และดาวน์โหลด PDF (${files.length} ไฟล์)`
                          : isMergePagesMode
                          ? organizeDocPages.length > 0
                            ? `รวมและบันทึก PDF (${organizeDocPages.length} หน้า)`
                            : 'รวมและบันทึก PDF รายหน้า'
                          : activeTool === 'remove_blank' && files.length > 0
                          ? isScanningBlanks
                            ? 'กำลังสแกนตรวจจับหน้าว่าง...'
                            : selectedPages.length > 0
                            ? `ลบหน้าว่างและดาวน์โหลด PDF (${selectedPages.length} หน้า)`
                            : currentToolMeta.ctaLabel
                          : activeTool === 'unlock' && unlockEncryptionInfo?.status === 'not_encrypted'
                          ? 'เปิดดูและดาวน์โหลดเอกสาร'
                          : activeTool === 'repair'
                          ? deepScanResult?.canSalvage
                            ? 'ดาวน์โหลดไฟล์กู้คืน (Deep Scan)'
                            : repairDiagnosis?.canRepair
                            ? 'ดาวน์โหลดไฟล์ที่ซ่อมแล้ว'
                            : 'เริ่มซ่อมแซม & ดาวน์โหลด'
                          : activeTool === 'split'
                          ? splitMode === 'ranges' && (splitMergeRanges || !rangesStr.includes(','))
                            ? 'แยกและดาวน์โหลด PDF'
                            : 'แยกหน้าและดาวน์โหลด ZIP'
                          : currentToolMeta.ctaLabel}
                      </span>
                    </>
                  )}
                </button>
            </div>
          </aside>
          )}
        </div>
      )}

      {/* Insert / Replace Page Modal */}
      <InsertPageModal
        isOpen={insertModalState.isOpen}
        mode={insertModalState.mode}
        targetSlot={insertModalState.targetSlot}
        totalCurrentPages={organizeDocPages.length}
        onClose={() => setInsertModalState(s => ({ ...s, isOpen: false }))}
        onConfirm={handleInsertConfirmed}
      />

      {/* Lightbox High-Resolution Page Preview Modal */}
      {zoomTarget && (
        <div
          data-testid="page-zoom-modal"
          onClick={() => setZoomTarget(null)}
          className="fixed inset-0 z-50 bg-slate-900/70 backdrop-blur-xs flex items-center justify-center p-4 animate-in fade-in duration-150"
        >
          <div
            onClick={e => e.stopPropagation()}
            className="bg-white rounded-3xl shadow-2xl border border-slate-200 max-w-3xl w-full max-h-[90vh] flex flex-col overflow-hidden"
          >
            <div className="px-6 py-4 border-b border-slate-200 flex items-center justify-between bg-[#F8FAFC]">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className={`w-8 h-8 rounded-xl ${activeTheme.iconBox} flex items-center justify-center shrink-0`}>
                  <ZoomIn size={16} aria-hidden="true" />
                </div>
                <div className="min-w-0">
                  <h3 className="text-xs md:text-sm font-extrabold text-slate-900 truncate">
                    {zoomTarget.title}
                  </h3>
                  <p className="text-[11px] text-slate-500">ภาพขยายหน้าเอกสาร (คลิกพื้นที่ว่างหรือปุ่ม X เพื่อปิด)</p>
                </div>
              </div>
              <button
                type="button"
                data-testid="close-zoom-modal-btn"
                onClick={() => setZoomTarget(null)}
                aria-label="ปิดหน้าต่างพรีวิว"
                className="p-2 rounded-xl bg-white border border-slate-200 text-slate-500 hover:text-slate-900 hover:bg-slate-100 cursor-pointer transition-colors"
              >
                <X size={16} aria-hidden="true" />
              </button>
            </div>

            <div className="flex-1 overflow-auto p-6 bg-[#EEF1F6] flex items-center justify-center">
              <div
                className="bg-white shadow-xl border border-slate-200/80 p-2 rounded-lg flex items-center justify-center transition-transform duration-200"
                style={{
                  transform: zoomTarget.rotation ? `rotate(${zoomTarget.rotation}deg)` : undefined,
                }}
              >
                {zoomTarget.isImage && zoomTarget.imageUrl ? (
                  <img
                    src={zoomTarget.imageUrl}
                    alt={zoomTarget.title}
                    className="max-h-[70vh] max-w-full object-contain rounded"
                  />
                ) : zoomTarget.file ? (
                  <Document file={zoomTarget.file}>
                    <Page
                      pageNumber={zoomTarget.pageNumber}
                      width={540}
                      devicePixelRatio={Math.max(typeof window !== 'undefined' ? window.devicePixelRatio || 1 : 1, 2.5)}
                      renderAnnotationLayer={false}
                      renderTextLayer={false}
                    />
                  </Document>
                ) : zoomTarget.imageUrl ? (
                  <img
                    src={zoomTarget.imageUrl}
                    alt={zoomTarget.title}
                    className="max-h-[70vh] max-w-full object-contain rounded"
                  />
                ) : (
                  <div className="p-8 text-slate-400 text-xs">ไม่สามารถแสดงตัวอย่างหน้าเอกสารได้</div>
                )}
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

