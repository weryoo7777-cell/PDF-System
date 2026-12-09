/**
 * PDF Assembly Core
 * Enterprise PDF Page Grafting, Immutable Reducers, History Manager, and Multi-Source Assembly.
 * Preserves MediaBox, CropBox, intrinsic rotation, and image aspect ratios without distortion.
 */

import { PDFDocument, degrees } from 'pdf-lib';
import { documentRegistry } from './pdfDocumentRegistry';

export interface PageModel {
  id: string;
  sourceDocumentId: string;
  sourcePageIndex: number; // 0-based index in source PDF (-1 for images)
  type: 'original' | 'inserted_pdf' | 'inserted_image';
  rotationDelta: number; // 0, 90, 180, 270
  label: string;
  thumbnailUrl: string;
  originalPageNumber?: number; // 1-based for display
}

/**
 * Pure Immutable Reducers for PDF Document Pages
 */
export const PageReducers = {
  /**
   * INSERT: Adds new pages at targetIndex. Existing pages from targetIndex onwards shift backwards (+N).
   * Original pages are NEVER mutated or overwritten.
   */
  insertPages: (pages: PageModel[], targetIndex: number, newPages: PageModel[]): PageModel[] => {
    const safeIndex = Math.max(0, Math.min(targetIndex, pages.length));
    return [
      ...pages.slice(0, safeIndex),
      ...newPages,
      ...pages.slice(safeIndex),
    ];
  },

  /**
   * REPLACE: Replaces ONLY the page at targetIndex with newPage. All other pages maintain their position.
   */
  replacePage: (pages: PageModel[], targetIndex: number, newPage: PageModel): PageModel[] => {
    if (targetIndex < 0 || targetIndex >= pages.length) return pages;
    return pages.map((page, idx) => (idx === targetIndex ? newPage : page));
  },

  /**
   * REORDER: Permutes a page from fromIndex to toIndex without losing or duplicating any pages.
   */
  reorderPages: (pages: PageModel[], fromIndex: number, toIndex: number): PageModel[] => {
    if (
      fromIndex === toIndex ||
      fromIndex < 0 ||
      toIndex < 0 ||
      fromIndex >= pages.length ||
      toIndex >= pages.length
    ) {
      return pages;
    }
    const item = pages[fromIndex];
    const withoutItem = pages.filter((_, idx) => idx !== fromIndex);
    return [
      ...withoutItem.slice(0, toIndex),
      item,
      ...withoutItem.slice(toIndex),
    ];
  },

  /**
   * MOVE BEFORE: Moves sourcePageId directly before targetPageId.
   */
  movePageBefore: (pages: PageModel[], sourcePageId: string, targetPageId: string): PageModel[] => {
    if (sourcePageId === targetPageId) return pages;
    const sourceIndex = pages.findIndex(p => p.id === sourcePageId);
    const targetIndex = pages.findIndex(p => p.id === targetPageId);
    if (sourceIndex === -1 || targetIndex === -1) return pages;

    const sourceItem = pages[sourceIndex];
    const withoutItem = pages.filter(p => p.id !== sourcePageId);
    const newTargetIndex = withoutItem.findIndex(p => p.id === targetPageId);
    if (newTargetIndex === -1) return pages;

    return [
      ...withoutItem.slice(0, newTargetIndex),
      sourceItem,
      ...withoutItem.slice(newTargetIndex),
    ];
  },

  /**
   * MOVE AFTER: Moves sourcePageId directly after targetPageId.
   */
  movePageAfter: (pages: PageModel[], sourcePageId: string, targetPageId: string): PageModel[] => {
    if (sourcePageId === targetPageId) return pages;
    const sourceIndex = pages.findIndex(p => p.id === sourcePageId);
    const targetIndex = pages.findIndex(p => p.id === targetPageId);
    if (sourceIndex === -1 || targetIndex === -1) return pages;

    const sourceItem = pages[sourceIndex];
    const withoutItem = pages.filter(p => p.id !== sourcePageId);
    const newTargetIndex = withoutItem.findIndex(p => p.id === targetPageId);
    if (newTargetIndex === -1) return pages;

    return [
      ...withoutItem.slice(0, newTargetIndex + 1),
      sourceItem,
      ...withoutItem.slice(newTargetIndex + 1),
    ];
  },

  /**
   * ROTATE: Rotates a page by deltaDegrees (accumulative mod 360).
   */
  rotatePage: (pages: PageModel[], pageId: string, deltaDegrees: number): PageModel[] => {
    return pages.map(page =>
      page.id === pageId
        ? {
            ...page,
            rotationDelta: (((page.rotationDelta + deltaDegrees) % 360) + 360) % 360,
          }
        : page
    );
  },

  /**
   * DELETE: Removes a page by pageId. Subsequent pages shift forward (-1).
   */
  deletePage: (pages: PageModel[], pageId: string): PageModel[] => {
    return pages.filter(page => page.id !== pageId);
  },
};

/**
 * Lightweight History Manager (< 10 KB per snapshot)
 * Stores only immutable PageModel[] references (does not store heavy PDF byte blobs).
 */
export interface HistoryStack {
  past: PageModel[][];
  present: PageModel[];
  future: PageModel[][];
}

export function createInitialHistory(initialPages: PageModel[]): HistoryStack {
  return {
    past: [],
    present: initialPages,
    future: [],
  };
}

export function pushHistory(history: HistoryStack, newPages: PageModel[]): HistoryStack {
  // Only push previous state to past if it contains valid pages
  const shouldPush = history.present && history.present.length > 0;
  return {
    past: shouldPush ? [...history.past.slice(-49), history.present] : history.past,
    present: newPages,
    future: [], // New action clears future redo branch
  };
}

export function undoHistory(history: HistoryStack): HistoryStack | null {
  if (history.past.length === 0) return null;
  const previous = history.past[history.past.length - 1];
  if (!previous || previous.length === 0) return null; // Never revert to empty state
  const newPast = history.past.slice(0, -1);
  return {
    past: newPast,
    present: previous,
    future: [history.present, ...history.future],
  };
}

export function redoHistory(history: HistoryStack): HistoryStack | null {
  if (history.future.length === 0) return null;
  const next = history.future[0];
  const newFuture = history.future.slice(1);
  return {
    past: [...history.past, history.present],
    present: next,
    future: newFuture,
  };
}

/**
 * Multi-Source PDF Export Engine
 * Grafts pages from multiple source documents (PDFs + JPG/PNG images).
 * Preserves MediaBox, CropBox, native page rotation, and image aspect ratio.
 */
export async function buildCustomOrganizedPdf(
  pages: PageModel[],
  imageFitPolicy: 'fit_a4' | 'original_size' = 'fit_a4'
): Promise<Uint8Array> {
  if (pages.length === 0) {
    throw new Error('ไม่พบหน้าเอกสารสำหรับ Export');
  }

  const mergedPdf = await PDFDocument.create();
  const loadedPdfDocs = new Map<string, PDFDocument>();

  for (let i = 0; i < pages.length; i++) {
    const pageItem = pages[i];
    const registeredDoc = documentRegistry.getDocument(pageItem.sourceDocumentId);
    if (!registeredDoc) {
      throw new Error(`ไม่พบเอกสารต้นฉบับสำหรับหน้า "${pageItem.label}" (ID: ${pageItem.sourceDocumentId})`);
    }

    if (pageItem.type === 'inserted_image' || registeredDoc.type === 'image') {
      // Image Page Assembly with Aspect Ratio Preservation
      const imgBytes = await registeredDoc.file.slice(0).arrayBuffer();
      const isPng =
        registeredDoc.file.type.includes('png') ||
        registeredDoc.fileName.toLowerCase().endsWith('.png');
      const embeddedImg = isPng
        ? await mergedPdf.embedPng(imgBytes)
        : await mergedPdf.embedJpg(imgBytes);

      const imgWidth = embeddedImg.width;
      const imgHeight = embeddedImg.height;

      if (imageFitPolicy === 'fit_a4') {
        // Standard ISO A4 dimensions in PDF points (72 DPI): 595.28 x 841.89 pt
        const A4_W = 595.28;
        const A4_H = 841.89;

        // Strict Aspect Ratio Preservation (Zero distortion)
        const scale = Math.min(A4_W / imgWidth, A4_H / imgHeight);
        const drawW = imgWidth * scale;
        const drawH = imgHeight * scale;
        const xOffset = (A4_W - drawW) / 2;
        const yOffset = (A4_H - drawH) / 2;

        const newPage = mergedPdf.addPage([A4_W, A4_H]);
        newPage.drawImage(embeddedImg, {
          x: xOffset,
          y: yOffset,
          width: drawW,
          height: drawH,
        });

        if (pageItem.rotationDelta !== 0) {
          newPage.setRotation(degrees(pageItem.rotationDelta));
        }
      } else {
        // Original Pixel Size
        const newPage = mergedPdf.addPage([imgWidth, imgHeight]);
        newPage.drawImage(embeddedImg, {
          x: 0,
          y: 0,
          width: imgWidth,
          height: imgHeight,
        });

        if (pageItem.rotationDelta !== 0) {
          newPage.setRotation(degrees(pageItem.rotationDelta));
        }
      }
    } else {
      // PDF Page Grafting with MediaBox, CropBox & Intrinsic Rotation Preservation
      let sourcePdfDoc = loadedPdfDocs.get(pageItem.sourceDocumentId);
      if (!sourcePdfDoc) {
        const buffer = await registeredDoc.file.slice(0).arrayBuffer();
        sourcePdfDoc = await PDFDocument.load(buffer);
        loadedPdfDocs.set(pageItem.sourceDocumentId, sourcePdfDoc);
      }

      const totalSourcePages = sourcePdfDoc.getPageCount();
      const targetIndex = Math.max(0, Math.min(pageItem.sourcePageIndex, totalSourcePages - 1));

      // copyPages preserves MediaBox, CropBox, BleedBox, TrimBox exactly
      const [copiedPage] = await mergedPdf.copyPages(sourcePdfDoc, [targetIndex]);

      // Apply intrinsic rotation + rotationDelta
      const intrinsicAngle = copiedPage.getRotation().angle;
      const finalAngle = (((intrinsicAngle + pageItem.rotationDelta) % 360) + 360) % 360;
      copiedPage.setRotation(degrees(finalAngle));

      mergedPdf.addPage(copiedPage);
    }
  }

  // Pre-export Sanity Verification
  const outputBytes = await mergedPdf.save();
  const verifyDoc = await PDFDocument.load(outputBytes);
  if (verifyDoc.getPageCount() !== pages.length) {
    throw new Error(
      `การสร้างไฟล์ผิดพลาด: จำนวนหน้าที่สร้าง (${verifyDoc.getPageCount()}) ไม่ตรงกับจำนวนที่ระบุ (${pages.length})`
    );
  }

  return outputBytes;
}
