import { PDFDocument, rgb, degrees, PDFName, PDFString, PDFTextField, PDFCheckBox } from 'pdf-lib';
import { PdfCoordinateEngine, type NormalizedRect, type PdfBox } from './pdfCoordinateEngine.ts';
import { embedAnyImageInPdf } from './pdfToolsCore';

/**
 * วาดเครื่องหมายติ๊กถูก (✓) หรือกากบาท (✗) ด้วยเส้นเวกเตอร์ (drawLine)
 * ไม่พึ่งฟอนต์ (แก้ปัญหา Sarabun ไม่มี glyph U+2713/U+2717 และแก้ WinAnsi crash 100%)
 * พร้อมรองรับการหมุนหน้า PDF 0° / 90° / 180° / 270°
 */
function drawVectorCheckOrCross(
  page: any,
  type: 'checkmark' | 'cross',
  x: number,
  y: number,
  width: number,
  height: number,
  rotateDeg: number,
  color: any
) {
  const rad = (rotateDeg * Math.PI) / 180;
  const cos = Math.cos(rad);
  const sin = Math.sin(rad);
  const side = Math.max(8, Math.min(width, height));
  const offX = Math.max(0, (width - side) / 2);
  const offY = Math.max(0, (height - side) / 2);
  const mapPt = (lx: number, ly: number) => ({
    x: x + (offX + lx) * cos - (offY + ly) * sin,
    y: y + (offX + lx) * sin + (offY + ly) * cos,
  });
  const thickness = Math.max(1.6, Math.min(4.5, side * 0.14));

  if (type === 'checkmark') {
    const p1 = mapPt(side * 0.14, side * 0.48);
    const p2 = mapPt(side * 0.42, side * 0.18);
    const p3 = mapPt(side * 0.88, side * 0.82);
    page.drawLine({ start: p1, end: p2, thickness, color });
    page.drawLine({ start: p2, end: p3, thickness, color });
  } else {
    const a1 = mapPt(side * 0.18, side * 0.18);
    const a2 = mapPt(side * 0.82, side * 0.82);
    const b1 = mapPt(side * 0.18, side * 0.82);
    const b2 = mapPt(side * 0.82, side * 0.18);
    page.drawLine({ start: a1, end: a2, thickness, color });
    page.drawLine({ start: b1, end: b2, thickness, color });
  }
}

export type FormEntryType = 'text' | 'checkmark' | 'cross' | 'date' | 'signature' | 'digits' | 'stamp' | 'redact' | 'whiteout';

export interface FormEntry {
  id: string;
  page: number; // 1-indexed
  type: FormEntryType;
  norm: NormalizedRect; // Canonical normalized (u, v, uw, vh) in range [0, 1]
  
  // Content values
  text?: string;
  fontSize?: number;
  color?: { r: number; g: number; b: number };
  imageBase64?: string; // For signature (data:image/png;base64,...)
  checked?: boolean;
  letterSpacing?: number; // For digit spacing (ID cards / Tax ID)
  
  // Validation & Form metadata
  isRequired?: boolean;
  fieldName?: string;
  acroFormFieldName?: string; // If mapped to a real AcroForm field
}

export interface AcroFieldInfo {
  name: string;
  type: 'text' | 'checkbox' | 'dropdown' | 'radio' | 'unknown';
  value?: string | boolean;
  page?: number;
}

export interface ValidationIssue {
  id: string;
  page: number;
  type: 'error' | 'warning';
  message: string;
}

export interface ExportFormOptions {
  mode: 'flattened' | 'editable';
  fontBytes?: Uint8Array;
  acroValues?: Record<string, string | boolean>;
}

/**
 * 1. Detect existing AcroForm interactive fields inside a PDF
 */
export async function detectAcroForm(pdfBytes: Uint8Array | ArrayBuffer): Promise<{
  hasAcroForm: boolean;
  fields: AcroFieldInfo[];
}> {
  try {
    const pdfDoc = await PDFDocument.load(pdfBytes, { ignoreEncryption: true });
    const form = pdfDoc.getForm();
    const rawFields = form.getFields();

    if (!rawFields || rawFields.length === 0) {
      return { hasAcroForm: false, fields: [] };
    }

    const fields: AcroFieldInfo[] = [];
    for (const field of rawFields) {
      const name = field.getName();
      let type: AcroFieldInfo['type'] = 'unknown';
      let val: string | boolean | undefined = undefined;

      if (field instanceof PDFTextField) {
        type = 'text';
        try { val = field.getText() || ''; } catch { val = ''; }
      } else if (field instanceof PDFCheckBox) {
        type = 'checkbox';
        try { val = field.isChecked(); } catch { val = false; }
      } else {
        type = 'unknown';
      }

      fields.push({ name, type, value: val });
    }

    return {
      hasAcroForm: fields.length > 0,
      fields
    };
  } catch (err) {
    console.warn('[detectAcroForm] Failed to inspect AcroForm:', err);
    return { hasAcroForm: false, fields: [] };
  }
}

/**
 * 2. Pre-Export Validation Engine
 */
export function validateFormBeforeExport(
  entries: FormEntry[],
  numPages: number = 1
): { isValid: boolean; issues: ValidationIssue[] } {
  const issues: ValidationIssue[] = [];

  for (const entry of entries) {
    if (entry.page < 1 || entry.page > numPages) {
      issues.push({
        id: entry.id,
        page: entry.page,
        type: 'error',
        message: `Object อยู่ในหน้าที่ ${entry.page} ซึ่งอยู่นอกเหนือจำนวนหน้าเอกสาร (มีทั้งหมด ${numPages} หน้า)`
      });
      continue;
    }

    // A. Boundary Validation
    const bounds = PdfCoordinateEngine.validateBounds(entry.norm);
    if (!bounds.isValid) {
      let side = '';
      if (bounds.clippedLeft) side += 'ซ้าย ';
      if (bounds.clippedRight) side += 'ขวา ';
      if (bounds.clippedTop) side += 'บน ';
      if (bounds.clippedBottom) side += 'ล่าง ';
      issues.push({
        id: entry.id,
        page: entry.page,
        type: 'warning',
        message: `ตำแหน่งหลุดขอบกระดาษด้าน (${side.trim()}) อาจทำให้เนื้อหาถูกตัดขาด`
      });
    }

    // B. Required Field Validation
    if (entry.isRequired) {
      if (entry.type === 'text' || entry.type === 'date' || entry.type === 'digits') {
        if (!entry.text || entry.text.trim() === '') {
          issues.push({
            id: entry.id,
            page: entry.page,
            type: 'error',
            message: `ช่อง "${entry.fieldName || 'ข้อความ'}" เป็นฟิลด์จำเป็น แต่ยังไม่ได้กรอกข้อมูล`
          });
        }
      } else if (entry.type === 'signature') {
        if (!entry.imageBase64) {
          issues.push({
            id: entry.id,
            page: entry.page,
            type: 'error',
            message: 'จำเป็นต้องลงลายมือชื่อ แต่ยังไม่ได้เซ็นชื่อ'
          });
        }
      }
    }

    // C. Signature Aspect & Size Check
    if (entry.type === 'signature') {
      if (!entry.imageBase64) {
        issues.push({
          id: entry.id,
          page: entry.page,
          type: 'warning',
          message: 'พบลายเซ็นว่างเปล่าที่ยังไม่ได้วาดลายมือชื่อ'
        });
      } else if (entry.norm.uw < 0.04 || entry.norm.vh < 0.02) {
        issues.push({
          id: entry.id,
          page: entry.page,
          type: 'warning',
          message: 'ขนาดลายเซ็นเล็กเกินไป อาจทำให้มองไม่เห็นตอนพิมพ์'
        });
      }
    }

    // D. Text Clipping Check: Only warn if text genuinely leaks beyond page margin
    if ((entry.type === 'text' || entry.type === 'date') && entry.text) {
      const estimatedCharWidthPercent = ((entry.fontSize || 14) * 0.55) / 595; // Ratio on A4 width
      const estimatedTotalWidthPercent = entry.text.length * estimatedCharWidthPercent;
      if (entry.norm.u + estimatedTotalWidthPercent > 1.02) {
        issues.push({
          id: entry.id,
          page: entry.page,
          type: 'warning',
          message: `ข้อความ "${entry.text.substring(0, 15)}..." มีความยาวล้นขอบกระดาษด้านขวา`
        });
      }
    }
  }

  const hasErrors = issues.some(i => i.type === 'error');
  return {
    isValid: !hasErrors,
    issues
  };
}

/**
 * 3. Export Filled PDF (Flattened vs Editable AcroForm)
 */
export async function exportFilledPdf(
  originalPdfBytes: Uint8Array | ArrayBuffer,
  entries: FormEntry[],
  options: ExportFormOptions
): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.load(originalPdfBytes, { ignoreEncryption: true });

  // 1. Embed Thai Font (Sarabun-Regular.ttf) with fontkit
  let embeddedFont: any = null;
  try {
    const fontkit = await import('@pdf-lib/fontkit');
    pdfDoc.registerFontkit(fontkit.default || fontkit);

    let fontData = options.fontBytes;
    if (!fontData && typeof window !== 'undefined') {
      const resp = await fetch('/fonts/Sarabun-Regular.ttf');
      if (resp.ok) {
        const buf = await resp.arrayBuffer();
        fontData = new Uint8Array(buf);
      }
    }

    if (fontData) {
      embeddedFont = await pdfDoc.embedFont(fontData, { subset: true });
    }
  } catch (err) {
    console.warn('[exportFilledPdf] Fontkit embedding fallback:', err);
  }

  const totalPages = pdfDoc.getPageCount();
  const form = pdfDoc.getForm();

  // 1.1 Apply interactive AcroForm field values (if user typed into native form inputs)
  if (options.acroValues) {
    for (const [fieldName, val] of Object.entries(options.acroValues)) {
      try {
        const field = form.getField(fieldName);
        if (field instanceof PDFTextField) {
          field.setText(String(val ?? ''));
        } else if (field instanceof PDFCheckBox) {
          if (val) field.check();
          else field.uncheck();
        }
      } catch {
        // field may not exist in AcroForm or is read-only
      }
    }
  }

  // 2. Iterate each page and apply entries
  for (let pageIdx = 0; pageIdx < totalPages; pageIdx++) {
    const pageNum = pageIdx + 1;
    const page = pdfDoc.getPage(pageIdx);
    
    // Read CropBox or MediaBox
    const cropBox = page.getCropBox() || page.getMediaBox();
    const rotation = page.getRotation().angle;
    const box: PdfBox = {
      x: cropBox.x,
      y: cropBox.y,
      width: cropBox.width,
      height: cropBox.height,
      rotation,
    };

    // Draw whiteout patches FIRST so replacement text layered over them stays visible
    const pageEntries = entries
      .filter(e => e.page === pageNum)
      .sort((a, b) => (a.type === 'whiteout' ? -1 : b.type === 'whiteout' ? 1 : 0));

    for (const entry of pageEntries) {
      const fontSize = entry.fontSize || 14;
      const color = entry.color ? rgb(entry.color.r, entry.color.g, entry.color.b) : rgb(0, 0, 0);

      if (entry.type === 'whiteout') {
        const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, false, fontSize);
        page.drawRectangle({
          x: pt.x,
          y: pt.y,
          width: pt.width,
          height: pt.height,
          color: rgb(1, 1, 1),
          rotate: degrees(pt.rotateDegrees),
        });
      } else if (entry.type === 'text' || entry.type === 'date') {
        const textToDraw = entry.text || '';
        if (!textToDraw && options.mode !== 'editable') continue;

        // If editable mode and mapped to an existing AcroForm text field:
        if (options.mode === 'editable' && entry.acroFormFieldName) {
          try {
            const tf = form.getTextField(entry.acroFormFieldName);
            tf.setText(textToDraw);
            continue;
          } catch {
            // Field not found in form, fallback to drawing / creating
          }
        }

        if (options.mode === 'editable') {
          // In editable mode, create a real interactive AcroForm text field
          try {
            const fieldId = (entry.fieldName || `field_${entry.id}`).replace(/[^a-zA-Z0-9_]/g, '_');
            const tf = form.createTextField(fieldId);
            const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, false, fontSize);
            tf.addToPage(page, {
              x: pt.x,
              y: pt.y,
              width: Math.max(pt.width, 80),
              height: Math.max(pt.height, fontSize + 10),
              borderWidth: 1,
              font: embeddedFont || undefined,
            });
            if (textToDraw) tf.setText(textToDraw);
            continue;
          } catch (e) {
            console.warn('[exportFilledPdf] Failed to create interactive text field, falling back to drawText:', e);
          }
        }

        if (!textToDraw) continue;
        // Draw flattened text directly
        const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, true, fontSize);
        page.drawText(textToDraw, {
          x: pt.x,
          y: pt.y,
          size: fontSize,
          font: embeddedFont || undefined,
          color,
          rotate: degrees(pt.rotateDegrees),
        });
      } else if (entry.type === 'digits') {
        // Individual spaced characters (e.g. ID card 13 digits [1][2][3]...)
        const rawText = entry.text || '';
        const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, true, fontSize);
        const cellCount = Math.max(rawText.length, 13);
        const cellWidth = pt.width / cellCount;
        const rad = (pt.rotateDegrees * Math.PI) / 180;
        const cosR = Math.cos(rad);
        const sinR = Math.sin(rad);

        for (let cIdx = 0; cIdx < rawText.length; cIdx++) {
          const char = rawText[cIdx];
          const offsetAlongX = (cIdx * cellWidth) + (cellWidth * 0.25);
          page.drawText(char, {
            x: pt.x + offsetAlongX * cosR,
            y: pt.y + offsetAlongX * sinR,
            size: fontSize,
            font: embeddedFont || undefined,
            color,
            rotate: degrees(pt.rotateDegrees),
          });
        }
      } else if (entry.type === 'checkmark' || entry.type === 'cross') {
        if (options.mode === 'editable' && entry.type === 'checkmark') {
          try {
            const cbId = (entry.fieldName || `check_${entry.id}`).replace(/[^a-zA-Z0-9_]/g, '_');
            const cb = form.createCheckBox(cbId);
            const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, false, fontSize);
            cb.addToPage(page, {
              x: pt.x,
              y: pt.y,
              width: Math.max(14, Math.min(pt.width, 22)),
              height: Math.max(14, Math.min(pt.height, 22)),
              borderWidth: 1,
            });
            if (entry.checked !== false) cb.check();
            continue;
          } catch {}
        }
        const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, false, fontSize);
        const symW = Math.max(pt.width, fontSize * 1.1);
        const symH = Math.max(pt.height, fontSize * 1.1);
        drawVectorCheckOrCross(page, entry.type, pt.x, pt.y, symW, symH, pt.rotateDegrees, color);
      } else if (entry.type === 'signature' || entry.type === 'stamp') {
        if (!entry.imageBase64) continue;
        try {
          const mimeMatch = entry.imageBase64.match(/^data:([^;]+);base64,/i);
          const mimeHint = mimeMatch ? mimeMatch[1] : 'image/png';
          const base64Data = entry.imageBase64.includes(',')
            ? entry.imageBase64.split(',')[1]
            : entry.imageBase64;
          
          const imageBytes = Uint8Array.from(atob(base64Data), c => c.charCodeAt(0));
          const embeddedImage = await embedAnyImageInPdf(pdfDoc, imageBytes, mimeHint);

          const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, false, fontSize);

          page.drawImage(embeddedImage, {
            x: pt.x,
            y: pt.y,
            width: pt.width,
            height: pt.height,
            rotate: degrees(pt.rotateDegrees),
          });
        } catch (imgErr) {
          console.error('[exportFilledPdf] Failed to embed image:', imgErr);
        }
      } else if (entry.type === 'redact') {
        // Redact draws an opaque solid black rectangle
        const pt = PdfCoordinateEngine.normalizedToPdfPoints(entry.norm, box, false, fontSize);
        page.drawRectangle({
          x: pt.x,
          y: pt.y,
          width: pt.width,
          height: pt.height,
          color: rgb(0, 0, 0),
          rotate: degrees(pt.rotateDegrees),
        });
      }
    }
  }

  // 3. Update field appearances with Sarabun font & Flatten form fields
  if (embeddedFont) {
    try {
      form.updateFieldAppearances(embeddedFont);
    } catch (e) {
      console.warn('[exportFilledPdf] form.updateFieldAppearances warning:', e);
    }
  }

  if (options.mode === 'flattened') {
    try {
      form.flatten();
    } catch (flattenErr) {
      console.warn('[exportFilledPdf] AcroForm has non-standard fields, skipping full form.flatten:', flattenErr);
      // Fallback: draw text directly onto widget rectangles if flatten fails
      if (options.acroValues) {
        for (const [fieldName, val] of Object.entries(options.acroValues)) {
          if (val === undefined || val === null || val === '') continue;
          try {
            const field = form.getField(fieldName);
            const widgets = (field as any).acroField?.getWidgets?.() || [];
            for (const w of widgets) {
              const rect = w.getRectangle();
              const pageRef = w.P();
              let targetPage = pageRef ? pdfDoc.getPages().find(p => p.ref === pageRef) : null;
              if (!targetPage) targetPage = pdfDoc.getPages()[0];
              if (targetPage && rect) {
                if (field instanceof PDFCheckBox) {
                  if (val) {
                    drawVectorCheckOrCross(
                      targetPage,
                      'checkmark',
                      rect.x,
                      rect.y,
                      Math.max(8, rect.width),
                      Math.max(8, rect.height),
                      0,
                      rgb(0, 0, 0)
                    );
                  }
                } else {
                  const strVal = String(val);
                  const fs = Math.max(8, Math.min(rect.height * 0.72, 12));
                  targetPage.drawText(strVal, {
                    x: rect.x + 2,
                    y: rect.y + Math.max(2, (rect.height - fs) / 2),
                    size: fs,
                    font: embeddedFont || undefined,
                    color: rgb(0, 0, 0),
                  });
                }
              }
            }
          } catch {}
        }
      }
    }
  }

  return await pdfDoc.save({ updateFieldAppearances: false });
}
