/**
 * PDF Coordinate Engine (Task 0 & 1)
 * Handles robust coordinate transformation between:
 * 1. Screen Viewport (DOM pixels, top-left origin)
 * 2. Normalized Canonical Coordinates (u, v in range [0, 1])
 * 3. PDF Native Point Coordinates (bottom-left origin, accounting for MediaBox, CropBox, Rotation, and Margins)
 */

export interface NormalizedRect {
  u: number;      // 0.0 to 1.0 (left to right)
  v: number;      // 0.0 to 1.0 (top to bottom)
  uw: number;     // 0.0 to 1.0 (normalized width)
  vh: number;     // 0.0 to 1.0 (normalized height)
}

export interface ScreenRect {
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PdfBox {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number; // 0, 90, 180, 270 degrees
}

export interface TransformedPdfCoord {
  x: number;
  y: number;
  width: number;
  height: number;
  rotateDegrees: number;
}

export class PdfCoordinateEngine {
  /**
   * Converts screen (DOM) pixel coordinates to normalized (u, v) space [0..1]
   */
  static screenToNormalized(screen: ScreenRect, viewportWidth: number, viewportHeight: number): NormalizedRect {
    const safeW = Math.max(1, viewportWidth);
    const safeH = Math.max(1, viewportHeight);

    return {
      u: Math.max(0, Math.min(1, screen.x / safeW)),
      v: Math.max(0, Math.min(1, screen.y / safeH)),
      uw: Math.max(0, Math.min(1, screen.width / safeW)),
      vh: Math.max(0, Math.min(1, screen.height / safeH)),
    };
  }

  /**
   * Converts normalized (u, v) space back to screen DOM pixels for rendering overlays at any zoom
   */
  static normalizedToScreen(norm: NormalizedRect, viewportWidth: number, viewportHeight: number): ScreenRect {
    return {
      x: norm.u * viewportWidth,
      y: norm.v * viewportHeight,
      width: norm.uw * viewportWidth,
      height: norm.vh * viewportHeight,
    };
  }

  /**
   * Converts normalized (u, v) coordinates to native PDF points for pdf-lib or PyMuPDF,
   * taking into account CropBox origin offset and Page Rotation (0, 90, 180, 270).
   */
  static normalizedToPdfPoints(
    norm: NormalizedRect,
    box: PdfBox,
    isTextBaseline: boolean = false,
    fontSize: number = 14
  ): TransformedPdfCoord {
    const rot = ((box.rotation % 360) + 360) % 360;
    const originX = box.x || 0;
    const originY = box.y || 0;
    const rawW = box.width;
    const rawH = box.height;

    // Depending on rotation, the visible dimensions to the user are:
    // If rot is 0 or 180: visibleW = rawW, visibleH = rawH
    // If rot is 90 or 270: visibleW = rawH, visibleH = rawW

    if (rot === 0) {
      const pdfW = norm.uw * rawW;
      const pdfH = norm.vh * rawH;
      const pdfX = originX + norm.u * rawW;
      // In PDF, y=0 is bottom, so top is originY + rawH
      // Top of rect in PDF coords = originY + (1.0 - norm.v) * rawH
      // Bottom of rect in PDF coords = originY + (1.0 - (norm.v + norm.vh)) * rawH
      const pdfY = isTextBaseline
        ? originY + (1.0 - norm.v) * rawH - (fontSize * 0.8)
        : originY + (1.0 - (norm.v + norm.vh)) * rawH;

      return {
        x: pdfX,
        y: pdfY,
        width: pdfW,
        height: pdfH,
        rotateDegrees: 0,
      };
    } else if (rot === 90) {
      // 90 deg clockwise rotation in PDF
      // User screen sees: width = rawH, height = rawW
      const visibleW = rawH;
      const visibleH = rawW;
      const pdfW = norm.uw * visibleW;
      const pdfH = norm.vh * visibleH;
      
      const pdfX = originX + (1.0 - (norm.v + norm.vh)) * visibleH;
      const pdfY = isTextBaseline
        ? originY + (1.0 - (norm.u + norm.uw)) * visibleW + (fontSize * 0.2)
        : originY + (1.0 - (norm.u + norm.uw)) * visibleW;

      return {
        x: pdfX,
        y: pdfY,
        width: pdfH,
        height: pdfW,
        rotateDegrees: 90,
      };
    } else if (rot === 180) {
      const pdfW = norm.uw * rawW;
      const pdfH = norm.vh * rawH;
      const pdfX = originX + (1.0 - (norm.u + norm.uw)) * rawW;
      const pdfY = isTextBaseline
        ? originY + norm.v * rawH + (fontSize * 0.8)
        : originY + norm.v * rawH;

      return {
        x: pdfX,
        y: pdfY,
        width: pdfW,
        height: pdfH,
        rotateDegrees: 180,
      };
    } else { // 270 deg
      const visibleW = rawH;
      const visibleH = rawW;
      const pdfW = norm.uw * visibleW;
      const pdfH = norm.vh * visibleH;

      const pdfX = originX + norm.v * visibleH;
      const pdfY = originY + norm.u * visibleW;

      return {
        x: pdfX,
        y: pdfY,
        width: pdfH,
        height: pdfW,
        rotateDegrees: 270,
      };
    }
  }

  /**
   * Pre-Export Boundary Validator:
   * Validates whether an object is within the visible boundaries of the PDF page.
   */
  static validateBounds(norm: NormalizedRect): {
    isValid: boolean;
    clippedLeft: boolean;
    clippedRight: boolean;
    clippedTop: boolean;
    clippedBottom: boolean;
  } {
    const clippedLeft = norm.u < 0;
    const clippedRight = (norm.u + norm.uw) > 1.005;
    const clippedTop = norm.v < 0;
    const clippedBottom = (norm.v + norm.vh) > 1.005;

    return {
      isValid: !clippedLeft && !clippedRight && !clippedTop && !clippedBottom,
      clippedLeft,
      clippedRight,
      clippedTop,
      clippedBottom,
    };
  }
}
