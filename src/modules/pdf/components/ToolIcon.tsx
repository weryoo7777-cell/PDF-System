import React from 'react';

export interface ToolIconProps {
  toolId: string;
  size?: number;
  className?: string;
}

/**
 * Custom flat-vector illustrative icons inspired by iLovePDF.
 * Each tool has its own distinct color-coded visual mark so users
 * can recognize tools at a glance without reading small labels.
 */
export const ToolIcon: React.FC<ToolIconProps> = ({ toolId, size = 48, className = '' }) => {
  const renderSvgContent = () => {
    switch (toolId) {
      /* =====================================================================
       * 1. จัดการหน้า (Pages — Coral Orange-Red family, like iLovePDF Organize)
       * ===================================================================== */
      case 'merge':
        // Two coral-orange offset rounded squares merging with inward arrows & dotted seam
        return (
          <>
            <rect x="6" y="6" width="22" height="22" rx="4.5" fill="#F06449" />
            <rect x="20" y="20" width="22" height="22" rx="4.5" fill="#F06449" />
            {/* Dotted diagonal seam */}
            <line x1="21" y1="27" x2="27" y2="21" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeDasharray="0.5 4.2" />
            {/* Top-left inward arrow ↘ */}
            <path d="M12.5 12.5L19 19M19 19V13.8M19 19H13.8" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
            {/* Bottom-right inward arrow ↖ */}
            <path d="M35.5 35.5L29 29M29 29V34.2M29 29H34.2" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
          </>
        );

      case 'organize':
        // 2x2 page tiles with top-right tile lifted/shifted + reorder feel
        return (
          <>
            <rect x="6" y="7" width="16" height="16" rx="3.5" fill="#F06449" />
            <rect x="6" y="26" width="16" height="16" rx="3.5" fill="#F06449" opacity="0.88" />
            <rect x="25" y="26" width="16" height="16" rx="3.5" fill="#F06449" />
            <rect x="26" y="5" width="16" height="16" rx="3.5" fill="#FF856D" transform="rotate(6 34 13)" />
            {/* Small page lines / numbers inside tiles */}
            <path d="M10.5 13H17.5M10.5 17H15.5" stroke="#FFFFFF" strokeWidth="2.1" strokeLinecap="round" />
            <path d="M10.5 32H17.5M10.5 36H15.5" stroke="#FFFFFF" strokeWidth="2.1" strokeLinecap="round" />
            <path d="M29.5 32H36.5M29.5 36H34.5" stroke="#FFFFFF" strokeWidth="2.1" strokeLinecap="round" />
            <path d="M31 11L34 14L37 11" stroke="#FFFFFF" strokeWidth="2.1" strokeLinecap="round" strokeLinejoin="round" />
          </>
        );

      case 'split':
      case 'burst':
        // Two coral-orange offset squares separating outward with outward arrows
        return (
          <>
            <rect x="6" y="6" width="20" height="20" rx="4.5" fill="#F06449" />
            <rect x="22" y="22" width="20" height="20" rx="4.5" fill="#F06449" />
            {/* Dashed split line */}
            <line x1="15" y1="33" x2="33" y2="15" stroke="#F06449" strokeWidth="2.2" strokeLinecap="round" strokeDasharray="3 4" opacity="0.55" />
            {/* Top-left outward arrow ↖ */}
            <path d="M19.5 19.5L12.5 12.5M12.5 12.5V17.8M12.5 12.5H17.8" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
            {/* Bottom-right outward arrow ↘ */}
            <path d="M28.5 28.5L35.5 35.5M35.5 35.5V30.2M35.5 35.5H30.2" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" />
          </>
        );

      case 'delete':
        // Coral-red page with bold white X removal badge
        return (
          <>
            <path d="M10 6H29L38 15V40C38 41.7 36.7 43 35 43H10C8.3 43 7 41.7 7 40V9C7 7.3 8.3 6 10 6Z" fill="#EF4444" />
            <path d="M29 6V12.5C29 13.9 30.1 15 31.5 15H38" fill="#FCA5A5" />
            <circle cx="22.5" cy="28" r="9.5" fill="#FFFFFF" />
            <path d="M18.8 24.3L26.2 31.7M26.2 24.3L18.8 31.7" stroke="#EF4444" strokeWidth="2.8" strokeLinecap="round" />
          </>
        );

      case 'rotate':
        // Rounded coral square with bold clockwise rotate arc arrow
        return (
          <>
            <rect x="7" y="13" width="26" height="28" rx="4.5" fill="#F06449" />
            <path d="M13 22H27M13 27.5H27M13 33H22" stroke="#FFFFFF" strokeWidth="2.2" strokeLinecap="round" opacity="0.85" />
            {/* Curved rotate arrow top-right */}
            <path d="M23 7C32 6 39.5 12 40.5 21" stroke="#F06449" strokeWidth="3.4" strokeLinecap="round" fill="none" />
            <path d="M36 17.5L40.8 22.5L44 16.5" stroke="#F06449" strokeWidth="3.2" strokeLinecap="round" strokeLinejoin="round" fill="none" />
          </>
        );

      case 'n_up':
        // Coral sheet holding 4 mini white pages (2x2 N-Up layout)
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#F06449" />
            <rect x="11" y="11" width="11" height="11" rx="2.2" fill="#FFFFFF" />
            <rect x="26" y="11" width="11" height="11" rx="2.2" fill="#FFFFFF" />
            <rect x="11" y="26" width="11" height="11" rx="2.2" fill="#FFFFFF" />
            <rect x="26" y="26" width="11" height="11" rx="2.2" fill="#FFFFFF" />
          </>
        );

      case 'resize_pages':
        // Outer coral frame + inner dashed rectangle + diagonal expand arrow
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#F06449" />
            <rect x="12" y="18" width="18" height="18" rx="2.8" fill="none" stroke="#FFFFFF" strokeWidth="2.2" strokeDasharray="3 2.5" opacity="0.9" />
            <path d="M22 26L35 13M35 13H28.5M35 13V19.5" stroke="#FFFFFF" strokeWidth="2.8" strokeLinecap="round" strokeLinejoin="round" />
          </>
        );

      case 'split_by_size':
        // Coral file split horizontally with crisp MB pill
        return (
          <>
            <rect x="8" y="5" width="32" height="15" rx="4" fill="#F06449" />
            <rect x="8" y="28" width="32" height="15" rx="4" fill="#F06449" opacity="0.88" />
            <line x1="5" y1="24" x2="43" y2="24" stroke="#E11D48" strokeWidth="2.4" strokeLinecap="round" strokeDasharray="3.5 3.5" />
            <text x="24" y="16" textAnchor="middle" fill="#FFFFFF" fontSize="10" fontWeight="800" fontFamily="system-ui, sans-serif">MB</text>
            <path d="M15 35.5H33" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" />
          </>
        );

      case 'crop_margins':
        // Bold crop corners framing a clean page
        return (
          <>
            <rect x="13" y="13" width="22" height="22" rx="3" fill="#FDE6E1" />
            <path d="M14 6V34H42" stroke="#F06449" strokeWidth="3.6" strokeLinecap="round" strokeLinejoin="round" fill="none" />
            <path d="M6 14H34V42" stroke="#F06449" strokeWidth="3.6" strokeLinecap="round" strokeLinejoin="round" fill="none" />
            <rect x="18" y="18" width="12" height="12" rx="1.5" fill="#F06449" />
          </>
        );

      case 'remove_blank':
        // Solid document in front, dashed blank page behind with slash/cross
        return (
          <>
            <rect x="7" y="11" width="22" height="29" rx="4" fill="#F06449" />
            <path d="M12 19H24M12 24.5H24M12 30H20" stroke="#FFFFFF" strokeWidth="2.2" strokeLinecap="round" />
            <rect x="22" y="7" width="19" height="25" rx="3.5" fill="#FFFFFF" stroke="#F06449" strokeWidth="2.2" strokeDasharray="3.5 2.5" />
            <path d="M27.5 15.5L35.5 23.5M35.5 15.5L27.5 23.5" stroke="#EF4444" strokeWidth="2.6" strokeLinecap="round" />
          </>
        );

      /* =====================================================================
       * 2. แปลงไฟล์ (Convert — Color-coded by file format like iLovePDF!)
       * ===================================================================== */
      case 'img_to_pdf':
        // Gold image card + Coral PDF badge (JPG -> PDF)
        return (
          <>
            <rect x="5" y="7" width="28" height="26" rx="4.5" fill="#EAB308" />
            <circle cx="13.5" cy="15" r="3" fill="#FFFFFF" />
            <path d="M9 28L16.5 20.5L22 25.5L25.5 22L30 28H9Z" fill="#FFFFFF" />
            <rect x="21" y="25" width="22" height="16" rx="3.5" fill="#E54D42" stroke="#FFFFFF" strokeWidth="2" />
            <text x="32" y="36.5" textAnchor="middle" fill="#FFFFFF" fontSize="8.5" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'pdf_to_img':
        // Coral PDF badge top-left + Gold image card (PDF -> JPG)
        return (
          <>
            <rect x="15" y="15" width="28" height="26" rx="4.5" fill="#EAB308" />
            <circle cx="23.5" cy="23" r="3" fill="#FFFFFF" />
            <path d="M19 36L26.5 28.5L32 33.5L35.5 30L40 36H19Z" fill="#FFFFFF" />
            <rect x="5" y="7" width="22" height="16" rx="3.5" fill="#E54D42" stroke="#FFFFFF" strokeWidth="2" />
            <text x="16" y="18.5" textAnchor="middle" fill="#FFFFFF" fontSize="8.5" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'long_image':
        // Tall vertical stitched amber-gold strip
        return (
          <>
            <rect x="11" y="4" width="26" height="40" rx="5" fill="#F59E0B" />
            <rect x="15" y="8" width="18" height="10" rx="2" fill="#FFFFFF" opacity="0.92" />
            <rect x="15" y="21" width="18" height="10" rx="2" fill="#FFFFFF" opacity="0.92" />
            <path d="M24 34V40.5M20.5 37.5L24 41L27.5 37.5" stroke="#FFFFFF" strokeWidth="2.3" strokeLinecap="round" strokeLinejoin="round" />
            <path d="M17.5 16L21.5 12L25 15L27.5 13L30.5 16H17.5Z" fill="#F59E0B" />
            <path d="M17.5 29L22 24.5L26 28L30.5 29H17.5Z" fill="#F59E0B" />
          </>
        );

      case 'extract_text':
        // Teal document with crisp TXT badge and text lines
        return (
          <>
            <rect x="8" y="6" width="32" height="36" rx="5" fill="#0D9488" />
            <path d="M14 14H34M14 20H30" stroke="#FFFFFF" strokeWidth="2.6" strokeLinecap="round" />
            <rect x="13" y="26" width="22" height="11" rx="2.5" fill="#FFFFFF" />
            <text x="24" y="34.5" textAnchor="middle" fill="#0D9488" fontSize="8.5" fontWeight="800" fontFamily="system-ui, sans-serif">TXT</text>
          </>
        );

      case 'ocr_pdf':
        // Emerald-teal scanner frame with OCR text & scan line
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#10B981" />
            {/* Viewfinder corners */}
            <path d="M12 16V12H16M32 12H36V16M36 32V36H32M16 36H12V32" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" strokeLinejoin="round" fill="none" />
            <text x="24" y="27.5" textAnchor="middle" fill="#FFFFFF" fontSize="10.5" fontWeight="900" fontFamily="system-ui, sans-serif">OCR</text>
          </>
        );

      case 'compress':
        // iLovePDF iconic Emerald-Green Compress square with 4 inward arrows
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#2EB872" />
            {/* Top-left inward arrow */}
            <path d="M12.5 12.5L20 20M20 20V14.5M20 20H14.5" stroke="#FFFFFF" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
            {/* Top-right inward arrow */}
            <path d="M35.5 12.5L28 20M28 20V14.5M28 20H33.5" stroke="#FFFFFF" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
            {/* Bottom-left inward arrow */}
            <path d="M12.5 35.5L20 28M20 28V33.5M20 28H14.5" stroke="#FFFFFF" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
            {/* Bottom-right inward arrow */}
            <path d="M35.5 35.5L28 28M28 28V33.5M28 28H33.5" stroke="#FFFFFF" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round" />
          </>
        );

      case 'grayscale':
        // Half-slate / half-silver B&W contrast square
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#475569" />
            <path d="M24 6H36C39.3 6 42 8.7 42 12V36C42 39.3 39.3 42 36 42H24V6Z" fill="#94A3B8" />
            <circle cx="24" cy="24" r="10" fill="none" stroke="#FFFFFF" strokeWidth="2.6" />
            <path d="M24 14A10 10 0 0 0 24 34Z" fill="#FFFFFF" />
          </>
        );

      case 'compress_images':
        // Gold photo square with green compress corner badge
        return (
          <>
            <rect x="6" y="6" width="32" height="30" rx="5" fill="#F59E0B" />
            <circle cx="15" cy="15" r="3" fill="#FFFFFF" />
            <path d="M10 30L18 22L24 27L28 23.5L34 30H10Z" fill="#FFFFFF" />
            <circle cx="35" cy="34" r="9.5" fill="#2EB872" stroke="#FFFFFF" strokeWidth="2" />
            <path d="M31.5 30.5L34.5 33.5M38.5 37.5L35.5 34.5M34.5 33.5V30.8M34.5 33.5H31.8M35.5 34.5V37.2M35.5 34.5H38.2" stroke="#FFFFFF" strokeWidth="1.9" strokeLinecap="round" strokeLinejoin="round" />
          </>
        );

      case 'compare_pdf':
        // Two overlapping blue/indigo pages side by side with diff mark
        return (
          <>
            <rect x="6" y="8" width="22" height="30" rx="4" fill="#3B82F6" />
            <path d="M11 16H23M11 22H20M11 28H23" stroke="#FFFFFF" strokeWidth="2.2" strokeLinecap="round" />
            <rect x="20" y="10" width="22" height="30" rx="4" fill="#6366F1" stroke="#FFFFFF" strokeWidth="2" />
            <path d="M25 18H37M25 24H37" stroke="#FFFFFF" strokeWidth="2.2" strokeLinecap="round" />
            <rect x="25" y="29" width="12" height="4" rx="1.5" fill="#FDE047" />
          </>
        );

      case 'scan_enhance':
        // Sky-teal camera/document frame with sparkle enhancement
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#0EA5E9" />
            <rect x="13" y="11" width="22" height="26" rx="3" fill="#FFFFFF" />
            <path d="M17 18H31M17 23H28M17 28H25" stroke="#0EA5E9" strokeWidth="2.2" strokeLinecap="round" />
            {/* Enhance sparkle */}
            <path d="M34 9L35.3 12.7L39 14L35.3 15.3L34 19L32.7 15.3L29 14L32.7 12.7L34 9Z" fill="#FDE047" />
          </>
        );

      case 'pdf_to_word':
        // Iconic Microsoft Word Blue "W" tile with small coral PDF corner badge
        return (
          <>
            <rect x="10" y="10" width="32" height="32" rx="5.5" fill="#2B7DE9" />
            <text x="26" y="33" textAnchor="middle" fill="#FFFFFF" fontSize="20" fontWeight="900" fontFamily="system-ui, sans-serif">W</text>
            <rect x="4" y="5" width="20" height="14" rx="3" fill="#E54D42" stroke="#FFFFFF" strokeWidth="1.8" />
            <text x="14" y="15" textAnchor="middle" fill="#FFFFFF" fontSize="7.5" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'pdf_to_excel':
        // Crisp Excel Emerald table grid tile with coral PDF corner badge & X mark
        return (
          <>
            <rect x="10" y="10" width="32" height="32" rx="5.5" fill="#1D8A56" />
            <rect x="14" y="15" width="24" height="5" rx="1.2" fill="#FFFFFF" opacity="0.92" />
            <rect x="14" y="22.5" width="11" height="4.5" rx="1" fill="#FFFFFF" opacity="0.55" />
            <rect x="27" y="22.5" width="11" height="4.5" rx="1" fill="#FFFFFF" opacity="0.85" />
            <rect x="14" y="29.5" width="11" height="4.5" rx="1" fill="#FFFFFF" opacity="0.55" />
            <rect x="27" y="29.5" width="11" height="4.5" rx="1" fill="#FFFFFF" opacity="0.85" />
            <rect x="4" y="5" width="20" height="14" rx="3" fill="#E54D42" stroke="#FFFFFF" strokeWidth="1.8" />
            <text x="14" y="15" textAnchor="middle" fill="#FFFFFF" fontSize="7.5" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'bank_statement':
        // Iconic Excel Green "X" tile with small coral PDF corner badge
        return (
          <>
            <rect x="10" y="10" width="32" height="32" rx="5.5" fill="#21A366" />
            <path d="M27 16H37M27 22H37M27 28H37M27 34H37" stroke="#FFFFFF" strokeWidth="1.8" strokeLinecap="round" opacity="0.35" />
            <text x="24" y="33" textAnchor="middle" fill="#FFFFFF" fontSize="20" fontWeight="900" fontFamily="system-ui, sans-serif">X</text>
            <rect x="4" y="5" width="20" height="14" rx="3" fill="#E54D42" stroke="#FFFFFF" strokeWidth="1.8" />
            <text x="14" y="15" textAnchor="middle" fill="#FFFFFF" fontSize="7.5" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'word_to_pdf':
        // Word Blue "W" top-left -> Coral PDF main badge
        return (
          <>
            <rect x="6" y="6" width="26" height="26" rx="5" fill="#2B7DE9" />
            <text x="19" y="25" textAnchor="middle" fill="#FFFFFF" fontSize="16" fontWeight="900" fontFamily="system-ui, sans-serif">W</text>
            <rect x="20" y="24" width="23" height="17" rx="3.5" fill="#E54D42" stroke="#FFFFFF" strokeWidth="2" />
            <text x="31.5" y="36" textAnchor="middle" fill="#FFFFFF" fontSize="8.8" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'excel_to_pdf':
        // Excel Green "X" top-left -> Coral PDF main badge
        return (
          <>
            <rect x="6" y="6" width="26" height="26" rx="5" fill="#21A366" />
            <text x="19" y="25" textAnchor="middle" fill="#FFFFFF" fontSize="16" fontWeight="900" fontFamily="system-ui, sans-serif">X</text>
            <rect x="20" y="24" width="23" height="17" rx="3.5" fill="#E54D42" stroke="#FFFFFF" strokeWidth="2" />
            <text x="31.5" y="36" textAnchor="middle" fill="#FFFFFF" fontSize="8.8" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'ppt_to_pdf':
        // PowerPoint Orange "P" top-left -> Coral PDF main badge
        return (
          <>
            <rect x="6" y="6" width="26" height="26" rx="5" fill="#E86A33" />
            <text x="19" y="25" textAnchor="middle" fill="#FFFFFF" fontSize="16" fontWeight="900" fontFamily="system-ui, sans-serif">P</text>
            <rect x="20" y="24" width="23" height="17" rx="3.5" fill="#E54D42" stroke="#FFFFFF" strokeWidth="2" />
            <text x="31.5" y="36" textAnchor="middle" fill="#FFFFFF" fontSize="8.8" fontWeight="800" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );

      case 'translate_pdf':
        // Indigo-violet overlapping language tiles ("ก" and "A")
        return (
          <>
            <rect x="6" y="6" width="23" height="23" rx="5" fill="#6366F1" />
            <text x="17.5" y="23" textAnchor="middle" fill="#FFFFFF" fontSize="15" fontWeight="800" fontFamily="Sarabun, system-ui, sans-serif">ก</text>
            <rect x="19" y="19" width="23" height="23" rx="5" fill="#8B5CF6" stroke="#FFFFFF" strokeWidth="2" />
            <text x="30.5" y="36" textAnchor="middle" fill="#FFFFFF" fontSize="14.5" fontWeight="900" fontFamily="system-ui, sans-serif">A</text>
          </>
        );

      /* =====================================================================
       * 3. แก้ไขและเซ็นชื่อ (Edit & Sign — Violet / Purple / Magenta family)
       * ===================================================================== */
      case 'watermark':
        // Purple square with bold diagonal watermark ribbon
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#9333EA" />
            <path d="M12 31L31 12" stroke="#FFFFFF" strokeWidth="9" strokeLinecap="round" opacity="0.28" />
            <path d="M14 29L29 14" stroke="#FFFFFF" strokeWidth="3" strokeLinecap="round" />
            <circle cx="15" cy="15" r="2.2" fill="#FFFFFF" opacity="0.85" />
            <circle cx="33" cy="33" r="2.2" fill="#FFFFFF" opacity="0.85" />
          </>
        );

      case 'page_numbers':
        // Purple page with crisp white "123" badge
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#A855F7" />
            <path d="M13 15H35M13 21H28" stroke="#FFFFFF" strokeWidth="2.4" strokeLinecap="round" opacity="0.65" />
            <rect x="14" y="26" width="22" height="11" rx="3" fill="#FFFFFF" />
            <text x="25" y="34.5" textAnchor="middle" fill="#9333EA" fontSize="9.5" fontWeight="900" fontFamily="system-ui, sans-serif">123</text>
          </>
        );

      case 'header_footer':
        // Purple page with solid bright top header bar and bottom footer bar
        return (
          <>
            <rect x="7" y="6" width="34" height="36" rx="5.5" fill="#8B5CF6" />
            <rect x="12" y="10.5" width="24" height="5" rx="2" fill="#FFFFFF" />
            <path d="M14 22H34M14 27H28" stroke="#FFFFFF" strokeWidth="2.2" strokeLinecap="round" opacity="0.5" />
            <rect x="12" y="32.5" width="24" height="5" rx="2" fill="#FFFFFF" />
          </>
        );

      case 'edit_pdf_text':
        // Purple-magenta square with bold "T" and pencil accent
        return (
          <>
            <rect x="6" y="6" width="34" height="34" rx="6" fill="#9333EA" />
            <path d="M14 15H30M22 15V31M18 31H26" stroke="#FFFFFF" strokeWidth="3.2" strokeLinecap="round" strokeLinejoin="round" />
            <circle cx="36" cy="36" r="8.5" fill="#EC4899" stroke="#FFFFFF" strokeWidth="2" />
            <path d="M33 39L34 35.5L38 31.5L40.5 34L36.5 38L33 39Z" fill="#FFFFFF" />
          </>
        );

      case 'remove_watermark':
        // Purple square with clean pink/white eraser wiping diagonal mark
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#A855F7" />
            <line x1="12" y1="32" x2="32" y2="12" stroke="#FFFFFF" strokeWidth="4" strokeLinecap="round" opacity="0.3" />
            {/* Eraser block */}
            <g transform="rotate(-38 25 25)">
              <rect x="15" y="18" width="20" height="12" rx="3" fill="#FFFFFF" />
              <rect x="15" y="18" width="8" height="12" rx="2.5" fill="#F472B6" />
            </g>
          </>
        );

      case 'e_sign':
        // Deep violet-indigo card with white handwritten signature stroke + pen
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#6D28D9" />
            <path d="M12 31C14.5 23 18 20 19.5 25.5C21 30.5 24 22 26.5 26C28 28.5 31 27.5 36 27.5" stroke="#FFFFFF" strokeWidth="2.8" strokeLinecap="round" strokeLinejoin="round" fill="none" />
            <path d="M12 35.5H36" stroke="#FFFFFF" strokeWidth="2" strokeLinecap="round" opacity="0.55" />
            <path d="M29 12L35 18L26.5 26.5L22 28L23.5 23.5L29 12Z" fill="#FFFFFF" opacity="0.92" />
          </>
        );

      case 'stamp_image':
        // Magenta-violet classic rubber stamp silhouette
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#C026D3" />
            <circle cx="24" cy="15.5" r="4.5" fill="#FFFFFF" />
            <path d="M21.5 19H26.5L27.5 26H20.5L21.5 19Z" fill="#FFFFFF" />
            <rect x="12" y="26" width="24" height="5.5" rx="2.5" fill="#FFFFFF" />
            <rect x="13" y="34" width="22" height="3" rx="1.5" fill="#FFFFFF" opacity="0.75" />
          </>
        );

      case 'retouch_watermarks':
        // Violet-pink magic retouch brush + sparkles
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#9333EA" />
            <path d="M13 35L29 19" stroke="#FFFFFF" strokeWidth="4" strokeLinecap="round" />
            <path d="M27 17L31 21" stroke="#F472B6" strokeWidth="4.5" strokeLinecap="round" />
            <path d="M33 10L34.2 13.3L37.5 14.5L34.2 15.7L33 19L31.8 15.7L28.5 14.5L31.8 13.3L33 10Z" fill="#FDE047" />
            <circle cx="17" cy="17" r="2" fill="#FDE047" />
          </>
        );

      /* =====================================================================
       * 4. ความปลอดภัย (Security — Trusty Blue / Indigo family)
       * ===================================================================== */
      case 'unlock':
        // Bright royal-blue open padlock
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#2563EB" />
            <path d="M19 22V16.5C19 13.5 21.3 11.2 24.3 11.2C26.7 11.2 28.7 12.6 29.3 14.8" stroke="#FFFFFF" strokeWidth="3" strokeLinecap="round" fill="none" />
            <rect x="14" y="21.5" width="20" height="15" rx="3.5" fill="#FFFFFF" />
            <circle cx="24" cy="28" r="2.2" fill="#2563EB" />
            <path d="M24 29.5V33" stroke="#2563EB" strokeWidth="2.2" strokeLinecap="round" />
          </>
        );

      case 'remove_metadata':
        // Indigo privacy shield with checkmark
        return (
          <>
            <path d="M24 5L39 11V23C39 32.5 32.5 40 24 43C15.5 40 9 32.5 9 23V11L24 5Z" fill="#4F46E5" />
            <path d="M17.5 24.5L22 29L31.5 19.5" stroke="#FFFFFF" strokeWidth="3.4" strokeLinecap="round" strokeLinejoin="round" fill="none" />
          </>
        );

      case 'protect':
        // Deep indigo closed padlock
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#3B5BF6" />
            <path d="M18.5 22V17C18.5 13.9 21 11.5 24 11.5C27 11.5 29.5 13.9 29.5 17V22" stroke="#FFFFFF" strokeWidth="3" strokeLinecap="round" fill="none" />
            <rect x="14" y="21.5" width="20" height="15" rx="3.5" fill="#FFFFFF" />
            <circle cx="24" cy="28" r="2.2" fill="#3B5BF6" />
            <path d="M24 29.5V33" stroke="#3B5BF6" strokeWidth="2.2" strokeLinecap="round" />
          </>
        );

      case 'repair':
        // Emerald-teal square with crisp white wrench
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#16A34A" />
            <path
              d="M32.5 19.2C30.4 21.3 27.3 21.8 24.8 20.5L16.5 28.8C15.4 29.9 13.6 29.9 12.5 28.8C11.4 27.7 11.4 25.9 12.5 24.8L20.8 16.5C19.5 14 20 10.9 22.1 8.8C24.1 6.8 27 6.3 29.5 7.4L25.8 11.1L29.2 14.5L32.9 10.8C34 13.3 33.5 16.2 31.5 18.2Z"
              fill="#FFFFFF"
              transform="translate(2 5)"
            />
          </>
        );

      /* =====================================================================
       * 5. เอกสารและธุรกิจ (Business — Ocean Blue & Warm Amber/Orange)
       * ===================================================================== */
      case 'quotation_maker':
        // Ocean blue quotation sheet with bold Thai Baht ฿ symbol
        return (
          <>
            <rect x="7" y="5" width="34" height="38" rx="5.5" fill="#0284C7" />
            <path d="M13 13H26" stroke="#FFFFFF" strokeWidth="2.5" strokeLinecap="round" opacity="0.7" />
            <circle cx="24" cy="26.5" r="10.5" fill="#FFFFFF" />
            <text x="24" y="31.5" textAnchor="middle" fill="#0284C7" fontSize="15.5" fontWeight="900" fontFamily="Sarabun, system-ui, sans-serif">฿</text>
          </>
        );

      case 'doc_templates':
        // Stacked warm-amber document templates
        return (
          <>
            <rect x="13" y="5" width="27" height="33" rx="4.5" fill="#FBBF24" />
            <rect x="8" y="10" width="27" height="33" rx="4.5" fill="#F59E0B" stroke="#FFFFFF" strokeWidth="2" />
            <rect x="13" y="16" width="17" height="5" rx="1.5" fill="#FFFFFF" />
            <path d="M13 26.5H30M13 31.5H26M13 36.5H22" stroke="#FFFFFF" strokeWidth="2.2" strokeLinecap="round" />
          </>
        );

      case 'qr_generator':
        // Warm amber-orange crisp QR Code mark
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#D97706" />
            {/* 3 corner finder squares */}
            <rect x="11" y="11" width="10" height="10" rx="2" fill="none" stroke="#FFFFFF" strokeWidth="2.6" />
            <rect x="14.5" y="14.5" width="3" height="3" fill="#FFFFFF" />
            <rect x="27" y="11" width="10" height="10" rx="2" fill="none" stroke="#FFFFFF" strokeWidth="2.6" />
            <rect x="30.5" y="14.5" width="3" height="3" fill="#FFFFFF" />
            <rect x="11" y="27" width="10" height="10" rx="2" fill="none" stroke="#FFFFFF" strokeWidth="2.6" />
            <rect x="14.5" y="30.5" width="3" height="3" fill="#FFFFFF" />
            {/* Bottom-right QR pixels */}
            <rect x="27" y="27" width="4" height="4" rx="0.8" fill="#FFFFFF" />
            <rect x="33" y="27" width="4" height="4" rx="0.8" fill="#FFFFFF" />
            <rect x="33" y="33" width="4" height="4" rx="0.8" fill="#FFFFFF" />
            <rect x="27" y="33" width="3" height="4" rx="0.8" fill="#FFFFFF" />
          </>
        );

      case 'barcode_generator':
        // Warm orange rounded square with bold vertical barcode bars
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#EA580C" />
            <rect x="11.5" y="13" width="3.5" height="22" rx="1" fill="#FFFFFF" />
            <rect x="17" y="13" width="2" height="22" rx="0.8" fill="#FFFFFF" />
            <rect x="21" y="13" width="4.5" height="22" rx="1" fill="#FFFFFF" />
            <rect x="27.5" y="13" width="2" height="22" rx="0.8" fill="#FFFFFF" />
            <rect x="31.5" y="13" width="5" height="22" rx="1" fill="#FFFFFF" />
          </>
        );

      case 'excel_clean':
        // Emerald green Excel sheet with sparkle clean & unhide eye accent
        return (
          <>
            <rect x="6" y="7" width="32" height="34" rx="5.5" fill="#10B981" />
            {/* Grid cells */}
            <rect x="11" y="13" width="22" height="5" rx="1.2" fill="#FFFFFF" fillOpacity="0.95" />
            <rect x="11" y="21" width="9.5" height="5" rx="1.2" fill="#FFFFFF" fillOpacity="0.85" />
            <rect x="23.5" y="21" width="9.5" height="5" rx="1.2" fill="#FFFFFF" fillOpacity="0.85" />
            <rect x="11" y="29" width="9.5" height="5" rx="1.2" fill="#FFFFFF" fillOpacity="0.85" />
            <rect x="23.5" y="29" width="9.5" height="5" rx="1.2" fill="#FFFFFF" fillOpacity="0.85" />
            {/* Clean sparkle badge bottom-right */}
            <circle cx="36" cy="35" r="8.5" fill="#047857" stroke="#FFFFFF" strokeWidth="2" />
            <path d="M36 30.2L37.2 33.8L40.8 35L37.2 36.2L36 39.8L34.8 36.2L31.2 35L34.8 33.8Z" fill="#FFFFFF" />
          </>
        );

      default:
        return (
          <>
            <rect x="6" y="6" width="36" height="36" rx="6" fill="#E54D42" />
            <text x="24" y="29" textAnchor="middle" fill="#FFFFFF" fontSize="12" fontWeight="900" fontFamily="system-ui, sans-serif">PDF</text>
          </>
        );
    }
  };

  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 48 48"
      fill="none"
      xmlns="http://www.w3.org/2000/svg"
      className={`shrink-0 select-none ${className}`}
      aria-hidden="true"
    >
      {renderSvgContent()}
    </svg>
  );
};

export default ToolIcon;
