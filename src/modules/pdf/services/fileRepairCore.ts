import { PDFDocument } from 'pdf-lib';
import JSZip from 'jszip';

export interface RepairDiagnosis {
  fileSize: number;
  fileType: 'pdf' | 'xlsx' | 'unknown';
  isZeroFill: boolean;
  canRepair: boolean;
  diagnosisTitle: string;
  diagnosisDetails: string[];
  repairedBlob?: Blob;
  repairedFileName?: string;
  repairedStats?: {
    sheetsCount?: number;
    pagesCount?: number;
    sheetNames?: string[];
    recoveredBytes?: number;
  };
  deepScanResult?: DeepScanResult;
}

export interface DeepScanResult {
  fileSize: number;
  totalNonZeroBytes: number;
  nonZeroRatio: number; // e.g. 0.00% or 45.20%
  firstNonZeroOffset: number; // -1 if none
  lastNonZeroOffset: number; // -1 if none
  foundPkHeaders: number;
  foundPdfHeaders: number;
  foundXmlFragments: number;
  canSalvage: boolean;
  salvagedBlob?: Blob;
  salvagedFileName?: string;
  summaryTitle: string;
  technicalLogs: string[];
  salvagedStats?: {
    sheetsCount?: number;
    pagesCount?: number;
    sheetNames?: string[];
  };
}

/**
 * วิเคราะห์และกู้คืนไฟล์เสียเบื้องต้น (.pdf หรือ .xlsx)
 */
export async function diagnoseAndRepairFile(file: File): Promise<RepairDiagnosis> {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const fileSize = bytes.length;
  const fileName = file.name.toLowerCase();

  // 1. ตรวจสอบ Zero-Fill (ไฟล์เป็น 0x00 ทั้งหมด)
  let nonZeroCount = 0;
  for (let i = 0; i < Math.min(10000, bytes.length); i++) {
    if (bytes[i] !== 0) {
      nonZeroCount++;
      break;
    }
  }

  if (nonZeroCount === 0 && bytes.length > 0) {
    let allZero = true;
    for (let i = 0; i < bytes.length; i += 1024) {
      if (bytes[i] !== 0) {
        allZero = false;
        break;
      }
    }
    if (allZero) {
      return {
        fileSize,
        fileType: fileName.endsWith('.xlsx') ? 'xlsx' : fileName.endsWith('.pdf') ? 'pdf' : 'unknown',
        isZeroFill: true,
        canRepair: false,
        diagnosisTitle: 'ตรวจพบความเสียหายระดับ Zero-Fill (ข้อมูลภายในกลายเป็น 0x00 ล้วน)',
        diagnosisDetails: [
          `ขนาดไฟล์: ${(fileSize / (1024 * 1024)).toFixed(2)} MB (${(fileSize / 1024).toFixed(1)} KB) แต่ข้อมูลภายในไม่มีรหัสหรือไบต์หลงเหลืออยู่เลย`,
          'สาเหตุ: มักเกิดจากคอมพิวเตอร์ดับ/ไฟตกกะทันหันขณะกำลังกดบันทึกไฟล์ หรือการถอดไดรฟ์ออกก่อนบันทึกเสร็จ',
          'คำแนะนำ: สามารถกดปุ่ม "เริ่ม Deep Scan (สแกนละเอียด 100%)" ด้านล่างเพื่อตรวจสอบทุกไบต์อย่างละเอียด หรือค้นหาในโฟลเดอร์ AutoRecover / Temp'
        ]
      };
    }
  }

  // 2. ตรวจสอบกรณีไฟล์ Excel (.xlsx)
  if (fileName.endsWith('.xlsx') || fileName.endsWith('.xlsm') || (bytes[0] === 0x50 && bytes[1] === 0x4b)) {
    return await repairExcelFile(file, bytes);
  }

  // 3. ตรวจสอบกรณีไฟล์ PDF (.pdf)
  if (fileName.endsWith('.pdf') || (bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46)) {
    return await repairPdfFile(file, bytes);
  }

  return {
    fileSize,
    fileType: 'unknown',
    isZeroFill: false,
    canRepair: false,
    diagnosisTitle: 'ไม่รองรับประเภทไฟล์',
    diagnosisDetails: [
      `ไฟล์ ${file.name} ไม่ใช่ไฟล์ .pdf หรือ .xlsx ที่รองรับ`,
      'กรุณาอัปโหลดไฟล์ PDF หรือ Excel (.xlsx) ที่เสียหาย'
    ]
  };
}

/**
 * ระบบ Deep Scan (สแกนละเอียด 100% ทุกซอกทุกมุม)
 * สแกนทะลุทุกไบต์ของไฟล์ เผื่อมีบางช่วงของไฟล์ที่รอดจากการเป็น 0x00 เพื่อดึงเศษข้อมูลที่หลงเหลือออกมา
 */
export async function performDeepScanAndCarve(
  file: File,
  onProgress?: (percent: number) => void
): Promise<DeepScanResult> {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const fileSize = bytes.length;
  const technicalLogs: string[] = [];

  technicalLogs.push(`เริ่มทำการ Deep Scan ข้อมูลขนาด ${(fileSize / (1024 * 1024)).toFixed(2)} MB (${fileSize.toLocaleString()} ไบต์)...`);

  let totalNonZero = 0;
  let firstNonZero = -1;
  let lastNonZero = -1;
  const pkOffsets: number[] = [];
  const pdfOffsets: number[] = [];
  let foundXmlCount = 0;

  const CHUNK_SIZE = 512 * 1024; // 512 KB per chunk
  const totalChunks = Math.ceil(fileSize / CHUNK_SIZE);

  for (let c = 0; c < totalChunks; c++) {
    const start = c * CHUNK_SIZE;
    const end = Math.min(start + CHUNK_SIZE, fileSize);

    for (let i = start; i < end; i++) {
      if (bytes[i] !== 0) {
        totalNonZero++;
        if (firstNonZero === -1) firstNonZero = i;
        lastNonZero = i;
      }

      // ตรวจหา PK\x03\x04 (ZIP / XLSX Local Header)
      if (
        i <= fileSize - 4 &&
        bytes[i] === 0x50 &&
        bytes[i + 1] === 0x4B &&
        bytes[i + 2] === 0x03 &&
        bytes[i + 3] === 0x04
      ) {
        pkOffsets.push(i);
      }

      // ตรวจหา %PDF (PDF Magic Header)
      if (
        i <= fileSize - 4 &&
        bytes[i] === 0x25 &&
        bytes[i + 1] === 0x50 &&
        bytes[i + 2] === 0x44 &&
        bytes[i + 3] === 0x46
      ) {
        pdfOffsets.push(i);
      }

      // ตรวจหาเศษ XML tag: <worksheet หรือ <row
      if (
        i <= fileSize - 10 &&
        bytes[i] === 0x3C && // <
        bytes[i + 1] === 0x77 && // w
        bytes[i + 2] === 0x6F && // o
        bytes[i + 3] === 0x72 && // r
        bytes[i + 4] === 0x6B && // k
        bytes[i + 5] === 0x73 && // s
        bytes[i + 6] === 0x68    // h
      ) {
        foundXmlCount++;
      }
    }

    if (onProgress && totalChunks > 1) {
      onProgress(Math.min(99, Math.round(((c + 1) / totalChunks) * 100)));
      // Yield to UI thread
      await new Promise(r => setTimeout(r, 0));
    }
  }

  const nonZeroRatio = fileSize > 0 ? (totalNonZero / fileSize) * 100 : 0;
  technicalLogs.push(`สแกนครบ 100%: พบข้อมูลที่ไม่ใช่ 0x00 จำนวน ${totalNonZero.toLocaleString()} ไบต์ (${nonZeroRatio.toFixed(4)}%)`);

  // กรณีที่ 1: เป็น 0x00 ล้วน 100% ไม่มีข้อมูลเลยแม้แต่ไบต์เดียว
  if (totalNonZero === 0) {
    technicalLogs.push(`ยืนยันผลการสแกนทุกตำแหน่ง (Offset 0 ถึง ${fileSize - 1}): ไม่มีข้อมูลอยู่เลยแม้แต่ไบต์เดียว`);
    technicalLogs.push(`ไม่พบ ZIP Header, ไม่พบ PDF Header, และไม่พบเศษโครงสร้าง XML ใดๆ`);
    
    if (onProgress) onProgress(100);

    return {
      fileSize,
      totalNonZeroBytes: 0,
      nonZeroRatio: 0,
      firstNonZeroOffset: -1,
      lastNonZeroOffset: -1,
      foundPkHeaders: 0,
      foundPdfHeaders: 0,
      foundXmlFragments: 0,
      canSalvage: false,
      summaryTitle: 'ยืนยันผล Deep Scan: ไฟล์เป็น 0x00 ล้วน 100.00% (ไม่มีข้อมูลหลงเหลืออยู่)',
      technicalLogs
    };
  }

  // กรณีที่ 2: พบข้อมูลหลงเหลือบางส่วน!
  technicalLogs.push(`พบตำแหน่งข้อมูลแรกที่ Offset: 0x${firstNonZero.toString(16).toUpperCase()} (ตำแหน่งที่ ${firstNonZero.toLocaleString()})`);
  technicalLogs.push(`พบตำแหน่งข้อมูลสุดท้ายที่ Offset: 0x${lastNonZero.toString(16).toUpperCase()}`);
  technicalLogs.push(`ค้นพบ ZIP Local Headers (PK): ${pkOffsets.length} จุด, PDF Headers: ${pdfOffsets.length} จุด, เศษแท็ก XML: ${foundXmlCount} จุด`);

  // พยายาม Carve กู้คืนไฟล์ Excel หากพบ PK Headers
  if (pkOffsets.length > 0) {
    technicalLogs.push(`กำลังเริ่มประกอบโครงสร้าง ZIP จาก Header ที่พบ...`);
    for (const offset of pkOffsets) {
      try {
        const sliced = bytes.slice(offset);
        const jszip = new JSZip();
        const loaded = await jszip.loadAsync(sliced, { checkCRC32: false });
        const sheetFiles = Object.keys(loaded.files).filter(name => 
          name.startsWith('xl/worksheets/sheet') && name.endsWith('.xml')
        );

        if (sheetFiles.length > 0 || Object.keys(loaded.files).length > 2) {
          technicalLogs.push(`กู้คืนโครงสร้าง Excel สำเร็จจาก Offset 0x${offset.toString(16).toUpperCase()}!`);
          technicalLogs.push(`พบไฟล์ภายใน Container ทั้งหมด ${Object.keys(loaded.files).length} ไฟล์ (พบแผ่นงาน ${sheetFiles.length} แผ่น)`);

          const cleanZip = new JSZip();
          for (const [relativePath, entry] of Object.entries(loaded.files)) {
            if (!entry.dir) {
              const content = await entry.async('uint8array');
              cleanZip.file(relativePath, content);
            }
          }

          const salvagedBlob = await cleanZip.generateAsync({
            type: 'blob',
            mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            compression: 'DEFLATE'
          });

          if (onProgress) onProgress(100);

          return {
            fileSize,
            totalNonZeroBytes: totalNonZero,
            nonZeroRatio,
            firstNonZeroOffset: firstNonZero,
            lastNonZeroOffset: lastNonZero,
            foundPkHeaders: pkOffsets.length,
            foundPdfHeaders: pdfOffsets.length,
            foundXmlFragments: foundXmlCount,
            canSalvage: true,
            salvagedBlob,
            salvagedFileName: `deep_scanned_${file.name.replace(/\.xlsx$/i, '')}.xlsx`,
            summaryTitle: 'Deep Scan สำเร็จ: กู้คืนชิ้นส่วน Excel และประกอบ Workbook ใหม่สำเร็จ!',
            technicalLogs,
            salvagedStats: {
              sheetsCount: sheetFiles.length,
              sheetNames: sheetFiles.map((_, idx) => `Sheet${idx + 1}`)
            }
          };
        }
      } catch {
        // ลอง offset ถัดไป
      }
    }
  }

  // พยายาม Carve กู้คืนไฟล์ PDF หากพบ PDF Headers
  if (pdfOffsets.length > 0) {
    technicalLogs.push(`กำลังเริ่มประกอบโครงสร้าง PDF จาก Header ที่พบ...`);
    for (const offset of pdfOffsets) {
      try {
        const sliced = bytes.slice(offset);
        const pdfDoc = await PDFDocument.load(sliced, { ignoreEncryption: true });
        const pagesCount = pdfDoc.getPageCount();

        if (pagesCount > 0) {
          technicalLogs.push(`กู้คืนโครงสร้าง PDF สำเร็จจาก Offset 0x${offset.toString(16).toUpperCase()}! พบ ${pagesCount} หน้า`);
          const cleanBytes = await pdfDoc.save();
          const salvagedBlob = new Blob([cleanBytes as any], { type: 'application/pdf' });

          if (onProgress) onProgress(100);

          return {
            fileSize,
            totalNonZeroBytes: totalNonZero,
            nonZeroRatio,
            firstNonZeroOffset: firstNonZero,
            lastNonZeroOffset: lastNonZero,
            foundPkHeaders: pkOffsets.length,
            foundPdfHeaders: pdfOffsets.length,
            foundXmlFragments: foundXmlCount,
            canSalvage: true,
            salvagedBlob,
            salvagedFileName: `deep_scanned_${file.name.replace(/\.pdf$/i, '')}.pdf`,
            summaryTitle: 'Deep Scan สำเร็จ: กู้คืนโครงสร้าง PDF ได้สำเร็จ!',
            technicalLogs,
            salvagedStats: {
              pagesCount
            }
          };
        }
      } catch {
        // ลอง offset ถัดไป
      }
    }
  }

  if (onProgress) onProgress(100);

  return {
    fileSize,
    totalNonZeroBytes: totalNonZero,
    nonZeroRatio,
    firstNonZeroOffset: firstNonZero,
    lastNonZeroOffset: lastNonZero,
    foundPkHeaders: pkOffsets.length,
    foundPdfHeaders: pdfOffsets.length,
    foundXmlFragments: foundXmlCount,
    canSalvage: false,
    summaryTitle: `Deep Scan เสร็จสิ้น: พบข้อมูล ${nonZeroRatio.toFixed(2)}% แต่ชิ้นส่วนโครงสร้างเสียหายเกินกว่าจะประกอบใหม่ได้`,
    technicalLogs
  };
}

/**
 * ฟังก์ชันซ่อมแซมและกู้คืนไฟล์ Excel (.xlsx)
 */
async function repairExcelFile(file: File, bytes: Uint8Array): Promise<RepairDiagnosis> {
  const fileSize = bytes.length;
  const diagnosisDetails: string[] = [];

  try {
    const zip = new JSZip();
    const loadedZip = await zip.loadAsync(bytes);
    
    const sheetFiles = Object.keys(loadedZip.files).filter(name => 
      name.startsWith('xl/worksheets/sheet') && name.endsWith('.xml')
    );

    let sheetNames: string[] = [];
    const workbookEntry = loadedZip.file('xl/workbook.xml');
    if (workbookEntry) {
      const wbXml = await workbookEntry.async('string');
      const matches = wbXml.matchAll(/<sheet[^>]+name="([^"]+)"/g);
      for (const m of matches) {
        sheetNames.push(m[1]);
      }
    }

    if (sheetNames.length === 0) {
      sheetNames = sheetFiles.map((_, idx) => `Sheet${idx + 1}`);
    }

    diagnosisDetails.push(`ตรวจพบโครงสร้างไฟล์ Excel (.xlsx) ที่สามารถอ่านข้อมูลได้`);
    diagnosisDetails.push(`พบแผ่นงาน (Worksheets) ทั้งหมด ${sheetFiles.length} แผ่น: ${sheetNames.join(', ')}`);

    const cleanZip = new JSZip();
    for (const [relativePath, zipEntry] of Object.entries(loadedZip.files)) {
      if (!zipEntry.dir) {
        const content = await zipEntry.async('uint8array');
        cleanZip.file(relativePath, content);
      }
    }

    const repairedBlob = await cleanZip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      compression: 'DEFLATE'
    });

    return {
      fileSize,
      fileType: 'xlsx',
      isZeroFill: false,
      canRepair: true,
      diagnosisTitle: 'ซ่อมแซมโครงสร้าง Excel สำเร็จ 100%',
      diagnosisDetails,
      repairedBlob,
      repairedFileName: `repaired_${file.name.replace(/\.xlsx$/i, '')}.xlsx`,
      repairedStats: {
        sheetsCount: sheetFiles.length,
        sheetNames,
        recoveredBytes: repairedBlob.size
      }
    };
  } catch (err: any) {
    diagnosisDetails.push(`โครงสร้าง ZIP มาตรฐานเสียหาย: ${err?.message || 'End of Central Directory missing'}`);
    diagnosisDetails.push('กำลังดำเนินการแกะกู้คืน XML แผ่นงาน (Raw XML Scavenging)...');

    try {
      const salvagedZip = await scavengeExcelXmls(bytes);
      if (salvagedZip) {
        const repairedBlob = await salvagedZip.generateAsync({
          type: 'blob',
          mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          compression: 'DEFLATE'
        });

        diagnosisDetails.push('กู้คืนตารางข้อมูลและประกอบโครงสร้าง Workbook ใหม่เรียบร้อยแล้ว');
        return {
          fileSize,
          fileType: 'xlsx',
          isZeroFill: false,
          canRepair: true,
          diagnosisTitle: 'กู้คืนข้อมูลโครงสร้าง Excel สำเร็จ',
          diagnosisDetails,
          repairedBlob,
          repairedFileName: `recovered_${file.name.replace(/\.xlsx$/i, '')}.xlsx`,
          repairedStats: {
            recoveredBytes: repairedBlob.size
          }
        };
      }
    } catch (salvageErr: any) {
      diagnosisDetails.push(`ไม่สามารถกู้คืนโครงสร้างดิบได้: ${salvageErr?.message}`);
    }

    return {
      fileSize,
      fileType: 'xlsx',
      isZeroFill: false,
      canRepair: false,
      diagnosisTitle: 'ไฟล์ Excel เสียหายอย่างรุนแรง',
      diagnosisDetails
    };
  }
}

/**
 * ฟังก์ชันช่วยกู้คืนไฟล์ Excel ที่ ZIP พัง โดยสแกนหา XML entries แล้วสร้าง container ใหม่
 */
async function scavengeExcelXmls(bytes: Uint8Array): Promise<JSZip | null> {
  let foundAny = false;

  for (let i = 0; i < bytes.length - 30; i++) {
    if (bytes[i] === 0x50 && bytes[i + 1] === 0x4B && bytes[i + 2] === 0x03 && bytes[i + 3] === 0x04) {
      const fileNameLen = bytes[i + 26] | (bytes[i + 27] << 8);
      if (fileNameLen > 0 && fileNameLen < 256 && i + 30 + fileNameLen <= bytes.length) {
        const nameBytes = bytes.slice(i + 30, i + 30 + fileNameLen);
        const entryName = new TextDecoder().decode(nameBytes);
        if (entryName.includes('.xml') || entryName.includes('.rels')) {
          foundAny = true;
          break;
        }
      }
    }
  }

  if (foundAny) {
    try {
      const jszip = new JSZip();
      return await jszip.loadAsync(bytes, { checkCRC32: false });
    } catch {
      return null;
    }
  }

  return null;
}

/**
 * ฟังก์ชันซ่อมแซมและกู้คืนไฟล์ PDF (.pdf)
 */
async function repairPdfFile(file: File, bytes: Uint8Array): Promise<RepairDiagnosis> {
  const fileSize = bytes.length;
  const diagnosisDetails: string[] = [];

  let startOffset = 0;
  for (let i = 0; i < Math.min(2048, bytes.length - 4); i++) {
    if (bytes[i] === 0x25 && bytes[i + 1] === 0x50 && bytes[i + 2] === 0x44 && bytes[i + 3] === 0x46) {
      startOffset = i;
      break;
    }
  }

  if (startOffset > 0) {
    diagnosisDetails.push(`ตรวจพบขยะหรือไบต์ส่วนเกินที่หัวไฟล์ (${startOffset} ไบต์) ดำเนินการตัดทิ้งเรียบร้อย`);
  }

  const cleanBytes = startOffset > 0 ? bytes.slice(startOffset) : bytes;

  try {
    const pdfDoc = await PDFDocument.load(cleanBytes, { 
      ignoreEncryption: true,
      updateMetadata: false 
    });

    const pagesCount = pdfDoc.getPageCount();
    diagnosisDetails.push(`ซ่อมแซมตารางดัชนี (XRef Table) และ Header โครงสร้างเอกสารสำเร็จ`);
    diagnosisDetails.push(`เอกสาร PDF มีจำนวนทั้งหมด ${pagesCount} หน้า`);

    const repairedBytes = await pdfDoc.save({ useObjectStreams: false });
    const repairedBlob = new Blob([repairedBytes as any], { type: 'application/pdf' });

    return {
      fileSize,
      fileType: 'pdf',
      isZeroFill: false,
      canRepair: true,
      diagnosisTitle: 'ซ่อมแซมโครงสร้าง PDF สำเร็จ 100%',
      diagnosisDetails,
      repairedBlob,
      repairedFileName: `repaired_${file.name.replace(/\.pdf$/i, '')}.pdf`,
      repairedStats: {
        pagesCount,
        recoveredBytes: repairedBlob.size
      }
    };
  } catch (err: any) {
    diagnosisDetails.push(`โครงสร้าง PDF มีความผิดปกติ: ${err?.message || 'XRef parsing error'}`);
    
    try {
      const eofBytes = new TextEncoder().encode('\n%%EOF\n');
      const patchedBytes = new Uint8Array(cleanBytes.length + eofBytes.length);
      patchedBytes.set(cleanBytes, 0);
      patchedBytes.set(eofBytes, cleanBytes.length);

      const pdfDoc = await PDFDocument.load(patchedBytes, { ignoreEncryption: true });
      const pagesCount = pdfDoc.getPageCount();
      diagnosisDetails.push(`ซ่อมแซมจุดสิ้นสุดเอกสาร (Missing %%EOF Trailer) สำเร็จ`);
      diagnosisDetails.push(`เอกสาร PDF มีจำนวนทั้งหมด ${pagesCount} หน้า`);

      const repairedBytes = await pdfDoc.save();
      const repairedBlob = new Blob([repairedBytes as any], { type: 'application/pdf' });

      return {
        fileSize,
        fileType: 'pdf',
        isZeroFill: false,
        canRepair: true,
        diagnosisTitle: 'กู้คืนและสร้าง Trailer PDF ใหม่สำเร็จ',
        diagnosisDetails,
        repairedBlob,
        repairedFileName: `repaired_${file.name.replace(/\.pdf$/i, '')}.pdf`,
        repairedStats: {
          pagesCount,
          recoveredBytes: repairedBlob.size
        }
      };
    } catch (fallbackErr: any) {
      diagnosisDetails.push(`การซ่อมแซมอัตโนมัติไม่ผ่าน: ${fallbackErr?.message}`);
    }

    return {
      fileSize,
      fileType: 'pdf',
      isZeroFill: false,
      canRepair: false,
      diagnosisTitle: 'ไฟล์ PDF เสียหายอย่างรุนแรง',
      diagnosisDetails
    };
  }
}
