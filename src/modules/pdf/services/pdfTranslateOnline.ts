/**
 * ตัวแปล + ทรัพยากรฝั่งเบราว์เซอร์สำหรับ "แปล PDF รักษารูปแบบเดิม"
 * - แปล: Google Translate (POST เป็นชุด ส่งแต่ละชิ้นเป็น q แยก — ผลคู่ต้นฉบับ 1:1) → สำรอง MyMemory ทีละชิ้น
 *   ข้อความในเอกสารถูกส่งไปยังบริการแปลออนไลน์ (แจ้งผู้ใช้ในหน้าเครื่องมือ)
 * - ฟอนต์: ไทย/อังกฤษใช้ Sarabun ที่มากับแอป, จีน/ญี่ปุ่นโหลด Noto Sans SC/JP แบบ TrueType (WOFF จาก @fontsource ปักรุ่น)
 *   ผ่าน jsDelivr + Sarabun เป็นฟอนต์สำรอง (ไม่ใช้ .otf ของ noto-cjk เพราะเป็น CFF แบบ CID ที่ pdf-lib ฝังแล้วรูปผิด)
 * - ภาพหน้าต้นฉบับ: เรนเดอร์ด้วย pdf.js ใช้ตรวจข้อความที่ซ่อน สีตัวอักษร และเส้นตาราง
 */
import {
  translatePdfPreservingLayout, type OcrLine, type PageRaster, type TargetLang, type TranslateLayoutResult, type Translator,
} from './pdfTranslateLayout';

const GOOGLE_LANG: Record<TargetLang, string> = { th: 'th', en: 'en', zh: 'zh-CN', ja: 'ja' };
const SARABUN_URL = '/fonts/Sarabun-Regular.ttf';
const CJK_FONT_URL: Partial<Record<TargetLang, string>> = {
  zh: 'https://cdn.jsdelivr.net/npm/@fontsource/noto-sans-sc@5.0.19/files/noto-sans-sc-chinese-simplified-400-normal.woff',
  ja: 'https://cdn.jsdelivr.net/npm/@fontsource/noto-sans-jp@5.0.19/files/noto-sans-jp-japanese-400-normal.woff',
};

export type TranslateEngine = 'google' | 'mymemory' | 'offline-dict' | 'none';

/** พจนานุกรมคำศัพท์เอกสารออฟไลน์ (TH <-> EN) ใช้สำรองทันทีเมื่อเครื่องปิดเน็ต/LAN */
const OFFLINE_EN_TO_TH: Array<[RegExp, string]> = [
  [/\bTax\s+Invoice\b/gi, 'ใบกำกับภาษี'],
  [/\bPurchase\s+Order\b/gi, 'ใบสั่งซื้อ'],
  [/\bDelivery\s+Note\b/gi, 'ใบส่งสินค้า'],
  [/\bBilling\s+Note\b/gi, 'ใบวางบิล'],
  [/\bQuotation\b/gi, 'ใบเสนอราคา'],
  [/\bReceipt\b/gi, 'ใบเสร็จรับเงิน'],
  [/\bInvoice\b/gi, 'ใบแจ้งหนี้'],
  [/\bContract\b/gi, 'สัญญา'],
  [/\bAgreement\b/gi, 'ข้อตกลง'],
  [/\bConfidential\b/gi, 'เอกสารลับ'],
  [/\bSample\s+Document\b/gi, 'เอกสารตัวอย่าง'],
  [/\bDocument\b/gi, 'เอกสาร'],
  [/\bGrand\s+Total\b/gi, 'ยอดรวมสุทธิ'],
  [/\bSub\s*total\b/gi, 'รวมเป็นเงิน'],
  [/\bTotal\s+Amount\b/gi, 'จำนวนเงินรวม'],
  [/\bTotal\b/gi, 'รวมทั้งหมด'],
  [/\bAmount\b/gi, 'จำนวนเงิน'],
  [/\bUnit\s+Price\b/gi, 'ราคาต่อหน่วย'],
  [/\bPrice\b/gi, 'ราคา'],
  [/\bQuantity\b/gi, 'จำนวน'],
  [/\bDescription\b/gi, 'รายละเอียด'],
  [/\bCustomer\b/gi, 'ลูกค้า'],
  [/\bCompany\b/gi, 'บริษัท'],
  [/\bAddress\b/gi, 'ที่อยู่'],
  [/\bTelephone\b|\bPhone\b/gi, 'โทรศัพท์'],
  [/\bEmail\b/gi, 'อีเมล'],
  [/\bDate\b/gi, 'วันที่'],
  [/\bPage\b/gi, 'หน้า'],
  [/\bSignature\b/gi, 'ลายเซ็น'],
  [/\bAuthorized\b/gi, 'ผู้มีอำนาจลงนาม'],
  [/\bApproved\s+by\b/gi, 'ผู้อนุมัติ'],
  [/\bPrepared\s+by\b/gi, 'ผู้จัดทำ'],
  [/\bSummary\b/gi, 'สรุป'],
  [/\bReport\b/gi, 'รายงาน'],
  [/\bNote\b|\bRemark\b/gi, 'หมายเหตุ'],
  [/\bPayment\b/gi, 'การชำระเงิน'],
  [/\bBalance\b/gi, 'ยอดคงเหลือ'],
  [/\bAccount\b/gi, 'บัญชี'],
  [/\bBranch\b/gi, 'สาขา'],
  [/\bName\b/gi, 'ชื่อ'],
];

const OFFLINE_TH_TO_EN: Array<[RegExp, string]> = [
  [/ใบกำกับภาษี/g, 'Tax Invoice'],
  [/ใบเสนอราคา/g, 'Quotation'],
  [/ใบเสร็จรับเงิน/g, 'Receipt'],
  [/ใบแจ้งหนี้/g, 'Invoice'],
  [/ใบวางบิล/g, 'Billing Note'],
  [/ใบสั่งซื้อ/g, 'Purchase Order'],
  [/ใบส่งสินค้า/g, 'Delivery Note'],
  [/ยอดรวมสุทธิ/g, 'Grand Total'],
  [/รวมเป็นเงิน/g, 'Subtotal'],
  [/รวมทั้งหมด/g, 'Total'],
  [/จำนวนเงิน/g, 'Amount'],
  [/ราคาต่อหน่วย/g, 'Unit Price'],
  [/รายละเอียด/g, 'Description'],
  [/หมายเหตุ/g, 'Remark'],
  [/วันที่/g, 'Date'],
  [/ที่อยู่/g, 'Address'],
  [/โทรศัพท์/g, 'Tel'],
  [/ชื่อบัญชี/g, 'Account Name'],
  [/เลขที่บัญชี/g, 'Account No.'],
  [/สาขา/g, 'Branch'],
  [/ลายเซ็น/g, 'Signature'],
  [/ผู้อนุมัติ/g, 'Approved By'],
  [/เอกสารตัวอย่าง/g, 'Sample Document'],
  [/เอกสารลับ/g, 'Confidential'],
  [/หน้า/g, 'Page'],
];

function translateOfflineFallback(text: string, target: TargetLang): string | null {
  const rules = target === 'th' ? OFFLINE_EN_TO_TH : target === 'en' ? OFFLINE_TH_TO_EN : null;
  if (!rules) return null;
  let out = text;
  let changed = false;
  for (const [re, rep] of rules) {
    const next = out.replace(re, rep);
    if (next !== out) {
      out = next;
      changed = true;
    }
  }
  return changed ? out : null;
}

/** ล้างผลแปล: แท็กที่บริการแปลแทรกมา (เช่น <g id="4">) และ HTML entity */
export function cleanTranslation(s: string): string {
  return s
    .replace(/<\/?[a-z][^>]*>/gi, '')
    .replace(/&quot;/g, '"').replace(/&#39;|&apos;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&')
    .replace(/\s+/g, ' ').trim();
}

async function withTimeout<T>(ms: number, run: (signal: AbortSignal) => Promise<T>): Promise<T> {
  const ctrl = new AbortController();
  const t = setTimeout(() => ctrl.abort(), ms);
  try { return await run(ctrl.signal); } finally { clearTimeout(t); }
}

/** Google: แปลหลายชิ้นในคำขอเดียว (คั่นด้วยขึ้นบรรทัด) — คืน null ถ้าจำนวนบรรทัดที่ได้ไม่ตรง */
/**
 * Google: หลายชิ้นในคำขอเดียว — ส่งเป็น q แยกกันทีละชิ้น (ได้คำแปลคู่กับต้นฉบับ 1:1 ไม่เลื่อนแถว)
 * คืน null ถ้าจำนวนผลไม่ตรง
 */
async function googleBatch(texts: string[], target: TargetLang): Promise<string[] | null> {
  const body = texts.map(t => `q=${encodeURIComponent(t)}`).join('&');
  const url = `https://translate.googleapis.com/translate_a/t?client=gtx&sl=auto&tl=${GOOGLE_LANG[target]}&format=text`;
  const res = await withTimeout(20000, signal => fetch(url, { method: 'POST', signal, headers: { 'Content-Type': 'application/x-www-form-urlencoded;charset=UTF-8' }, body }));
  if (!res.ok) throw new Error(`google ${res.status}`);
  const data = await res.json();
  if (!Array.isArray(data)) throw new Error('google: bad response');
  // หลายชิ้น: [[คำแปล, ภาษาต้นทาง], ...] / ชิ้นเดียว: [คำแปล, ภาษาต้นทาง] หรือ "คำแปล"
  const items: any[] = texts.length === 1 && !Array.isArray(data[0]) ? [data] : data;
  const parts = items.map(it => (typeof it === 'string' ? it : Array.isArray(it) ? String(it[0] ?? '') : ''));
  return parts.length === texts.length ? parts.map(cleanTranslation) : null;
}

async function myMemory(text: string, target: TargetLang): Promise<string | null> {
  const src = /[฀-๿]/.test(text) ? 'th' : /[぀-ヿ]/.test(text) ? 'ja' : /[㐀-鿿]/.test(text) ? 'zh-CN' : 'en';
  const dst = GOOGLE_LANG[target];
  if (src === dst) return null;
  const url = `https://api.mymemory.translated.net/get?q=${encodeURIComponent(text.slice(0, 480))}&langpair=${src}|${dst}`;
  const res = await withTimeout(10000, signal => fetch(url, { signal }));
  if (!res.ok) return null;
  const data = await res.json();
  const out = data?.responseData?.translatedText;
  return typeof out === 'string' && out.trim() && !/MYMEMORY WARNING|QUERY LENGTH LIMIT/i.test(out) ? cleanTranslation(out) : null;
}

/** ตัวแปลออนไลน์ + circuit breaker + พจนานุกรมเอกสารออฟไลน์สำรองเมื่อปิดเน็ต/LAN */
export function createOnlineTranslator(): { translate: Translator; engine: () => TranslateEngine } {
  let engine: TranslateEngine = 'none';
  let googleDown = typeof navigator !== 'undefined' && navigator.onLine === false;
  let myMemoryDown = googleDown;
  let myMemoryFailStreak = 0;

  const translate: Translator = async (texts, target) => {
    const out: (string | null)[] = texts.map(() => null);
    if (!googleDown) {
      try {
        // ชุดละไม่เกิน ~3,000 ตัวอักษร
        let i = 0;
        while (i < texts.length) {
          let j = i, len = 0;
          while (j < texts.length && (j === i || len + texts[j].length < 3000)) { len += texts[j].length + 1; j++; }
          const chunk = texts.slice(i, j);
          let res = await googleBatch(chunk, target);
          if (!res) res = await Promise.all(chunk.map(t => googleBatch([t], target).then(r => r?.[0] ?? '').catch(() => '')));
          res.forEach((r, k) => { out[i + k] = r || null; });
          engine = 'google';
          i = j;
        }
        return out;
      } catch { googleDown = true; }
    }
    if (!myMemoryDown) {
      for (let i = 0; i < texts.length; i++) {
        if (out[i]) continue;
        try {
          out[i] = await myMemory(texts[i], target);
          if (out[i]) {
            myMemoryFailStreak = 0;
            engine = engine === 'google' ? 'google' : 'mymemory';
          }
        } catch {
          myMemoryFailStreak++;
          if (myMemoryFailStreak >= 2) {
            myMemoryDown = true;
            break;
          }
        }
      }
    }
    // โหมดออฟไลน์/LAN: ใช้พจนานุกรมคำศัพท์เอกสารในเครื่องแทน เพื่อไม่ให้ค้างและยังแปลคำสำคัญในเอกสารได้
    if (googleDown && myMemoryDown) {
      for (let i = 0; i < texts.length; i++) {
        if (out[i]) continue;
        const localHit = translateOfflineFallback(texts[i], target);
        if (localHit) {
          out[i] = localHit;
          if (engine === 'none') engine = 'offline-dict';
        }
      }
    }
    return out;
  };
  return { translate, engine: () => engine };
}

const fontCache = new Map<string, Uint8Array>();
async function loadFont(url: string, timeoutMs = 10000): Promise<Uint8Array> {
  const hit = fontCache.get(url);
  if (hit) return hit;
  const res = await withTimeout(timeoutMs, signal => fetch(url, { signal }));
  if (!res.ok) throw new Error(`โหลดฟอนต์สำหรับภาษาเป้าหมายไม่สำเร็จ (${res.status})`);
  const bytes = new Uint8Array(await res.arrayBuffer());
  fontCache.set(url, bytes);
  return bytes;
}

export interface BrowserTranslateResult extends TranslateLayoutResult { engine: TranslateEngine }

/** แปลไฟล์ PDF ในเบราว์เซอร์ โดยรักษารูปแบบเดิม */
export async function translatePdfFileKeepLayout(
  file: File, target: TargetLang, pdfjs: any, onProgress?: (msg: string) => void,
): Promise<BrowserTranslateResult> {
  const bytes = new Uint8Array(await file.arrayBuffer());
  onProgress?.('กำลังอ่านเอกสาร…');
  const src = await pdfjs.getDocument({ data: bytes.slice() }).promise;
  const SCALE = 1.5;
  const rasterPage = async (i: number): Promise<PageRaster | null> => {
    const page = await src.getPage(i + 1);
    const vp = page.getViewport({ scale: SCALE, rotation: 0 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(vp.width);
    canvas.height = Math.ceil(vp.height);
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx) return null;
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    const img = ctx.getImageData(0, 0, canvas.width, canvas.height);
    const view = page.view as number[]; // [x0, y0, x1, y1] ของพื้นที่ที่แสดง (CropBox)
    return { width: canvas.width, height: canvas.height, data: img.data, scale: SCALE, viewLeft: view[0], viewTop: view[3] };
  };
  onProgress?.('กำลังโหลดฟอนต์…');
  const sarabun = await loadFont(SARABUN_URL);
  const cjkUrl = CJK_FONT_URL[target];
  let fontBytes = sarabun;
  if (cjkUrl) {
    try {
      fontBytes = await loadFont(cjkUrl, 8000);
    } catch {
      fontBytes = sarabun; // สำรองในเครื่องเมื่อปิดเน็ต
    }
  }
  const tr = createOnlineTranslator();
  // OCR หน้าภาพสแกน: ตัวอ่าน tesseract ตัวเดียวใช้ทุกหน้า (โหลดโมเดลจากในเครื่องก่อนรองรับออฟไลน์ 100%)
  let worker: any = null;
  const OCR_SCALE = 2;
  const ocrPage = async (i: number): Promise<OcrLine[] | null> => {
    onProgress?.(`กำลังอ่านข้อความจากภาพสแกน หน้า ${i + 1}…`);
    if (!worker) {
      const mod: any = await import('tesseract.js');
      const createWorker = mod.createWorker || mod.default?.createWorker;
      try {
        worker = await createWorker('tha+eng', 1, { workerPath: '/tesseract/worker.min.js', corePath: '/tesseract/', langPath: '/tesseract/lang-data', errorHandler: () => {} });
      } catch {
        worker = await createWorker('tha+eng', 1, { workerPath: '/tesseract/worker.min.js', corePath: '/tesseract/', errorHandler: () => {} });
      }
    }
    const page = await src.getPage(i + 1);
    const vp = page.getViewport({ scale: OCR_SCALE, rotation: 0 });
    const canvas = document.createElement('canvas');
    canvas.width = Math.ceil(vp.width);
    canvas.height = Math.ceil(vp.height);
    const ctx = canvas.getContext('2d');
    if (!ctx) return null;
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    const { data } = await worker.recognize(canvas, {}, { blocks: true, text: false });
    const view = page.view as number[];
    const toPt = (px: number, py: number): [number, number] => [px / OCR_SCALE + view[0], view[3] - py / OCR_SCALE];
    const box = (b: any): [number, number, number, number] => {
      const [x0, y1] = toPt(b.x0, b.y0);
      const [x1, y0] = toPt(b.x1, b.y1);
      return [x0, y0, x1, y1];
    };
    const out: OcrLine[] = [];
    for (const b of data?.blocks ?? []) for (const p of b.paragraphs ?? []) for (const l of p.lines ?? []) {
      // ตัดเศษที่ OCR อ่านผิด (ตราสัญลักษณ์ / เส้น) — บรรทัดจริงมั่นใจ ~90+; แถวสระบน/วรรณยุกต์ที่ OCR แยกเป็นบรรทัดขยะมัก < 65
      // บรรทัดไทยที่โดนตรา/ลายเซ็นทับ ความมั่นใจลดลงได้ → รับถ้า ≥ 50 และเป็นอักษรไทยเป็นส่วนใหญ่ (แถวขยะเป็นละตินมั่ว ๆ)
      const letters = (l.text || '').match(/\p{L}/gu) ?? [];
      const thaiShare = letters.length ? letters.filter((c: string) => /[฀-๿]/.test(c)).length / letters.length : 0;
      if (!(l.confidence >= 70 || (l.confidence >= 50 && thaiShare >= 0.6 && letters.length >= 4)) || !/\p{L}{2,}/u.test(l.text || '')) continue;
      // คำที่ OCR ไม่มั่นใจมาก (เศษจากตรา/รอยเปื้อน) ทิ้ง — คำอื่นเก็บไว้ทั้งหมด (ตัดออกจะเหลือของเดิมโผล่ใต้คำแปล)
      const words = (l.words ?? []).filter((w: any) => (w.text || '').trim() && (w.confidence ?? 100) >= 30).map((w: any) => ({ text: String(w.text), bbox: box(w.bbox), conf: Number(w.confidence ?? 100) }));
      if (!words.some((w: any) => /\p{L}{2,}/u.test(w.text))) continue;
      const by = l.baseline && Number.isFinite(l.baseline.y0) ? (l.baseline.y0 + l.baseline.y1) / 2 : l.bbox.y1 - (l.bbox.y1 - l.bbox.y0) * 0.22;
      out.push({
        text: String(l.text).replace(/\s+/g, ' ').trim(),
        bbox: box(l.bbox),
        baseline: toPt(0, by)[1],
        words,
      });
    }
    return out;
  };
  try {
    const result = await translatePdfPreservingLayout(bytes, target, tr.translate, {
      fontBytes, fallbackFontBytes: cjkUrl ? sarabun : undefined, rasterPage, ocrPage,
      onProgress: (d, t) => onProgress?.(`กำลังแปล ${d}/${t} ข้อความ…`),
    });
    return { ...result, engine: tr.engine() };
  } finally {
    if (worker) { try { await worker.terminate(); } catch { /* ข้าม */ } }
    try { await src.destroy(); } catch { /* ข้าม */ }
  }
}
