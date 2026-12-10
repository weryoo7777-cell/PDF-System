/**
 * สตูดิโอแก้ไขข้อความใน PDF (แก้ที่ต้นทาง ใช้ฟอนต์เดิมของเอกสาร)
 * - คลิกบรรทัดข้อความบนหน้าเพื่อแก้ในที่ (Enter = บันทึก, Esc = ยกเลิก)
 * - แก้เฉพาะรหัสตัวอักษรที่เปลี่ยนในคำสั่งเดิม ฟอนต์/ตำแหน่ง/สี/ลำดับการวาดเดิมทั้งหมด
 * - ถ้าฟอนต์ที่ฝังไม่มีตัวอักษรที่พิมพ์ จะไม่เปลี่ยนเป็นฟอนต์อื่นเอง ให้ผู้ใช้เลือกฟอนต์ฉบับเต็มที่ตรวจแล้วว่าตรงกัน
 * - หลังแก้ทุกครั้งตรวจผล: ถอดข้อความกลับ + เทียบภาพว่าส่วนอื่นของหน้าไม่เปลี่ยน
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { pdfjs } from 'react-pdf';
import {
  ArrowLeft, ArrowRight, ZoomIn, ZoomOut, Undo2, Redo2, Download, FileEdit, X, AlertTriangle,
  CheckCircle2, Type, Search, RefreshCw, FolderOpen, Info, PencilLine, Save, Sparkles, Scan,
} from 'lucide-react';
import {
  loadEditDocument, applyLineEdit, installFullFont, repairToUnicodeWithFullFonts, visualCheckEdit, describeFont, repairBrokenTitle,
  listFormFields, fillFormFields, type FormFieldBox,
  detectBlankSlots, writeTextInSlot, detectBoxGroups, fillBoxGroup, type BlankSlot, type BoxGroup,
  drawMark, eraseInBox, detectBoxCells,
  type EditDocument, type TextLine, type PdfFontInfo,
} from '../services/pdfTextEditEngine';

interface PdfTextEditorProps {
  file: File;
  onClose?: () => void;
  onBackToHub?: () => void;
  onDownload?: (blob: Blob, filename: string) => void;
}

interface Version { bytes: Uint8Array; label: string }

/** จุดที่ค้นพบ: ในบรรทัดข้อความ หรือในชุดกล่องตัวเลข (เทียบโดยไม่สนขีด/ช่องว่าง) */
type LineMatch = { kind: 'line'; pageIndex: number; line: TextLine; nth: number; bbox: [number, number, number, number] };
type GroupMatch = { kind: 'group'; pageIndex: number; group: BoxGroup; start: number; len: number; bbox: [number, number, number, number] };
type FindMatch = LineMatch | GroupMatch;

/**
 * หน้าที่ไม่ได้เลือกอยู่ในโหมด "ต่อกัน": วาดเป็นภาพอย่างเดียว (ใช้เอกสาร pdf.js ร่วมกัน ไม่โหลดซ้ำทุกหน้า)
 * คลิกเพื่อเลือกหน้านั้น → กลายเป็นหน้าที่แก้ไขได้
 */
/** ความกว้างข้อความ (px) ในฟอนต์ Sarabun ที่ขนาด size — ใช้ย่อตัวอักษรในช่องพิมพ์ให้พอดีช่อง */
let measureCtx: CanvasRenderingContext2D | null = null;
function measureSarabun(text: string, size: number): number {
  if (!text) return 0;
  try {
    measureCtx = measureCtx ?? document.createElement('canvas').getContext('2d');
    if (measureCtx) { measureCtx.font = `${size}px Sarabun, Tahoma, sans-serif`; return measureCtx.measureText(text).width; }
  } catch { /* ใช้ค่าประมาณด้านล่าง */ }
  return text.length * size * 0.55;
}

function StaticPage({ docPromise, pageIndex, scale, onActivate, fallbackSize }: { docPromise: Promise<any> | null; pageIndex: number; scale: number; onActivate: (p: number) => void; fallbackSize: { w: number; h: number } | null }) {
  const ref = useRef<HTMLCanvasElement>(null);
  const [size, setSize] = useState<{ w: number; h: number } | null>(null);
  useEffect(() => {
    if (!docPromise) return;
    let cancelled = false;
    let task: any = null;
    (async () => {
      try {
        const pdf = await docPromise;
        const page = await pdf.getPage(pageIndex + 1);
        const vp = page.getViewport({ scale });
        if (cancelled || !ref.current) return;
        setSize({ w: vp.width, h: vp.height });
        const dpr = window.devicePixelRatio || 1;
        const off = document.createElement('canvas');
        off.width = Math.floor(vp.width * dpr); off.height = Math.floor(vp.height * dpr);
        const octx = off.getContext('2d')!;
        octx.setTransform(dpr, 0, 0, dpr, 0, 0);
        task = page.render({ canvasContext: octx, viewport: vp, canvas: off } as any);
        await task.promise;
        const c = ref.current;
        if (cancelled || !c) return;
        c.width = off.width; c.height = off.height;
        c.style.width = `${vp.width}px`; c.style.height = `${vp.height}px`;
        c.getContext('2d')!.drawImage(off, 0, 0);
      } catch (err: any) {
        if (err?.name !== 'RenderingCancelledException') console.warn('[StaticPage]', err);
      }
    })();
    return () => { cancelled = true; task?.cancel?.(); };
  }, [docPromise, pageIndex, scale]);
  return (
    <div data-page-wrap={pageIndex} onClick={() => onActivate(pageIndex)} title={`หน้า ${pageIndex + 1} — คลิกเพื่อแก้ไขหน้านี้`}
      className="relative mx-auto my-6 first:mt-0 bg-white shadow-md cursor-pointer" style={size ? { width: size.w, height: size.h } : fallbackSize ? { width: fallbackSize.w, height: fallbackSize.h } : { width: 600, height: 840 }}>
      <canvas ref={ref} className="block" />
      <div className="absolute top-1 right-1 px-1.5 py-0.5 rounded bg-slate-900/60 text-white text-[10px]">หน้า {pageIndex + 1}</div>
    </div>
  );
}

interface EditReport {
  kind: 'ok' | 'warn' | 'error';
  title: string;
  details: string[];
}

export default function PdfTextEditor({ file, onClose, onBackToHub, onDownload }: PdfTextEditorProps) {
  const [versions, setVersions] = useState<Version[]>([]);
  const [cursor, setCursor] = useState(-1);
  const [ed, setEd] = useState<EditDocument | null>(null);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [pageIndex, setPageIndex] = useState(0);
  const [scale, setScale] = useState(1.3);
  const [busy, setBusy] = useState<string | null>(null);
  const [editingLine, setEditingLine] = useState<TextLine | null>(null);
  const [editValue, setEditValue] = useState('');
  // กำลังพิมพ์อยู่ (ช่องพิมพ์ทึบ) — หยุดพิมพ์ 700ms แล้วตัวอย่างพร้อม ช่องจะโปร่งใสให้เห็นผลจริงบนหน้า
  const [typing, setTyping] = useState(false);
  const typingTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const markTyping = () => {
    setTyping(true);
    if (typingTimer.current) clearTimeout(typingTimer.current);
    typingTimer.current = setTimeout(() => setTyping(false), 700);
  };
  const [previewBytes, setPreviewBytes] = useState<Uint8Array | null>(null);
  const [previewState, setPreviewState] = useState<{ status: 'idle' | 'working' | 'ok' | 'missing' | 'error'; message?: string }>({ status: 'idle' });
  const previewSeq = useRef(0);
  const [report, setReport] = useState<EditReport | null>(null);
  const [missingFont, setMissingFont] = useState<{ font: PdfFontInfo; chars: string[] } | null>(null);
  const [findQuery, setFindQuery] = useState('');
  const [replaceWith, setReplaceWith] = useState('');
  const [findOpen, setFindOpen] = useState(false);
  const [matchCase, setMatchCase] = useState(false);
  const [findIndex, setFindIndex] = useState(0);
  const findInputRef = useRef<HTMLInputElement>(null);
  const [pageSize, setPageSize] = useState<{ w: number; h: number } | null>(null);
  const [viewport, setViewport] = useState<any>(null);
  // ช่องฟอร์มที่ไฟล์มีอยู่แล้ว (สีฟ้า คลิกแล้วพิมพ์ได้)
  const [fields, setFields] = useState<FormFieldBox[]>([]);
  const [editingField, setEditingField] = useState<FormFieldBox | null>(null);
  const [fieldValue, setFieldValue] = useState('');
  /** กด Esc: ยกเลิก — ไม่ให้ blur ตอนช่องหายไปบันทึกค่า */
  const fieldCancelRef = useRef(false);
  // ช่องว่างให้กรอก (จุดไข่ปลา) ในไฟล์ที่ไม่มีช่องฟอร์มจริง
  const [editingSlot, setEditingSlot] = useState<BlankSlot | null>(null);
  const [slotValue, setSlotValue] = useState('');
  // กล่องกรอกตัวเลขทั้งชุด (กรอกที่แผงขวา ทีเดียวทุกช่อง)
  const [editingGroup, setEditingGroup] = useState<BoxGroup | null>(null);
  const [groupValue, setGroupValue] = useState('');
  const groupInputRef = useRef<HTMLInputElement>(null);
  /** ช่องพิมพ์บนหน้า (ทับกล่องตัวเลขทั้งชุด) และช่องที่กำลังพิมพ์ */
  const pageGroupInputRef = useRef<HTMLInputElement>(null);
  const [groupCaret, setGroupCaret] = useState(0);
  // เปิดชุดใหม่ → โฟกัสช่องพิมพ์บนหน้า หลังวาดเสร็จ (ไม่ให้แป้นพิมพ์ไปที่ปุ่มกล่องหรือแถบค้นหา)
  useEffect(() => {
    if (!editingGroup) return;
    const t = setTimeout(() => pageGroupInputRef.current?.focus(), 0);
    return () => clearTimeout(t);
  }, [editingGroup]);
  const [lineRects, setLineRects] = useState<{ line: TextLine; x: number; y: number; w: number; h: number }[]>([]);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const fontInputRef = useRef<HTMLInputElement>(null);
  const fontTargetRef = useRef<PdfFontInfo | null>(null);
  const renderTaskRef = useRef<any>(null);
  // ฟอนต์ฉบับเต็มที่มากับแอป: ถ้าฟอนต์ในไฟล์ไม่มีตัวที่พิมพ์ และเป็นฟอนต์ตัวเดียวกัน (ตรวจทุก glyph)
  // ระบบเพิ่มเป็นฟอนต์คู่ให้เองโดยไม่ต้องเลือกไฟล์ฟอนต์
  const bundledFonts = useRef<{ name: string; bytes: Uint8Array }[]>([]);
  useEffect(() => {
    (async () => {
      for (const [name, url] of [['Sarabun-Regular', '/fonts/Sarabun-Regular.ttf']] as const) {
        try {
          const r = await fetch(url);
          if (r.ok) bundledFonts.current.push({ name, bytes: new Uint8Array(await r.arrayBuffer()) });
        } catch { /* ไม่มีก็ใช้แบบเดิม */ }
      }
    })();
  }, []);

  const current = cursor >= 0 ? versions[cursor] : null;

  // ---------------- โหมดแสดงหน้า: ทีละหน้า / ต่อกัน (เลื่อนดูทุกหน้า) ----------------
  const [viewMode, setViewMode] = useState<'single' | 'continuous'>(() => {
    try { return localStorage.getItem('qs.pdfTextEditor.viewMode') === 'continuous' ? 'continuous' : 'single'; } catch { return 'single'; }
  });
  useEffect(() => { try { localStorage.setItem('qs.pdfTextEditor.viewMode', viewMode); } catch { /* ignore */ } }, [viewMode]);
  const scrollRef = useRef<HTMLDivElement>(null);
  /** เอกสาร pdf.js ร่วมกันสำหรับหน้าที่ไม่ได้เลือก (โหมดต่อกัน) */
  const sharedDoc = useMemo(() => (current && viewMode === 'continuous' ? pdfjs.getDocument({ data: current.bytes.slice() }).promise : null), [current, viewMode]);
  useEffect(() => () => { sharedDoc?.then((d: any) => d.destroy?.()).catch(() => {}); }, [sharedDoc]);
  /** เลื่อนไปหน้าที่ต้องการหลังวาดเสร็จ (ปุ่มหน้าถัดไป/ก่อนหน้า ในโหมดต่อกัน) */
  const scrollToPageRef = useRef<number | null>(null);
  /** ช่วงที่ไม่ให้การเลื่อนเปลี่ยนหน้าที่เลือก (หลังคลิกหน้า/กดปุ่มหน้า — รอเลย์เอาต์นิ่งก่อน) */
  const pageLockUntil = useRef(0);
  const activatePage = (p: number) => {
    pageLockUntil.current = Date.now() + 900;
    if (p === pageIndex) return;
    setEditingLine(null); setEditingSlot(null); setEditingField(null); setEditingGroup(null);
    setPageIndex(p);
  };
  const goToPage = (p: number) => {
    const n = ed?.pages.length || 1;
    const target = Math.max(0, Math.min(n - 1, p));
    activatePage(target);
    if (viewMode === 'continuous') scrollToPageRef.current = target;
  };
  useEffect(() => {
    if (scrollToPageRef.current === null) return;
    const p = scrollToPageRef.current;
    scrollToPageRef.current = null;
    pageLockUntil.current = Date.now() + 900;
    requestAnimationFrame(() => scrollRef.current?.querySelector(`[data-page-wrap="${p}"]`)?.scrollIntoView({ block: 'start' }));
  }, [pageIndex]);
  // โหมดต่อกัน: หน้าที่เห็นมากที่สุดกลายเป็นหน้าที่แก้ไขได้ (ไม่สลับระหว่างกำลังแก้ข้อความ/ช่อง)
  const editingAnything = !!(editingLine || editingSlot || editingField || editingGroup);
  useEffect(() => {
    if (viewMode !== 'continuous' || !scrollRef.current || editingAnything) return;
    const root = scrollRef.current;
    const ratios = new Map<number, number>();
    const io = new IntersectionObserver(entries => {
      for (const e of entries) ratios.set(Number((e.target as HTMLElement).dataset.pageWrap), e.intersectionRatio);
      let best = -1, bestR = 0;
      for (const [p, r] of ratios) if (r > bestR) { best = p; bestR = r; }
      if (Date.now() < pageLockUntil.current) return;
      if (best >= 0 && best !== pageIndex && bestR > 0.5 && scrollToPageRef.current === null) {
        pageLockUntil.current = Date.now() + 500;
        setPageIndex(best);
      }
    }, { root, threshold: [0, 0.25, 0.5, 0.75, 1] });
    root.querySelectorAll('[data-page-wrap]').forEach(el => io.observe(el));
    return () => io.disconnect();
  }, [viewMode, pageIndex, editingAnything, ed]);

  // ---------------- เครื่องมือติ๊กถูก / กากบาท ----------------
  const [markTool, setMarkTool] = useState<'check' | 'cross' | 'erase' | null>(null);
  useEffect(() => {
    if (!markTool) return;
    const onKey = (e: KeyboardEvent) => { if (e.key === 'Escape') setMarkTool(null); };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [markTool]);

  // ช่องเลือกฟอนต์ (แบบ Word)
  const [fontMenuOpen, setFontMenuOpen] = useState(false);
  const [selectedFontId, setSelectedFontId] = useState<string | null>(null);
  /** แสดงชื่อฟอนต์ด้วยฟอนต์นั้นเอง (ใช้ฟอนต์ที่ติดตั้งในเครื่องถ้ามี เหมือน Word) */
  const fontPreviewStyle = (f: PdfFontInfo): React.CSSProperties => {
    let fam = '';
    try { const v = f.program?.familyName; if (typeof v === 'string') fam = v; } catch { /* ignore */ }
    if (!fam) fam = f.displayName.replace(/[-,]?(Bold|Italic|Oblique|Regular|BoldItalic|MT|PSMT)+$/gi, '').replace(/([a-z])([A-Z])/g, '$1 $2');
    return {
      fontFamily: `"${fam}", "${f.displayName}", Sarabun, Tahoma, sans-serif`,
      fontWeight: f.bold ? 700 : 400,
      fontStyle: /italic|oblique/i.test(f.displayName) ? 'italic' : 'normal',
    };
  };
  // คลิกบรรทัดใหม่ → ช่องเลือกฟอนต์แสดงฟอนต์ของบรรทัดนั้น (เหมือน Word แสดงฟอนต์ของตำแหน่งเคอร์เซอร์)
  useEffect(() => { if (editingLine) setSelectedFontId(editingLine.glyphs.find(g => !g.virtual)?.font.id ?? null); }, [editingLine]);

  /** ความกว้างของข้อความในฟอนต์ของช่องพิมพ์ (px) */
  const measureCtx = useRef<CanvasRenderingContext2D | null>(null);
  const measureText = (text: string, px: number) => {
    if (!measureCtx.current) measureCtx.current = document.createElement('canvas').getContext('2d');
    const c = measureCtx.current;
    if (!c) return text.length * px * 0.56;
    c.font = `${px}px Sarabun, Tahoma, sans-serif`;
    return c.measureText(text).width;
  };

  // Esc ยกเลิกการแก้ได้เสมอ แม้ช่องพิมพ์ไม่มีโฟกัสแล้ว (เช่น คลิกที่อื่นบนหน้า)
  useEffect(() => {
    if (!editingLine) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !e.isComposing) { e.preventDefault(); setEditingLine(null); }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [editingLine]);

  const cacheFullFont = useCallback((name: string, bytes: Uint8Array) => {
    const key = name.toLowerCase();
    if (!bundledFonts.current.some(f => f.name.toLowerCase() === key)) {
      bundledFonts.current.push({ name, bytes });
    }
  }, []);

  /** ค้นหาฟอนต์ฉบับเต็มที่ติดตั้งในเครื่องซึ่งชื่อตรงกับฟอนต์ใน PDF (ใช้ Chrome/Edge Local Font Access API) */
  const collectMatchingLocalFonts = useCallback(async (targetFonts: PdfFontInfo[]): Promise<{ name: string; bytes: Uint8Array }[]> => {
    if (typeof window === 'undefined' || !('queryLocalFonts' in window)) return [];
    const all: any[] = await (window as any).queryLocalFonts();
    const norm = (s: string) => (s || '').toLowerCase().replace(/[\s\-_,]+/g, '').replace(/(regular|normal|mt|psmt)$/i, '');
    const picked: any[] = [];
    const seen = new Set<string>();
    for (const tf of targetFonts) {
      const want = norm(tf.displayName);
      if (!want) continue;
      const wantBase = want.replace(/(bolditalic|boldoblique|bold|italic|oblique|bd|it)+$/i, '');
      const wantItalic = /italic|oblique|,it\b/i.test(tf.displayName);
      const aliases = new Set<string>([want, wantBase]);
      if (/angsana/.test(wantBase)) { aliases.add('angsananew'); aliases.add('angsanaupc'); }
      if (/cordia/.test(wantBase)) { aliases.add('cordianew'); aliases.add('cordiaupc'); }
      if (/browallia/.test(wantBase)) { aliases.add('browallianew'); aliases.add('browalliaupc'); }
      const matches = all.filter(lf => {
        const ps = norm(lf.postscriptName);
        const fn = norm(lf.fullName);
        const fam = norm(lf.family);
        if (ps === want || fn === want || fam === want) return true;
        for (const al of aliases) {
          if (al.length >= 4 && (fam === al || ps.startsWith(al) || fn.startsWith(al) || al.startsWith(fam))) return true;
        }
        return false;
      });
      // เรียงตัวที่ชื่อและสไตล์ (หนา/เอียง) ตรงเป๊ะขึ้นก่อน
      matches.sort((a, b) => {
        const scoreOf = (lf: any) => {
          const ps = norm(lf.postscriptName);
          const fn = norm(lf.fullName);
          const st = String(lf.style || lf.fullName || '').toLowerCase();
          const isB = /bold|black|heavy|semibold/.test(st);
          const isI = /italic|oblique/.test(st);
          let s = 0;
          if (ps === want || fn === want) s += 10;
          if (isB === tf.bold) s += 4;
          if (isI === wantItalic) s += 2;
          return s;
        };
        return scoreOf(b) - scoreOf(a);
      });
      for (const m of matches.slice(0, 6)) {
        const id = m.postscriptName || m.fullName;
        if (id && !seen.has(id)) { seen.add(id); picked.push(m); }
      }
      if (picked.length >= 16) break;
    }
    const out: { name: string; bytes: Uint8Array }[] = [];
    for (const m of picked) {
      try {
        const blob = await m.blob();
        const bytes = new Uint8Array(await blob.arrayBuffer());
        // ข้าม .ttc (collection)
        if (String.fromCharCode(...bytes.slice(0, 4)) === 'ttcf') continue;
        out.push({ name: m.fullName || m.postscriptName || 'LocalFont', bytes });
      } catch { /* ignore */ }
    }
    return out;
  }, []);

  // โหลดไฟล์ครั้งแรก (ถ้ามีตัวอักษร U+FFFD และเบราว์เซอร์เคยอนุญาตสิทธิ์ฟอนต์ในเครื่องไว้แล้ว จะถอดรหัสให้อัตโนมัติทันที)
  useEffect(() => {
    let cancelled = false;
    (async () => {
      try {
        let bytes = new Uint8Array(await file.arrayBuffer());
        let doc = await loadEditDocument(bytes.slice().buffer);
        if (cancelled) return;
        let autoDecodedMsg: string | null = null;
        if (doc.unknownCount > 0 && typeof window !== 'undefined' && 'queryLocalFonts' in window) {
          try {
            const perm = await (navigator as any).permissions?.query?.({ name: 'local-fonts' });
            if (perm?.state === 'granted') {
              const targetFonts = doc.unknownFontIds.map(id => doc.fonts.get(id)).filter((f): f is PdfFontInfo => !!f);
              const locals = await collectMatchingLocalFonts(targetFonts);
              if (locals.length && !cancelled) {
                const repaired = await repairToUnicodeWithFullFonts(bytes.slice().buffer, locals);
                if (repaired.ok && repaired.bytes && !cancelled) {
                  for (const mf of repaired.matchedFullFonts) cacheFullFont(mf.name, mf.bytes);
                  bytes = new Uint8Array(repaired.bytes);
                  doc = await loadEditDocument(bytes.slice().buffer);
                  autoDecodedMsg = repaired.message;
                }
              }
            }
          } catch { /* ถ้าไม่มีสิทธิ์ให้ผู้ใช้กดปุ่มถอดรหัสเองได้ */ }
        }
        if (cancelled) return;
        setVersions([{ bytes, label: autoDecodedMsg ? 'ต้นฉบับ (ถอดรหัสฟอนต์อัตโนมัติ)' : 'ต้นฉบับ' }]);
        setCursor(0);
        setEd(doc);
        setPageIndex(0);
        if (autoDecodedMsg) {
          setReport({
            kind: 'ok',
            title: 'ถอดรหัสข้อความภาษาไทยอัตโนมัติเรียบร้อย',
            details: [autoDecodedMsg, '✓ ภาพหน้าเดิมไม่เปลี่ยนแม้แต่พิกเซลเดียว และพร้อมแก้ไขด้วยฟอนต์เดิมแล้ว'],
          });
        }
      } catch (err: any) {
        if (cancelled) return;
        const msg = String(err?.message || err);
        setLoadError(/encrypt/i.test(msg)
          ? 'ไฟล์นี้ถูกล็อกรหัสผ่าน กรุณาปลดล็อกด้วยเครื่องมือ "ปลดล็อกรหัสผ่าน" ก่อนแก้ไขข้อความ'
          : `เปิดไฟล์เพื่อแก้ไขไม่ได้: ${msg}`);
      }
    })();
    return () => { cancelled = true; };
  }, [file, collectMatchingLocalFonts, cacheFullFont]);

  // เรนเดอร์หน้าและคำนวณกรอบบรรทัด
  useEffect(() => {
    if (!current || !ed) return;
    let cancelled = false;
    let pdf: any = null;
    (async () => {
      try {
        renderTaskRef.current?.cancel?.();
        pdf = await pdfjs.getDocument({ data: (previewBytes ?? current.bytes).slice() }).promise;
        if (cancelled) return;
        const page = await pdf.getPage(pageIndex + 1);
        const vp = page.getViewport({ scale });
        if (!canvasRef.current || cancelled) return;
        const dpr = window.devicePixelRatio || 1;
        // วาดบน canvas นอกจอก่อน แล้วค่อยคัดลอกภาพที่เสร็จแล้วไปที่ canvas จริงในครั้งเดียว
        // (ถ้าวาดลง canvas จริงตรง ๆ การตั้ง width จะล้างหน้าเป็นสีขาวระหว่างรอ → กระพริบทุกครั้งที่พิมพ์)
        const off = document.createElement('canvas');
        off.width = Math.floor(vp.width * dpr);
        off.height = Math.floor(vp.height * dpr);
        const offCtx = off.getContext('2d')!;
        offCtx.setTransform(dpr, 0, 0, dpr, 0, 0);
        const task = page.render({ canvasContext: offCtx, viewport: vp, canvas: off } as any);
        renderTaskRef.current = task;
        await task.promise;
        const canvas = canvasRef.current;
        if (cancelled || !canvas) return;
        if (canvas.width !== off.width || canvas.height !== off.height) {
          canvas.width = off.width;
          canvas.height = off.height;
        }
        canvas.style.width = `${vp.width}px`;
        canvas.style.height = `${vp.height}px`;
        const ctx = canvas.getContext('2d')!;
        ctx.setTransform(1, 0, 0, 1, 0, 0);
        ctx.drawImage(off, 0, 0);
        setPageSize({ w: vp.width, h: vp.height });
        setViewport(vp);
        const lines = ed.pages[pageIndex]?.lines || [];
        setLineRects(lines.map(line => {
          const [x1, y1, x2, y2] = vp.convertToViewportRectangle(line.bbox);
          return { line, x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1) };
        }));
      } catch (err: any) {
        if (err?.name !== 'RenderingCancelledException') console.warn('[PdfTextEditor] render', err);
      } finally {
        pdf?.destroy?.();
      }
    })();
    return () => { cancelled = true; };
  }, [current, ed, pageIndex, scale, previewBytes]);

  // ตัวอย่างสด: ระหว่างพิมพ์ สร้างหน้าที่แก้แล้วจริงด้วยฟอนต์ที่ฝังในไฟล์ แล้วให้ pdf.js วาดแทนหน้าเดิม
  // (ไม่พึ่งการโหลดฟอนต์ของเบราว์เซอร์ ซึ่งใช้ฟอนต์ subset จาก Word/Excel ไม่ได้)
  useEffect(() => {
    if (!editingLine || !current) { setPreviewBytes(null); setPreviewState({ status: 'idle' }); return; }
    if (editValue === editingLine.text) { setPreviewBytes(null); setPreviewState({ status: 'idle' }); return; }
    const seq = ++previewSeq.current;
    // คงสถานะเดิมไว้ระหว่างรอ (ไม่สลับสีขาว↔เขียวทุกครั้งที่กดแป้น ซึ่งดูเหมือนกระพริบ)
    setPreviewState(s => (s.status === 'idle' ? { status: 'working' } : s));
    const timer = setTimeout(async () => {
      try {
        const res = await applyLineEdit(current.bytes.slice().buffer, editingLine.id, editValue, { fullFonts: bundledFonts.current });
        if (seq !== previewSeq.current) return;
        if (res.ok && res.bytes) {
          setPreviewBytes(res.bytes);
          setPreviewState({ status: 'ok' });
        } else if (res.plan.missing?.length) {
          setPreviewBytes(null);
          setPreviewState({ status: 'missing', message: `ฟอนต์ "${res.plan.missingFont?.displayName}" ในไฟล์ไม่มีตัว: ${res.plan.missing.join(' ')}` });
        } else {
          setPreviewBytes(null);
          setPreviewState({ status: 'error', message: res.plan.error });
        }
      } catch (err: any) {
        if (seq === previewSeq.current) setPreviewState({ status: 'error', message: String(err?.message || err) });
      }
    }, 350);
    return () => clearTimeout(timer);
  }, [editValue, editingLine, current]);

  // อ่านช่องฟอร์มของไฟล์ทุกครั้งที่เวอร์ชันเปลี่ยน
  useEffect(() => {
    if (!current) { setFields([]); return; }
    let cancelled = false;
    listFormFields(current.bytes).then(f => { if (!cancelled) setFields(f); }).catch(() => { if (!cancelled) setFields([]); });
    return () => { cancelled = true; };
  }, [current]);

  const slots = useMemo(() => {
    if (!ed) return [];
    try { return detectBlankSlots(ed); } catch { return []; }
  }, [ed]);

  /** เขียนข้อความลงช่องว่าง (บนเส้นจุดไข่ปลา) เป็นเวอร์ชันใหม่ */
  const commitSlot = async (slot: BlankSlot, value: string) => {
    setEditingSlot(null);
    if (!current || !value.trim()) return;
    const sarabun = bundledFonts.current.find(f => /sarabun/i.test(f.name))?.bytes;
    if (!sarabun) { setReport({ kind: 'error', title: 'ยังโหลดฟอนต์ไทยไม่เสร็จ', details: ['ลองอีกครั้งในอีกสักครู่'] }); return; }
    setBusy('กำลังเขียนข้อความลงช่อง...');
    try {
      const out = await writeTextInSlot(current.bytes, slot, value.trim(), sarabun);
      await pushVersion(out, `เติมช่องว่าง: ${value.trim().slice(0, 30)}`);
      setReport({ kind: 'ok', title: 'เขียนข้อความลงช่องแล้ว', details: ['ใช้ฟอนต์ Sarabun (ฝังในไฟล์) วางบนเส้นจุดไข่ปลา — ตัวเลขในช่องแคบชิดขวา', 'แก้ต่อได้: คลิกที่ข้อความนั้นเหมือนบรรทัดอื่น'] });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'เขียนข้อความลงช่องไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  /** เปิดกรอกทั้งชุด: ไฮไลต์ทุกช่องบนหน้า และโฟกัสช่องพิมพ์ที่แผงขวา */
  const boxGroups = useMemo(() => {
    if (!ed) return [];
    try { return detectBoxGroups(ed); } catch { return []; }
  }, [ed]);
  /** ทุกช่องกล่องบนหน้า รวมช่องที่มีเครื่องหมายอยู่แล้ว (ใช้กับเครื่องมือติ๊ก/กากบาท/ลบ) */
  const boxCells = useMemo(() => {
    if (!ed) return [];
    try { return detectBoxCells(ed).slice(); } catch { return []; }
  }, [ed]);

  /** แสดงค่าของชุดตามรูปแบบกล่อง เช่น 0-1055-65123-45-6 (ช่องว่าง = _) */
  const formatGroup = (pattern: number[], chars: string[]) => {
    let i = 0;
    return pattern.map(n => { const s = Array.from({ length: n }, (_, k) => chars[i + k] || '_').join(''); i += n; return s; }).join('-');
  };

  /** เปิดกรอก/แก้ทั้งชุด: ไฮไลต์ทุกช่องบนหน้า และโฟกัสช่องพิมพ์ที่แผงขวา (ใส่ค่าเดิมไว้ให้) */
  const openGroup = (groupId: string, cellIndex = 0) => {
    const g = boxGroups.find(x => x.id === groupId);
    if (!g) return;
    setEditingLine(null); setEditingField(null); setEditingSlot(null);
    setEditingGroup(g);
    // ใส่ค่าเดิมไว้ (ช่องว่างเป็น _) — พิมพ์ในช่องบนหน้าได้เลย เริ่มที่ช่องที่คลิก
    const existing = g.cells.map(c => c.existing?.char ?? '');
    setGroupValue(existing.some(Boolean) ? formatGroup(g.pattern, existing) : '');
    setGroupCaret(cellIndex);
    // โฟกัสช่องพิมพ์บนหน้า (ไม่ใช่แถบค้นหาหรือแผงขวา) — ตัวที่พิมพ์ลงกล่องที่เลือกทันที
    requestAnimationFrame(() => pageGroupInputRef.current?.focus());
  };

  /** แก้ค่าทั้งชุดจากอาร์เรย์ตัวต่อช่อง ('' = ช่องว่าง) */
  const setGroupCells = (g: BoxGroup, cells: string[]) => setGroupValue(formatGroup(g.pattern, cells));

  /** พิมพ์ในกล่องบนหน้า: ทับช่องปัจจุบันแล้วไปช่องถัดไป, Backspace ลบช่องก่อนหน้า, ลูกศรเลื่อนช่อง */
  const onPageGroupKey = (e: React.KeyboardEvent<HTMLInputElement>) => {
    const g = editingGroup;
    if (!g) return;
    const n = g.cells.length;
    const arr = g.cells.map((_, i) => groupChars[i] ?? '');
    const caret = Math.min(groupCaret, n - 1);
    if (e.key === 'Enter') { e.preventDefault(); commitGroup(); return; }
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); setEditingGroup(null); return; }
    if (e.key === 'ArrowLeft') { e.preventDefault(); setGroupCaret(Math.max(0, caret - 1)); return; }
    if (e.key === 'ArrowRight' || e.key === 'Tab') { e.preventDefault(); setGroupCaret(Math.min(n - 1, caret + 1)); return; }
    if (e.key === 'Home') { e.preventDefault(); setGroupCaret(0); return; }
    if (e.key === 'End') { e.preventDefault(); setGroupCaret(n - 1); return; }
    if (e.key === 'Backspace') {
      e.preventDefault();
      // ช่องปัจจุบันมีตัวอยู่ → ลบช่องนี้; ว่างอยู่แล้ว → ถอยไปลบช่องก่อนหน้า
      const at = arr[caret] ? caret : Math.max(0, caret - 1);
      arr[at] = ''; setGroupCells(g, arr); setGroupCaret(at);
      return;
    }
    if (e.key === 'Delete') { e.preventDefault(); arr[caret] = ''; setGroupCells(g, arr); return; }
    if (e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey && e.key !== ' ' && e.key !== '-') {
      e.preventDefault();
      arr[caret] = e.key; setGroupCells(g, arr); setGroupCaret(Math.min(n - 1, caret + 1));
    }
  };
  /** วางตัวเลขทั้งชุด (Ctrl+V) เริ่มที่ช่องปัจจุบัน */
  const onPageGroupPaste = (e: React.ClipboardEvent<HTMLInputElement>) => {
    const g = editingGroup;
    if (!g) return;
    e.preventDefault();
    const chars = [...e.clipboardData.getData('text').replace(/[\s-]/g, '')];
    const arr = g.cells.map((_, i) => groupChars[i] ?? '');
    let i = groupCaret;
    for (const ch of chars) { if (i >= arr.length) break; arr[i++] = ch; }
    setGroupCells(g, arr); setGroupCaret(Math.min(arr.length - 1, i));
  };

  /** ตัวของแต่ละช่องจากที่พิมพ์ — ช่องพิมพ์คือ "ค่าทั้งชุดที่ต้องการ": '_' หรือไม่มี = ช่องว่าง (ตัวเดิมจะถูกลบ) */
  const groupChars = useMemo(() => [...groupValue.replace(/[\s-]/g, '')].map(c => (c === '_' ? '' : c)), [groupValue]);
  const groupChanged = (g: BoxGroup) => g.cells.some((c, i) => (groupChars[i] ?? '') !== (c.existing?.char ?? ''));

  const commitGroup = async () => {
    const g = editingGroup;
    setEditingGroup(null);
    if (!g || !current) return;
    if (!groupChanged(g)) return;
    const sarabun = bundledFonts.current.find(f => /sarabun/i.test(f.name))?.bytes;
    if (!sarabun) { setReport({ kind: 'error', title: 'ยังโหลดฟอนต์ไทยไม่เสร็จ', details: ['ลองอีกครั้งในอีกสักครู่'] }); return; }
    setBusy('กำลังกรอกทั้งชุด...');
    try {
      const res = await fillBoxGroup(current.bytes, g.id, g.cells.map((_, i) => groupChars[i] ?? ''), sarabun, { fullFonts: bundledFonts.current });
      const shown = formatGroup(g.pattern, g.cells.map((_, i) => groupChars[i] ?? ''));
      await pushVersion(res.bytes, `กรอกทั้งชุด: ${shown}`);
      const filled = g.cells.filter((_, i) => groupChars[i]).length;
      setReport({
        kind: res.failed.length ? 'warn' : filled === g.cells.length ? 'ok' : 'warn',
        title: `บันทึกชุดช่องแล้ว: ${shown}`,
        details: [
          `เปลี่ยน ${res.changed} ช่อง — ตัวเดิมแก้ในที่ด้วยฟอนต์/ตำแหน่งเดิม, ช่องว่างเขียนใหม่กึ่งกลางช่อง`,
          ...(filled < g.cells.length ? [`⚠ ยังว่าง ${g.cells.length - filled} ช่อง`] : []),
          ...res.failed.map(f => `⚠ แก้ไม่ได้: ${f}`),
        ],
      });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'บันทึกชุดช่องไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  /**
   * คลิกบนหน้าขณะเลือกเครื่องมือติ๊กถูก/กากบาท: ถ้าคลิกในช่องเล็ก (ช่องติ๊ก/กล่องตัวเลข) ใส่เครื่องหมายพอดีช่อง
   * ไม่งั้นใส่ขนาด 10 pt ตรงจุดที่คลิก
   */
  const placeMark = async (clientX: number, clientY: number, host: HTMLElement) => {
    if (!markTool || !current || !viewport || busy) return;
    const box = host.getBoundingClientRect();
    const [px, py] = viewport.convertToPdfPoint(clientX - box.left, clientY - box.top);
    const small = (r: [number, number, number, number]) => r[2] - r[0] <= 40 && r[3] - r[1] <= 40;
    const inside = (r: [number, number, number, number]) => px >= r[0] - 1 && px <= r[2] + 1 && py >= r[1] - 1 && py <= r[3] + 1;
    const candidates: [number, number, number, number][] = [
      ...slots.filter(s => s.pageIndex === pageIndex).map(s => s.rect),
      ...boxGroups.filter(g => g.pageIndex === pageIndex).flatMap(g => g.cells.map(c => c.slot.rect)),
      ...boxCells.filter(c => c.pageIndex === pageIndex).map(c => c.rect), // รวมช่องที่มีเครื่องหมายอยู่แล้ว
      ...fields.filter(f => f.pageIndex === pageIndex && f.type === 'checkbox').map(f => f.rect),
    ].filter(r => small(r) && inside(r));
    if (markTool === 'erase') {
      // ลบ: ในช่องที่คลิก หรือพื้นที่ 14 pt รอบจุดที่คลิก (ครอบเครื่องหมาย 10 pt ที่วางเอง)
      const rect: [number, number, number, number] = candidates[0] ?? [px - 7, py - 7, px + 7, py + 7];
      setBusy('กำลังลบเครื่องหมาย...');
      try {
        const res = await eraseInBox(current.bytes, pageIndex, rect);
        if (!res.shapes && !res.chars) { setReport({ kind: 'warn', title: 'ไม่พบเครื่องหมายตรงนี้', details: ['คลิกในช่องที่มีเครื่องหมาย (✓ ✕) หรือตัวอักษรที่ต้องการลบ'] }); return; }
        await pushVersion(res.bytes, `ลบเครื่องหมาย หน้า ${pageIndex + 1}`);
        setReport({ kind: 'ok', title: 'ลบเครื่องหมายแล้ว', details: [`ลบรูปที่วาด ${res.shapes} ชิ้น${res.chars ? `, ตัวอักษร ${res.chars} ตัว` : ''} — ขอบช่องคงเดิม`, 'ย้อนกลับได้ด้วยปุ่ม Undo'] });
      } catch (err: any) {
        setReport({ kind: 'error', title: 'ลบเครื่องหมายไม่สำเร็จ', details: [String(err?.message || err)] });
      } finally { setBusy(null); }
      return;
    }
    const rect: [number, number, number, number] = candidates[0] ?? [px - 5, py - 5, px + 5, py + 5];
    setBusy(markTool === 'check' ? 'กำลังติ๊กถูก...' : 'กำลังกากบาท...');
    try {
      const out = await drawMark(current.bytes, pageIndex, rect, markTool);
      await pushVersion(out, `${markTool === 'check' ? 'ติ๊กถูก' : 'กากบาท'} หน้า ${pageIndex + 1}`);
      setReport({ kind: 'ok', title: markTool === 'check' ? 'ติ๊กถูกแล้ว' : 'กากบาทแล้ว', details: [candidates[0] ? 'วางกึ่งกลางช่องพอดี' : 'วางตรงจุดที่คลิก (ขนาด 10 pt)', 'ย้อนกลับได้ด้วยปุ่ม Undo'] });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'ใส่เครื่องหมายไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  /** บันทึกค่าในช่องฟอร์ม (ข้อความหรือติ๊ก) เป็นเวอร์ชันใหม่ — ย้อนกลับได้ */
  const commitField = async (field: FormFieldBox, value: string | boolean) => {
    setEditingField(null);
    if (!current) return;
    if (field.type === 'text' ? value === field.value : value === field.checked) return;
    setBusy('กำลังกรอกช่อง...');
    try {
      const sarabun = bundledFonts.current.find(f => /sarabun/i.test(f.name))?.bytes;
      const out = await fillFormFields(current.bytes, { [field.name]: value }, sarabun);
      await pushVersion(out, field.type === 'text' ? `กรอกช่อง "${field.name}": ${String(value).slice(0, 30)}` : `${value ? 'ติ๊ก' : 'เอาติ๊กออก'} "${field.name}"`);
      setReport({ kind: 'ok', title: `กรอกช่อง "${field.name}" แล้ว`, details: ['✓ ช่องยังเป็นช่องฟอร์มเหมือนเดิม (เปิดในโปรแกรมอื่นแก้ต่อได้)', 'ข้อความไทยใช้ฟอนต์ Sarabun ที่ฝังในไฟล์ — แสดงและพิมพ์ได้ทุกโปรแกรม'] });
    } catch (err: any) {
      setReport({ kind: 'error', title: `กรอกช่อง "${field.name}" ไม่สำเร็จ`, details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  const pushVersion = useCallback(async (bytes: Uint8Array, label: string) => {
    const doc = await loadEditDocument(bytes.slice().buffer);
    setVersions(v => [...v.slice(0, cursor + 1), { bytes, label }]);
    setCursor(c => c + 1);
    setEd(doc);
    return doc;
  }, [cursor]);

  const goTo = async (idx: number) => {
    if (idx < 0 || idx >= versions.length) return;
    setBusy('กำลังโหลด...');
    try {
      setEd(await loadEditDocument(versions[idx].bytes.slice().buffer));
      setCursor(idx);
      setEditingLine(null);
      setReport(null);
    } finally { setBusy(null); }
  };

  /** แก้ 1 บรรทัด + ตรวจผล */
  const commitLineEdit = async (line: TextLine, newText: string) => {
    if (!current || newText === line.text) { setEditingLine(null); return; }
    setBusy('กำลังแก้ไขและตรวจผล...');
    setMissingFont(null);
    try {
      const res = await applyLineEdit(current.bytes.slice().buffer, line.id, newText, { fullFonts: bundledFonts.current });
      if (!res.ok || !res.bytes) {
        if (res.plan.missing?.length && res.plan.missingFont) {
          setMissingFont({ font: res.plan.missingFont, chars: res.plan.missing });
          setReport({ kind: 'error', title: 'ยังไม่ได้แก้ไข — ฟอนต์ที่ฝังในไฟล์ไม่มีตัวอักษรที่พิมพ์', details: [res.plan.error || '', 'ระบบไม่เปลี่ยนไปใช้ฟอนต์อื่นเอง เพื่อไม่ให้รูปตัวอักษรต่างจากเดิม — เลือกฟอนต์ฉบับเต็มของฟอนต์เดียวกันด้านขวาเพื่อเติมตัวอักษร'] });
        } else {
          setReport({ kind: 'error', title: 'แก้ไขไม่สำเร็จ', details: [res.plan.error || 'ไม่ทราบสาเหตุ'] });
        }
        return;
      }
      // ตรวจชั้นที่ 1: ถอดข้อความกลับจากไฟล์ใหม่
      const after = await loadEditDocument(res.bytes.slice().buffer);
      const readBack = after.pages[line.pageIndex].lines.find(l => Math.abs(l.bbox[1] - line.bbox[1]) < 1.5 && Math.abs(l.bbox[0] - line.bbox[0]) < 1.5);
      const textOk = readBack?.text === newText;
      // ตรวจชั้นที่ 2: ภาพส่วนอื่นของหน้าต้องไม่เปลี่ยน
      const visual = await visualCheckEdit(pdfjs, current.bytes, res.bytes, line.pageIndex, line.bbox);
      await pushVersion(res.bytes, `แก้บรรทัด: "${newText.slice(0, 30)}"`);
      setEditingLine(null);
      const details = [
        textOk ? '✓ ถอดข้อความจากไฟล์ใหม่ได้ตรงกับที่พิมพ์ (คัดลอก/ค้นหาได้ถูกต้อง)' : `⚠ ถอดข้อความกลับได้: "${readBack?.text ?? '-'}"`,
        visual.ok ? '✓ ส่วนอื่นของหน้าไม่เปลี่ยนแม้แต่พิกเซลเดียว' : `⚠ มีพิกเซลนอกบรรทัดที่แก้เปลี่ยน ${visual.changedPixelsOutside.toLocaleString()} จุด — ตรวจดูหน้าอีกครั้ง หรือกดย้อนกลับ`,
        `ใช้ฟอนต์เดิม: ${line.fontNames.join(', ')}`,
        ...(res.addedFont ? [`ตัวอักษรที่ฟอนต์ในไฟล์ไม่มี ใช้ "${res.addedFont}" ฉบับเต็ม (ตรวจแล้วว่าเป็นฟอนต์ตัวเดียวกันทุก glyph) — ไฟล์ใหญ่ขึ้นเล็กน้อย`] : []),
        res.plan.widthDelta && Math.abs(res.plan.widthDelta) > 0.01 ? `ข้อความที่เหลือในบรรทัดเลื่อนตาม ${res.plan.widthDelta > 0 ? '+' : ''}${res.plan.widthDelta.toFixed(1)} หน่วย` : 'ความกว้างบรรทัดเท่าเดิม',
      ];
      setReport({ kind: textOk && visual.ok ? 'ok' : 'warn', title: textOk && visual.ok ? 'แก้ไขสำเร็จ และผ่านการตรวจ' : 'แก้ไขแล้ว แต่มีจุดที่ควรตรวจ', details });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'แก้ไขไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  // ---------------- ค้นหาและแทนที่ (แถบแบบ VS Code: Ctrl+F) ----------------
  /** ตำแหน่งที่พบคำในข้อความ (ไม่ซ้อนกัน) */
  const findIn = (text: string, q: string, cs: boolean): number[] => {
    if (!q) return [];
    const hay = cs ? text : text.toLowerCase();
    const needle = cs ? q : q.toLowerCase();
    const out: number[] = [];
    for (let i = hay.indexOf(needle); i >= 0; i = hay.indexOf(needle, i + needle.length)) out.push(i);
    return out;
  };
  const replaceIn = (text: string, q: string, rep: string, cs: boolean, only?: number) => {
    const idx = findIn(text, q, cs);
    let out = '', last = 0;
    idx.forEach((i, k) => { if (only !== undefined && k !== only) return; out += text.slice(last, i) + rep; last = i + q.length; });
    return out + text.slice(last);
  };

  /** ทุกจุดที่พบในเอกสาร พร้อมกรอบบนหน้า (รวมกรอบของ glyph ที่อยู่ในช่วงคำ) */
  /** ค่าในชุดกล่องตัวเลข (1 ตัวต่อช่อง, ช่องว่าง = '\u0000') — ใช้ค้นหาแบบไม่สนขีด/ช่องว่าง */
  const groupString = (g: BoxGroup) => g.cells.map(c => c.existing?.char || '\u0000').join('');
  /** แทนที่ช่วงช่อง [start, start+len) ด้วยตัวใหม่ ความยาวชุดคงเดิม (ตัดส่วนเกิน / เติมช่องว่าง) */
  const replaceCells = (cells: string[], start: number, len: number, rep: string) => {
    const rc = [...rep.replace(/[\s-]/g, '')];
    const arr = [...cells.slice(0, start), ...rc, ...cells.slice(start + len)];
    return Array.from({ length: cells.length }, (_, i) => arr[i] ?? '');
  };

  const matches = useMemo(() => {
    if (!ed || !findQuery) return [];
    const out: FindMatch[] = [];
    // ชุดกล่องตัวเลข: เทียบเฉพาะตัวอักษร ไม่สนขีด/ช่องว่าง (เลขประจำตัวผู้เสียภาษีเขียนเป็นช่องละตัว ขีดเป็นเส้นวาด)
    const nq = findQuery.replace(/[\s-]/g, '');
    const groupsHere = boxGroups;
    const inGroupCell = (x: number, y: number, p: number) =>
      groupsHere.some(g => g.pageIndex === p && g.cells.some(c => x >= c.slot.rect[0] - 1 && x <= c.slot.rect[2] + 1 && y >= c.slot.rect[1] - 3 && y <= c.slot.rect[3] + 1));
    for (const pg of ed.pages) for (const line of pg.lines) {
      const idx = findIn(line.text, findQuery, matchCase);
      if (!idx.length) continue;
      const starts: number[] = []; let pos = 0;
      for (const g of line.glyphs) { starts.push(pos); pos += g.uni.length; }
      idx.forEach((i, nth) => {
        const gs = line.glyphs.filter((g, gi) => starts[gi] < i + findQuery.length && starts[gi] + Math.max(1, g.uni.length) > i);
        if (!gs.length) return;
        // ตัวอักษรที่อยู่ในกล่องตัวเลข นับในการค้นหาชุดกล่องแทน (ไม่นับซ้ำ)
        if (gs.every(g => g.virtual || inGroupCell((g.bbox[0] + g.bbox[2]) / 2, g.origin[1], pg.pageIndex))) return;
        out.push({ kind: 'line', pageIndex: pg.pageIndex, line, nth, bbox: [Math.min(...gs.map(g => g.bbox[0])), Math.min(...gs.map(g => g.bbox[1])), Math.max(...gs.map(g => g.bbox[2])), Math.max(...gs.map(g => g.bbox[3]))] });
      });
    }
    if (nq) for (const g of groupsHere) {
      for (const start of findIn(groupString(g), nq, matchCase)) {
        const cs = g.cells.slice(start, start + nq.length).map(c => c.slot.rect);
        out.push({ kind: 'group', pageIndex: g.pageIndex, group: g, start, len: nq.length, bbox: [Math.min(...cs.map(r => r[0])), Math.min(...cs.map(r => r[1])), Math.max(...cs.map(r => r[2])), Math.max(...cs.map(r => r[3]))] });
      }
    }
    // เรียงตามหน้า แล้วบนลงล่าง ซ้ายไปขวา
    return out.sort((a, b) => a.pageIndex - b.pageIndex || b.bbox[3] - a.bbox[3] || a.bbox[0] - b.bbox[0]);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [ed, findQuery, matchCase, boxGroups]);

  const activeMatch = matches.length ? matches[Math.min(findIndex, matches.length - 1)] : null;

  const goToMatch = (i: number) => {
    if (!matches.length) return;
    const n = ((i % matches.length) + matches.length) % matches.length;
    setFindIndex(n);
    if (matches[n].pageIndex !== pageIndex) setPageIndex(matches[n].pageIndex);
    setTimeout(() => document.querySelector('[data-testid="find-active"]')?.scrollIntoView({ block: 'center', behavior: 'smooth' }), 120);
  };

  // Ctrl+F เปิดแถบค้นหา
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        setFindOpen(true);
        requestAnimationFrame(() => { findInputRef.current?.focus(); findInputRef.current?.select(); });
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, []);

  /** แทนที่เฉพาะจุดที่เลือกอยู่ */
  const replaceCurrent = async () => {
    if (!current || !activeMatch) return;
    const m = activeMatch;
    if (m.kind === 'group') {
      const sarabun = bundledFonts.current.find(f => /sarabun/i.test(f.name))?.bytes;
      if (!sarabun) return;
      setBusy('กำลังแทนที่...');
      try {
        const cells = m.group.cells.map(c => c.existing?.char ?? '');
        const arr = replaceCells(cells, m.start, m.len, replaceWith);
        const res = await fillBoxGroup(current.bytes, m.group.id, arr, sarabun, { fullFonts: bundledFonts.current });
        await pushVersion(res.bytes, `แทนที่ในชุดช่อง "${findQuery}" → "${replaceWith}"`);
        setReport({ kind: res.failed.length ? 'warn' : 'ok', title: `แทนที่ในชุดช่องแล้ว: ${formatGroup(m.group.pattern, arr)}`, details: res.failed.map(f => `⚠ แก้ไม่ได้: ${f}`) });
      } catch (err: any) {
        setReport({ kind: 'error', title: 'แทนที่ไม่สำเร็จ', details: [String(err?.message || err)] });
      } finally { setBusy(null); }
      return;
    }
    if (!m.line.editable) { setReport({ kind: 'error', title: 'จุดนี้แก้ไขไม่ได้', details: [m.line.reason || ''] }); return; }
    setBusy('กำลังแทนที่...');
    setMissingFont(null);
    try {
      const res = await applyLineEdit(current.bytes.slice().buffer, m.line.id, replaceIn(m.line.text, findQuery, replaceWith, matchCase, m.nth), { fullFonts: bundledFonts.current });
      if (!res.ok || !res.bytes) {
        if (res.plan.missingFont && res.plan.missing) setMissingFont({ font: res.plan.missingFont, chars: res.plan.missing });
        setReport({ kind: 'error', title: 'แทนที่จุดนี้ไม่ได้', details: [res.plan.error || ''] });
        return;
      }
      await pushVersion(res.bytes, `แทนที่ 1 จุด "${findQuery}" → "${replaceWith}"`);
      setReport({ kind: 'ok', title: `แทนที่ 1 จุดแล้ว (หน้า ${m.pageIndex + 1})`, details: [`"${findQuery}" → "${replaceWith}" ด้วยฟอนต์เดิม`] });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'แทนที่ไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  /** ค้นหาและแทนที่ทุกจุด — ถ้าจุดใดทำไม่ได้ ยกเลิกทั้งชุด (atomic) */
  const replaceAll = async () => {
    if (!current || !ed || !findQuery) return;
    setBusy('กำลังค้นหาและแทนที่...');
    setMissingFont(null);
    try {
      let bytes = current.bytes;
      let doc = ed;
      const lineIds = new Set(matches.filter(m => m.kind === 'line').map(m => (m as LineMatch).line.id));
      const has = (l: TextLine) => findIn(l.text, findQuery, matchCase).length > 0;
      const targets = doc.pages.flatMap(p => p.lines).filter(l => lineIds.has(l.id) && l.editable);
      const locked = doc.pages.flatMap(p => p.lines).filter(l => lineIds.has(l.id) && !l.editable).length;
      const groupHits = matches.filter(m => m.kind === 'group').length;
      if (!targets.length && !groupHits) { setReport({ kind: 'warn', title: `ไม่พบ "${findQuery}" ในข้อความที่แก้ไขได้`, details: [] }); return; }
      let count = 0;
      for (const t of targets) {
        const line = doc.pages[t.pageIndex].lines.find(l => l.unit === t.unit && Math.abs(l.bbox[1] - t.bbox[1]) < 1.5 && Math.abs(l.bbox[0] - t.bbox[0]) < 1.5 && has(l));
        if (!line) continue;
        const res = await applyLineEdit(bytes.slice().buffer, line.id, replaceIn(line.text, findQuery, replaceWith, matchCase), { fullFonts: bundledFonts.current });
        if (!res.ok || !res.bytes) {
          if (res.plan.missingFont && res.plan.missing) setMissingFont({ font: res.plan.missingFont, chars: res.plan.missing });
          setReport({ kind: 'error', title: 'ยกเลิกทั้งชุด — มีจุดที่แทนที่ไม่ได้ (ไม่มีจุดใดถูกเปลี่ยน)', details: [`หน้า ${t.pageIndex + 1}: "${t.text.slice(0, 50)}"`, res.plan.error || ''] });
          return;
        }
        count += findIn(line.text, findQuery, matchCase).length;
        bytes = res.bytes;
        doc = await loadEditDocument(bytes.slice().buffer);
      }
      // ชุดกล่องตัวเลข: แทนที่ทุกจุดในแต่ละชุด (จากท้ายไปหน้า ตำแหน่งช่องจะไม่เลื่อน)
      const nq = findQuery.replace(/[\s-]/g, '');
      const sarabun = bundledFonts.current.find(f => /sarabun/i.test(f.name))?.bytes;
      let groupsChanged = 0;
      if (nq && sarabun && groupHits) {
        for (const g of detectBoxGroups(doc)) {
          const hits = findIn(groupString(g), nq, matchCase);
          if (!hits.length) continue;
          let arr = g.cells.map(c => c.existing?.char ?? '');
          for (const s of [...hits].reverse()) arr = replaceCells(arr, s, nq.length, replaceWith);
          const res = await fillBoxGroup(bytes, g.id, arr, sarabun, { fullFonts: bundledFonts.current });
          bytes = res.bytes;
          count += hits.length;
          groupsChanged++;
          doc = await loadEditDocument(bytes.slice().buffer);
        }
      }
      await pushVersion(bytes, `แทนที่ "${findQuery}" → "${replaceWith}"`);
      const remaining = doc.pages.flatMap(p => p.lines).filter(l => l.editable && findIn(l.text, findQuery, matchCase).length).length;
      setReport({
        kind: remaining || locked ? 'warn' : 'ok', title: `แทนที่แล้ว ${count} จุด${targets.length ? ` ใน ${targets.length} บรรทัด` : ''}${groupsChanged ? ` (ชุดช่องตัวเลข ${groupsChanged} ชุด)` : ''}`,
        details: [
          remaining ? `⚠ ยังพบคำเดิมอีก ${remaining} บรรทัด` : '✓ ตรวจซ้ำแล้ว ไม่พบคำเดิมเหลือในข้อความที่แก้ไขได้',
          ...(locked ? [`⚠ ข้ามบรรทัดที่แก้ไขไม่ได้ ${locked} บรรทัด`] : []),
          'ไม่รวมข้อความใน metadata / bookmark / ช่องฟอร์ม / ไฟล์แนบ',
        ],
      });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'แทนที่ไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  /** ติดตั้งฟอนต์ฉบับเต็ม หรือถอดรหัส ToUnicode จากเส้นขอบ glyph (รองรับ subset ที่เรียง GID ใหม่ / CIDToGIDMap) */
  const useFullFont = async (font: PdfFontInfo, fontBytes: Uint8Array, sourceName: string) => {
    if (!current) return;
    setBusy('กำลังตรวจว่าเป็นฟอนต์เดียวกัน...');
    try {
      const res = await installFullFont(current.bytes.slice().buffer, font.id, fontBytes);
      if (res.ok && res.bytes) {
        cacheFullFont(sourceName, fontBytes);
        const visual = await visualCheckEdit(pdfjs, current.bytes, res.bytes, pageIndex, [0, 0, 0, 0]);
        const newDoc = await pushVersion(res.bytes, `เติมฟอนต์ฉบับเต็ม: ${font.displayName}`);
        if (editingLine) {
          const refreshed = newDoc.pages[editingLine.pageIndex]?.lines.find(l => l.id === editingLine.id);
          if (refreshed) { setEditingLine(refreshed); setEditValue(refreshed.text); }
        }
        setMissingFont(null);
        setReport({
          kind: visual.ok ? 'ok' : 'warn',
          title: `ใช้ฟอนต์ฉบับเต็ม "${sourceName}" แล้ว — พิมพ์ตัวอักษรที่ไม่มีเดิมได้`,
          details: [res.report.message, visual.ok ? '✓ หน้าที่แสดงอยู่เหมือนเดิมทุกพิกเซล' : `⚠ หน้าที่แสดงเปลี่ยน ${visual.changedPixelsOutside} พิกเซล — ตรวจดูอีกครั้ง`, 'ขนาดไฟล์จะใหญ่ขึ้นเพราะฝังฟอนต์ทั้งชุด'],
        });
        return;
      }
      // ถ้า GID ใน subset ถูกเรียงใหม่ (หรือใช้ CIDToGIDMap แบบตาราง) ให้ลองเทียบจากเส้นขอบจริงเพื่อถอด ToUnicode + เก็บเป็นฟอนต์คู่
      const repaired = await repairToUnicodeWithFullFonts(current.bytes.slice().buffer, [{ name: sourceName, bytes: fontBytes }]);
      if (repaired.ok && repaired.bytes) {
        cacheFullFont(sourceName, fontBytes);
        const newDoc = await pushVersion(repaired.bytes, `ถอดรหัสข้อความด้วยฟอนต์: ${sourceName}`);
        if (editingLine) {
          const refreshed = newDoc.pages[editingLine.pageIndex]?.lines.find(l => l.id === editingLine.id);
          if (refreshed) { setEditingLine(refreshed); setEditValue(refreshed.text); }
        }
        setMissingFont(null);
        setReport({
          kind: 'ok',
          title: `ถอดรหัสข้อความด้วย "${sourceName}" สำเร็จ`,
          details: [repaired.message, '✓ เก็บฟอนต์ฉบับเต็มไว้เป็นฟอนต์คู่แล้ว — พิมพ์ตัวอักษรไทยเพิ่มได้ทันทีโดยไม่เปลี่ยนภาพส่วนอื่น'],
        });
        return;
      }
      setReport({ kind: 'error', title: `ไม่ใช้ฟอนต์ "${sourceName}"`, details: [res.report.message] });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'ใช้ฟอนต์ไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally { setBusy(null); }
  };

  /** ถอดรหัสตัวอักษรที่เพี้ยน (U+FFFD) ทั้งไฟล์จากฟอนต์ที่ติดตั้งในเครื่องอัตโนมัติ (เช่น AngsanaNew, Tahoma, CordiaNew) */
  const recoverUnknownFromLocalFonts = async () => {
    if (!current || !ed) return;
    setBusy('กำลังค้นหาฟอนต์ในเครื่องเพื่อถอดรหัสข้อความ...');
    try {
      const targetFonts = ed.unknownFontIds
        .map(id => ed.fonts.get(id))
        .filter((f): f is PdfFontInfo => !!f);
      const candidates = await collectMatchingLocalFonts(targetFonts.length ? targetFonts : [...ed.fonts.values()]);
      if (!candidates.length) {
        const names = [...new Set(targetFonts.map(f => f.displayName))].join(', ') || 'ของเอกสาร';
        setReport({
          kind: 'warn',
          title: `ไม่พบฟอนต์ "${names}" ในเครื่องนี้`,
          details: ['กดปุ่ม "เลือกไฟล์ฟอนต์ (.ttf)" เพื่อระบุไฟล์ฟอนต์ต้นฉบับ หรือกด "อ่านบรรทัดนี้ด้วย OCR" เพื่ออ่านข้อความจากภาพบนหน้า'],
        });
        return;
      }
      const repaired = await repairToUnicodeWithFullFonts(current.bytes.slice().buffer, candidates);
      if (!repaired.ok || !repaired.bytes) {
        setReport({
          kind: 'warn',
          title: 'ฟอนต์ในเครื่องไม่ตรงกับรุ่นที่ฝังใน PDF',
          details: [repaired.message, 'ลองกด "เลือกไฟล์ฟอนต์ (.ttf)" รุ่นเดียวกับเอกสาร หรือใช้ปุ่ม "อ่านบรรทัดนี้ด้วย OCR"'],
        });
        return;
      }
      for (const mf of repaired.matchedFullFonts) cacheFullFont(mf.name, mf.bytes);
      const newDoc = await pushVersion(repaired.bytes, `ถอดรหัสข้อความ (${repaired.matchedFontNames.join(', ')})`);
      if (editingLine) {
        const refreshed = newDoc.pages[editingLine.pageIndex]?.lines.find(l => l.id === editingLine.id);
        if (refreshed) { setEditingLine(refreshed); setEditValue(refreshed.text); }
      }
      setReport({
        kind: repaired.remainingUnknown === 0 ? 'ok' : 'warn',
        title: repaired.remainingUnknown === 0 ? 'ถอดรหัสข้อความภาษาไทยครบทุกตัวแล้ว' : 'ถอดรหัสข้อความเพิ่มแล้ว',
        details: [repaired.message, '✓ ภาพส่วนอื่นของหน้าไม่เปลี่ยนแม้แต่พิกเซลเดียว และพร้อมแก้ไขได้ทันที'],
      });
    } catch (err: any) {
      setReport({
        kind: 'error',
        title: 'อ่านฟอนต์ในเครื่องไม่ได้',
        details: [String(err?.message || err), 'เบราว์เซอร์อาจไม่อนุญาตสิทธิ์ Local Fonts — ใช้ปุ่ม "เลือกไฟล์ฟอนต์ (.ttf)" หรือ "อ่านบรรทัดนี้ด้วย OCR" แทนได้'],
      });
    } finally { setBusy(null); }
  };

  /** อ่านบรรทัดที่กำลังแก้ไขจากภาพที่เรนเดอร์จริงด้วย Tesseract OCR (tha+eng) เมื่อไฟล์ต้นฉบับไม่บอกความหมายตัวอักษร */
  const ocrEditingLine = async () => {
    if (!current || !editingLine) return;
    setBusy('กำลังอ่านข้อความบรรทัดนี้ด้วย OCR...');
    let pdf: any = null;
    let worker: any = null;
    try {
      pdf = await pdfjs.getDocument({ data: current.bytes.slice() }).promise;
      const page = await pdf.getPage(editingLine.pageIndex + 1);
      const renderScale = 3.5;
      const vp = page.getViewport({ scale: renderScale });
      const [rx1, ry1, rx2, ry2] = vp.convertToViewportRectangle(editingLine.bbox);
      const padX = Math.max(16, Math.round((Math.abs(ry2 - ry1)) * 0.6));
      const padY = Math.max(12, Math.round((Math.abs(ry2 - ry1)) * 0.45));
      const sx = Math.max(0, Math.floor(Math.min(rx1, rx2) - padX));
      const sy = Math.max(0, Math.floor(Math.min(ry1, ry2) - padY));
      const sw = Math.min(Math.ceil(vp.width) - sx, Math.ceil(Math.abs(rx2 - rx1) + padX * 2));
      const sh = Math.min(Math.ceil(vp.height) - sy, Math.ceil(Math.abs(ry2 - ry1) + padY * 2));
      const fullCanvas = document.createElement('canvas');
      fullCanvas.width = Math.ceil(vp.width);
      fullCanvas.height = Math.ceil(vp.height);
      const fctx = fullCanvas.getContext('2d')!;
      fctx.fillStyle = '#ffffff';
      fctx.fillRect(0, 0, fullCanvas.width, fullCanvas.height);
      await page.render({ canvasContext: fctx, viewport: vp, canvas: fullCanvas } as any).promise;
      const crop = document.createElement('canvas');
      crop.width = Math.max(1, sw);
      crop.height = Math.max(1, sh);
      const cctx = crop.getContext('2d')!;
      cctx.fillStyle = '#ffffff';
      cctx.fillRect(0, 0, crop.width, crop.height);
      cctx.drawImage(fullCanvas, sx, sy, sw, sh, 0, 0, sw, sh);

      const tesseractMod: any = await import('tesseract.js');
      const createWorker = tesseractMod.createWorker || tesseractMod.default?.createWorker;
      if (!createWorker) throw new Error('ไม่พบเครื่องมือ OCR');
      worker = await createWorker('tha+eng', 1, {
        workerPath: '/tesseract/worker.min.js',
        corePath: '/tesseract/',
        errorHandler: () => {},
      });
      const ret = await worker.recognize(crop);
      const rawText = String(ret?.data?.text || '')
        .replace(/[\r\n]+/g, ' ')
        .replace(/([ก-๛])\s+([ก-๛])/g, '$1$2')
        .replace(/\s+/g, ' ')
        .trim();
      if (!rawText) {
        setReport({ kind: 'warn', title: 'OCR อ่านข้อความบรรทัดนี้ไม่ชัด', details: ['ลองพิมพ์ข้อความใหม่ด้วยตนเอง หรือกด "ถอดรหัสจากฟอนต์ในเครื่อง"'] });
        return;
      }
      setEditValue(rawText);
      markTyping();
      setReport({
        kind: 'ok',
        title: 'อ่านบรรทัดนี้ด้วย OCR แล้ว',
        details: [`ข้อความที่อ่านได้: "${rawText}" — ตรวจสอบความถูกต้องแล้วกดบันทึก (Enter) ได้เลย`],
      });
    } catch (err: any) {
      setReport({ kind: 'error', title: 'อ่านด้วย OCR ไม่สำเร็จ', details: [String(err?.message || err)] });
    } finally {
      try { await worker?.terminate?.(); } catch { /* ignore */ }
      try { pdf?.destroy?.(); } catch { /* ignore */ }
      setBusy(null);
    }
  };

  const pickFontFile = (font: PdfFontInfo) => {
    fontTargetRef.current = font;
    fontInputRef.current?.click();
  };

  const localFontsSupported = typeof window !== 'undefined' && 'queryLocalFonts' in window;
  const pickLocalFont = async (font: PdfFontInfo) => {
    try {
      const all: any[] = await (window as any).queryLocalFonts();
      const norm = (s: string) => (s || '').toLowerCase().replace(/[\s\-_]/g, '');
      const want = norm(font.displayName);
      const match = all.find(f => norm(f.postscriptName) === want || norm(f.fullName) === want) ||
        all.find(f => want.startsWith(norm(f.family)) && /regular|^$/i.test(f.style || '')) ||
        all.find(f => norm(f.fullName).includes(want) || want.includes(norm(f.fullName)));
      if (!match) {
        setReport({ kind: 'error', title: `ไม่พบฟอนต์ "${font.displayName}" ในเครื่องนี้`, details: ['ติดตั้งฟอนต์ในเครื่อง หรือกด "เลือกไฟล์ฟอนต์ (.ttf)" แทน'] });
        return;
      }
      const blob = await match.blob();
      await useFullFont(font, new Uint8Array(await blob.arrayBuffer()), match.fullName);
    } catch (err: any) {
      setReport({ kind: 'error', title: 'อ่านฟอนต์ในเครื่องไม่ได้', details: [String(err?.message || err), 'เบราว์เซอร์อาจไม่อนุญาต — ใช้ "เลือกไฟล์ฟอนต์ (.ttf)" แทน'] });
    }
  };

  const download = async () => {
    if (!current) return;
    const baseName = file.name.replace(/\.pdf$/i, '');
    const name = `edited_${baseName}.pdf`;
    let out: Uint8Array = current.bytes as Uint8Array;
    // ชื่อเอกสาร (/Title) ที่เสียมาจากโปรแกรมสร้าง PDF จะแสดงเพี้ยนบนแท็บเบราว์เซอร์ — ซ่อมก่อนบันทึก
    try {
      const fixed = await repairBrokenTitle(out, baseName);
      if (fixed) out = fixed;
    } catch { /* ซ่อมไม่ได้ก็บันทึกไฟล์เดิม */ }
    onDownload?.(new Blob([out as any], { type: 'application/pdf' }), name);
  };


  const fontList = useMemo(() => (ed ? [...ed.fonts.values()] : []), [ed]);
  const pageCount = ed?.pages.length || 0;

  if (loadError) {
    return (
      <div className="flex-1 flex items-center justify-center p-8">
        <div className="max-w-lg p-6 rounded-2xl bg-white border border-rose-200 space-y-3 text-sm">
          <div className="flex items-center gap-2 font-bold text-rose-700"><AlertTriangle size={18} /> เปิดไฟล์ไม่ได้</div>
          <div className="text-slate-700">{loadError}</div>
          <button type="button" onClick={onClose} className="px-3 py-1.5 rounded-lg bg-slate-900 text-white text-xs font-bold cursor-pointer">เลือกไฟล์ใหม่</button>
        </div>
      </div>
    );
  }

  return (
    <div className="flex-1 min-h-0 flex flex-col" data-testid="pdf-text-editor">
      {/* แถบเครื่องมือ */}
      <div className="flex items-center gap-2 px-4 py-2 bg-white border-b border-slate-200 shrink-0 flex-wrap">
        <button type="button" onClick={onBackToHub} className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer">
          <ArrowLeft size={14} /> คลังเครื่องมือ
        </button>
        <button type="button" onClick={onClose} className="flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-semibold text-slate-600 hover:bg-slate-100 cursor-pointer">
          <X size={14} /> เปลี่ยนไฟล์
        </button>
        <div className="flex items-center gap-1.5 px-2 text-xs font-bold text-violet-800">
          <FileEdit size={15} className="text-violet-600" /> แก้ไขข้อความใน PDF (ฟอนต์เดิม)
        </div>
        <div className="flex-1" />
        <button type="button" data-testid="open-find" title="ค้นหาคำเดียวกันทั้งเอกสาร แล้วแทนที่ทีละจุดหรือทั้งหมด"
          onClick={() => { setFindOpen(true); requestAnimationFrame(() => { findInputRef.current?.focus(); findInputRef.current?.select(); }); }}
          className={`shrink-0 whitespace-nowrap flex items-center gap-1.5 px-3 py-1.5 rounded-xl border-2 text-xs font-bold cursor-pointer ${findOpen ? 'bg-violet-600 border-violet-600 text-white' : 'bg-violet-50 border-violet-300 text-violet-800 hover:bg-violet-100'}`}>
          <Search size={14} /> ค้นหา/แทนที่
          <kbd className="ml-0.5 px-1 py-px rounded border border-slate-300 bg-slate-50 text-[10px] font-semibold text-slate-500">Ctrl+F</kbd>
        </button>
        <div className="flex items-center gap-0.5 bg-white border border-slate-200 rounded-xl px-1.5 py-1 text-xs">
          <button type="button" disabled={pageIndex <= 0} onClick={() => goToPage(pageIndex - 1)} className="p-1 rounded hover:bg-slate-100 disabled:opacity-30" title="หน้าก่อนหน้า"><ArrowLeft size={12} /></button>
          <span className="font-semibold text-slate-700 px-1 text-[11px]">{pageIndex + 1}/{pageCount || 1}</span>
          <button type="button" disabled={pageIndex >= pageCount - 1} onClick={() => goToPage(pageIndex + 1)} className="p-1 rounded hover:bg-slate-100 disabled:opacity-30" title="หน้าถัดไป"><ArrowRight size={12} /></button>
        </div>
        <div className="flex items-center bg-white border border-slate-200 rounded-xl p-0.5 text-[11px] font-semibold" data-testid="view-mode" title="รูปแบบการแสดงหน้า">
          <button type="button" data-testid="view-single" onClick={() => setViewMode('single')}
            className={`px-2 py-1 rounded-lg cursor-pointer ${viewMode === 'single' ? 'bg-violet-600 text-white' : 'text-slate-600 hover:bg-slate-100'}`}>หน้าเดียว</button>
          <button type="button" data-testid="view-continuous" onClick={() => {
              if (viewMode === 'continuous') return;
              setViewMode('continuous');
              // หลังสลับโหมด เลื่อนให้เห็นหน้าที่เลือกอยู่ (ล็อกการเปลี่ยนหน้าจากการเลื่อนไว้สั้น ๆ)
              pageLockUntil.current = Date.now() + 900;
              const p = pageIndex;
              setTimeout(() => scrollRef.current?.querySelector(`[data-page-wrap="${p}"]`)?.scrollIntoView({ block: 'start' }), 60);
            }}
            className={`px-2 py-1 rounded-lg cursor-pointer ${viewMode === 'continuous' ? 'bg-violet-600 text-white' : 'text-slate-600 hover:bg-slate-100'}`}>ต่อกัน</button>
        </div>
        <div className="flex items-center gap-0.5 bg-white border border-slate-200 rounded-xl px-1.5 py-1 text-xs">
          <button type="button" onClick={() => setScale(s => Math.max(0.6, s - 0.2))} className="p-1 rounded hover:bg-slate-100" title="ซูมออก"><ZoomOut size={12} /></button>
          <span className="font-semibold text-slate-700 px-1 text-[11px] w-10 text-center">{Math.round(scale * 100)}%</span>
          <button type="button" onClick={() => setScale(s => Math.min(3, s + 0.2))} className="p-1 rounded hover:bg-slate-100" title="ซูมเข้า"><ZoomIn size={12} /></button>
        </div>
        <button type="button" disabled={cursor <= 0 || !!busy} onClick={() => goTo(cursor - 1)} className="p-1.5 rounded-lg border border-slate-200 text-slate-600 hover:bg-slate-50 disabled:opacity-30 cursor-pointer" title="ย้อนกลับ (Undo)"><Undo2 size={14} /></button>
        <button type="button" disabled={cursor >= versions.length - 1 || !!busy} onClick={() => goTo(cursor + 1)} className="p-1.5 rounded-lg border border-slate-200 text-slate-600 hover:bg-slate-50 disabled:opacity-30 cursor-pointer" title="ทำซ้ำ (Redo)"><Redo2 size={14} /></button>
        <button type="button" data-testid="text-editor-download" disabled={!current || cursor <= 0 || !!busy} onClick={download} className="flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-violet-600 hover:bg-violet-700 disabled:opacity-40 text-white text-xs font-bold cursor-pointer">
          <Download size={14} /> ดาวน์โหลด PDF ที่แก้แล้ว
        </button>
      </div>

      <div className="flex-1 min-h-0 flex">
        {/* หน้ากระดาษ */}
        <div className="relative flex-1 min-w-0 flex">
        {findOpen && (
          <div data-testid="find-bar" className="absolute right-5 top-3 z-40 w-[380px] p-2 rounded-xl bg-white border border-slate-300 shadow-xl space-y-1.5 text-xs"
            onKeyDown={e => { if (e.key === 'Escape') { e.stopPropagation(); setFindOpen(false); } }}>
            <div className="flex items-center gap-1.5">
              <div className="relative flex-1">
                <input ref={findInputRef} data-testid="find-input" value={findQuery}
                  onChange={e => { setFindQuery(e.target.value); setFindIndex(0); }}
                  onKeyDown={e => { if (e.key === 'Enter') { e.preventDefault(); goToMatch(findIndex + (e.shiftKey ? -1 : 1)); } }}
                  placeholder="ค้นหา" className="w-full pl-2 pr-9 py-1.5 border border-slate-300 focus:border-violet-500 rounded-md outline-none" />
                <button type="button" title="ตรงตัวพิมพ์เล็ก/ใหญ่" data-testid="find-case" onClick={() => setMatchCase(v => !v)}
                  className={`absolute right-1 top-1/2 -translate-y-1/2 px-1 rounded text-[11px] font-bold cursor-pointer ${matchCase ? 'bg-violet-600 text-white' : 'text-slate-500 hover:bg-slate-100'}`}>Aa</button>
              </div>
              <span data-testid="find-count" className={`w-[70px] text-center ${findQuery && !matches.length ? 'text-rose-600' : 'text-slate-600'}`}>
                {!findQuery ? '' : matches.length ? `${Math.min(findIndex, matches.length - 1) + 1} / ${matches.length}` : 'ไม่พบ'}
              </span>
              <button type="button" title="ก่อนหน้า (Shift+Enter)" disabled={!matches.length} onClick={() => goToMatch(findIndex - 1)} className="p-1 rounded hover:bg-slate-100 disabled:opacity-30 cursor-pointer"><ArrowLeft size={14} className="rotate-90" /></button>
              <button type="button" title="ถัดไป (Enter)" data-testid="find-next" disabled={!matches.length} onClick={() => goToMatch(findIndex + 1)} className="p-1 rounded hover:bg-slate-100 disabled:opacity-30 cursor-pointer"><ArrowRight size={14} className="rotate-90" /></button>
              <button type="button" title="ปิด (Esc)" onClick={() => setFindOpen(false)} className="p-1 rounded hover:bg-slate-100 cursor-pointer"><X size={14} /></button>
            </div>
            <div className="flex items-center gap-1.5">
              <input data-testid="replace-input" value={replaceWith} onChange={e => setReplaceWith(e.target.value)}
                onKeyDown={e => { if (e.key === 'Enter') { e.preventDefault(); if (e.ctrlKey || e.metaKey) replaceAll(); else replaceCurrent(); } }}
                placeholder="แทนที่ด้วย" className="flex-1 px-2 py-1.5 border border-slate-300 focus:border-violet-500 rounded-md outline-none" />
              <button type="button" data-testid="replace-one" disabled={!activeMatch || !!busy} onClick={replaceCurrent} title="แทนที่จุดนี้ (Enter)"
                className="px-2 py-1.5 rounded-md border border-slate-300 hover:bg-slate-50 disabled:opacity-40 font-semibold cursor-pointer">แทนที่</button>
              <button type="button" data-testid="replace-all" disabled={!matches.length || !!busy} onClick={replaceAll} title="แทนที่ทั้งหมด (Ctrl+Enter)"
                className="px-2 py-1.5 rounded-md bg-violet-600 hover:bg-violet-700 disabled:opacity-40 text-white font-semibold cursor-pointer">ทั้งหมด</button>
            </div>
            {activeMatch && (
              activeMatch.kind === 'line' ? (
                <div className="text-[11px] text-slate-500 truncate" title={activeMatch.line.text}>
                  หน้า {activeMatch.pageIndex + 1}: {activeMatch.line.text}{!activeMatch.line.editable && ' — (แก้ไขไม่ได้)'}
                </div>
              ) : (
                <div className="text-[11px] text-slate-500 truncate">
                  หน้า {activeMatch.pageIndex + 1}: ชุดช่องตัวเลข {formatGroup(activeMatch.group.pattern, activeMatch.group.cells.map(c => c.existing?.char ?? ''))}
                </div>
              )
            )}
          </div>
        )}
        <div ref={scrollRef} className="flex-1 min-w-0 overflow-auto bg-[#EEF1F6] p-6">
          {viewMode === 'continuous' && Array.from({ length: pageIndex }, (_, p) => (
            <StaticPage key={`sp${p}`} docPromise={sharedDoc} pageIndex={p} scale={scale} onActivate={activatePage} fallbackSize={pageSize} />
          ))}
          <div data-page-wrap={pageIndex} className={`relative mx-auto bg-white shadow-md ${viewMode === 'continuous' ? 'my-6 first:mt-0 ring-2 ring-violet-300' : ''}`} style={pageSize ? { width: pageSize.w, height: pageSize.h } : undefined}>
            <canvas ref={canvasRef} className="block" />
            {/* ไฮไลต์คำที่ค้นหา: เหลือง = ทุกจุด, ส้ม = จุดที่เลือกอยู่ */}
            {findOpen && viewport && matches.filter(m => m.pageIndex === pageIndex).map((m, k) => {
              const [x1, y1, x2, y2] = viewport.convertToViewportRectangle(m.bbox);
              const isActive = m === activeMatch;
              return (
                <div key={`fm${k}`} data-testid={isActive ? 'find-active' : 'find-hit'}
                  className={`absolute pointer-events-none z-[8] rounded-[2px] ${isActive ? 'bg-orange-400/40 ring-2 ring-orange-500' : 'bg-yellow-300/40'}`}
                  style={{ left: Math.min(x1, x2) - 1, top: Math.min(y1, y2) - 1, width: Math.abs(x2 - x1) + 2, height: Math.abs(y2 - y1) + 2 }} />
              );
            })}
            {lineRects.map(({ line, x, y, w, h }) => (
              <button
                key={line.id}
                type="button"
                data-testid="text-line"
                data-line-id={line.id}
                title={line.editable ? `คลิกเพื่อแก้ไข • ฟอนต์: ${line.fontNames.join(', ')}` : `แก้ไขไม่ได้: ${line.reason}`}
                onClick={() => {
                  if (!line.editable || busy) return;
                  setEditingLine(line);
                  setEditValue(line.text);
                }}
                className={`absolute rounded-[2px] border transition ${
                  line.editable
                    ? 'border-transparent hover:border-violet-500 hover:bg-violet-500/5 cursor-text'
                    : 'border-transparent hover:border-slate-400 hover:border-dashed hover:bg-slate-400/10 cursor-not-allowed'
                } ${editingLine?.id === line.id ? 'opacity-0' : ''}`}
                style={{ left: x - 2, top: y - 2, width: w + 4, height: h + 4 }}
              />
            ))}
            {/* ช่องฟอร์มของไฟล์: สีฟ้าแบบ Acrobat — คลิกช่องข้อความแล้วพิมพ์ในช่องได้เลย, คลิกช่องติ๊กเพื่อสลับ */}
            {viewport && fields.filter(f => f.pageIndex === pageIndex).map(f => {
              const [x1, y1, x2, y2] = viewport.convertToViewportRectangle(f.rect);
              const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
              const key = `${f.name}@${f.rect.join(',')}`;
              const isEditing = editingField && editingField.name === f.name && editingField.rect.join(',') === f.rect.join(',');
              if (f.type === 'checkbox') {
                return (
                  <button key={key} type="button" data-testid="form-field" data-field-name={f.name}
                    title={`${f.name} — คลิกเพื่อ${f.checked ? 'เอาติ๊กออก' : 'ติ๊ก'}`}
                    disabled={f.readOnly || !!busy}
                    onClick={() => commitField(f, !f.checked)}
                    className="absolute z-[5] rounded-[2px] bg-sky-200/40 hover:bg-sky-300/50 border border-sky-400/60 cursor-pointer disabled:cursor-not-allowed"
                    style={{ left: x, top: y, width: w, height: h }} />
                );
              }
              if (isEditing) {
                const fontPx = Math.max(9, Math.min(h * 0.7, 18));
                return (
                  <input key={key} autoFocus data-testid="form-field-input"
                    value={fieldValue}
                    maxLength={f.maxLen}
                    onChange={e => setFieldValue(e.target.value)}
                    onBlur={() => { if (fieldCancelRef.current) { fieldCancelRef.current = false; return; } commitField(f, fieldValue); }}
                    onKeyDown={e => {
                      if (e.key === 'Enter') { e.preventDefault(); (e.target as HTMLInputElement).blur(); }
                      if (e.key === 'Escape') { e.stopPropagation(); fieldCancelRef.current = true; setEditingField(null); }
                    }}
                    className="absolute z-20 bg-white border-2 border-sky-500 rounded-[3px] outline-none px-1 text-slate-900"
                    style={{
                      left: x - 1, top: y - 1, width: w + 2, height: h + 2, fontSize: fontPx,
                      fontFamily: 'Sarabun, Tahoma, sans-serif',
                      ...(f.comb && f.maxLen ? { letterSpacing: `${Math.max(0, w / f.maxLen - fontPx * 0.6)}px`, paddingLeft: Math.max(2, w / f.maxLen / 2 - fontPx * 0.3) } : {}),
                    }} />
                );
              }
              return (
                <button key={key} type="button" data-testid="form-field" data-field-name={f.name}
                  title={f.readOnly ? `${f.name} (อ่านอย่างเดียว)` : `${f.name} — คลิกเพื่อพิมพ์`}
                  disabled={f.readOnly || !!busy}
                  onClick={() => { setEditingLine(null); setEditingField(f); setFieldValue(f.value); }}
                  className="absolute z-[5] rounded-[2px] bg-sky-200/40 hover:bg-sky-300/50 border border-sky-400/60 cursor-text disabled:cursor-not-allowed"
                  style={{ left: x, top: y, width: w, height: h }} />
              );
            })}
            {/* ช่องว่างให้กรอก (หาจากเส้นจุดไข่ปลา แบ่งตามคอลัมน์ตาราง) — กรอบประสีฟ้า */}
            {viewport && slots.filter(s => s.pageIndex === pageIndex).map(s => {
              const [x1, y1, x2, y2] = viewport.convertToViewportRectangle(s.rect);
              const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
              if (editingSlot?.id === s.id) {
                // ช่องพิมพ์อยู่ในกรอบของช่องพอดี (ไม่ล้นไปคอลัมน์ถัดไป) — ขนาดตัวอักษรเท่าที่จะเขียนลงหน้า
                // และย่อตามความยาวข้อความแบบเดียวกับตอนบันทึก (writeTextInSlots)
                const boxW = Math.max(w + 2, 28);
                const baseFont = Math.max(9, (s.style?.fontSize ?? s.fontSize) * (viewport?.scale || 1));
                const textW = measureSarabun(slotValue, baseFont);
                const avail = boxW - 10; // px-1 + ขอบ 2px สองข้าง + เผื่อเคอร์เซอร์
                const inputFont = textW > avail ? Math.max(6, baseFont * (avail / textW)) : baseFont;
                return (
                  <input key={s.id} autoFocus data-testid="slot-input"
                    value={slotValue}
                    onChange={e => setSlotValue(e.target.value)}
                    onBlur={() => { if (fieldCancelRef.current) { fieldCancelRef.current = false; return; } commitSlot(s, slotValue); }}
                    onKeyDown={e => {
                      if (e.key === 'Enter') { e.preventDefault(); (e.target as HTMLInputElement).blur(); }
                      if (e.key === 'Escape') { e.stopPropagation(); fieldCancelRef.current = true; setEditingSlot(null); }
                    }}
                    className="absolute z-20 bg-white border-2 border-sky-500 rounded-[3px] outline-none px-1 text-slate-900"
                    style={{ left: x - 1, top: y - 2, width: boxW, height: h + 4, fontSize: inputFont, fontFamily: 'Sarabun, Tahoma, sans-serif', textAlign: s.style?.align ?? 'left' }} />
                );
              }
              return (
                <button key={s.id} type="button" data-testid="blank-slot" data-group={s.group?.id}
                  title={s.group ? `ชุดช่อง ${s.group.size} ช่อง — คลิกเพื่อกรอกทั้งชุดที่แผงขวา` : 'ช่องว่าง — คลิกเพื่อพิมพ์'}
                  disabled={!!busy}
                  onClick={() => {
                    if (s.group) { openGroup(s.group.id, s.group.index); return; }
                    setEditingLine(null); setEditingField(null); setEditingGroup(null); setEditingSlot(s); setSlotValue('');
                  }}
                  className={`absolute z-[6] rounded-[2px] border cursor-text flex items-center justify-center text-slate-900 ${
                    editingGroup?.id && s.group?.id === editingGroup.id
                      ? 'bg-sky-100/80 border-sky-600 border-solid'
                      : 'bg-sky-200/30 hover:bg-sky-300/50 border-dashed border-sky-400/70'
                  }`}
                  style={{ left: x, top: y, width: w, height: h, fontSize: Math.max(9, (s.style?.fontSize ?? s.fontSize) * (viewport?.scale || 1)), fontFamily: 'Sarabun, Tahoma, sans-serif', lineHeight: 1 }}>
                  {editingGroup?.id && s.group?.id === editingGroup.id ? (groupChars[s.group.index] ?? '') : ''}
                </button>
              );
            })}
            {/* ชุดกล่องที่กรอกแล้ว: คลิกตัวเลขในกล่องเพื่อดึงทั้งชุดไปแก้ที่แผงขวา; ระหว่างแก้แสดงตัวใหม่ทับในช่อง */}
            {viewport && boxGroups.filter(g => g.pageIndex === pageIndex).map(g => {
              const isOpen = editingGroup?.id === g.id;
              const filledCells = g.cells.map((c, i) => ({ c, i })).filter(x => x.c.existing);
              if (!filledCells.length) return null;
              return filledCells.map(({ c, i }) => {
                const [x1, y1, x2, y2] = viewport.convertToViewportRectangle(c.slot.rect);
                const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
                const next = isOpen ? (groupChars[i] ?? '') : '';
                return (
                  <button key={`${g.id}_${i}`} type="button" data-testid="box-group-cell" data-group={g.id}
                    title={`ชุดช่อง ${g.cells.length} ช่อง (${formatGroup(g.pattern, g.cells.map(cc => cc.existing?.char ?? ''))}) — คลิกเพื่อแก้ทั้งชุดที่แผงขวา`}
                    disabled={!!busy}
                    onClick={() => openGroup(g.id, i)}
                    className={`absolute z-[7] rounded-[2px] border cursor-pointer flex items-center justify-center text-slate-900 ${
                      isOpen ? 'bg-white border-sky-600' : 'border-transparent hover:border-sky-500 hover:bg-sky-200/30'
                    }`}
                    style={{ left: x, top: y, width: w, height: h, fontSize: Math.max(9, (c.slot.style?.fontSize ?? c.slot.fontSize) * (viewport?.scale || 1)), fontFamily: 'Sarabun, Tahoma, sans-serif', lineHeight: 1 }}>
                    {isOpen ? next : ''}
                  </button>
                );
              });
            })}
            {/* พิมพ์ลงกล่องบนหน้าโดยตรง: ช่องพิมพ์โปร่งใสรับแป้นพิมพ์ + กรอบช่องที่กำลังพิมพ์ */}
            {viewport && editingGroup && editingGroup.pageIndex === pageIndex && (() => {
              const rects = editingGroup.cells.map(c => {
                const [x1, y1, x2, y2] = viewport.convertToViewportRectangle(c.slot.rect);
                return { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1) };
              });
              const ux = Math.min(...rects.map(r => r.x)), uy = Math.min(...rects.map(r => r.y));
              const ux2 = Math.max(...rects.map(r => r.x + r.w)), uy2 = Math.max(...rects.map(r => r.y + r.h));
              const cr = rects[Math.min(groupCaret, rects.length - 1)];
              return (
                <>
                  <div className="absolute z-[26] pointer-events-none rounded-[2px] ring-2 ring-orange-500 bg-orange-200/30" style={{ left: cr.x - 1, top: cr.y - 1, width: cr.w + 2, height: cr.h + 2 }} />
                  <input ref={pageGroupInputRef} autoFocus data-testid="page-group-input" value="" onChange={() => {}}
                    onKeyDown={onPageGroupKey} onPaste={onPageGroupPaste}
                    onClick={e => {
                      // คลิกช่องไหนในชุด → ย้ายไปพิมพ์ช่องนั้น
                      const host = (e.currentTarget.parentElement as HTMLElement).getBoundingClientRect();
                      const px = e.clientX - host.left, py = e.clientY - host.top;
                      const idx = rects.findIndex(r => px >= r.x - 2 && px <= r.x + r.w + 2 && py >= r.y - 2 && py <= r.y + r.h + 2);
                      if (idx >= 0) setGroupCaret(idx);
                    }}
                    inputMode="numeric" autoComplete="off" spellCheck={false}
                    className="absolute z-[25] bg-transparent text-transparent caret-transparent outline-none border-0 cursor-text"
                    style={{ left: ux - 2, top: uy - 2, width: ux2 - ux + 4, height: uy2 - uy + 4 }} />
                </>
              );
            })()}
            {editingLine && (() => {
              const r = lineRects.find(l => l.line.id === editingLine.id);
              if (!r || !pageSize) return null;
              // แก้ในบรรทัด: ช่องพิมพ์วางทับบรรทัดเดิมพอดี (ขนาดตัวอักษรตามบรรทัด) ไม่บังบรรทัดอื่น
              // หยุดพิมพ์แล้วตัวอย่างพร้อม → ช่องโปร่งใส ให้เห็นผลจริงที่ pdf.js วาดด้วยฟอนต์ในไฟล์ตรงตำแหน่งเดิม
              // ขนาดตัวอักษรจริงของบรรทัด (user space × สเกลของหน้า) — เดิมคิดจากความสูงกรอบ ×0.72 ทำให้ตัวเล็กลงราว 20%
              const nominalPx = Math.max(9, (editingLine.fontSize || r.h / 1.1) * (viewport?.scale || 1));
              // ฟอนต์ในไฟล์แต่ละตัวตัวโตไม่เท่ากันที่ขนาดเดียวกัน (AngsanaUPC ตัวเล็กกว่า Sarabun มาก) — ปรับขนาดให้ข้อความเดิม
              // ในช่องพิมพ์กว้างเท่าบรรทัดบนหน้า ช่องจึงไม่ใหญ่/ล้นกว่าบรรทัดเดิม
              const fitRatio = editingLine.text.trim().length >= 3 ? r.w / Math.max(1, measureText(editingLine.text, nominalPx)) : 1;
              const fontPx = Math.max(8, nominalPx * Math.min(1.15, Math.max(0.45, fitRatio)));
              const showPreview = !typing && (previewState.status === 'ok' || (previewState.status === 'idle' && editValue === editingLine.text));
              // วัดความกว้างจริงของข้อความในฟอนต์ของช่องพิมพ์ — ให้ช่องกว้างพอ ข้อความไม่เลื่อนในช่อง (เลื่อนแล้วไฮไลต์ไม่ตรงตัวอักษรบนหน้า)
              const width = Math.min(pageSize.w - r.x + 2, Math.max(r.w + 10, measureText(editValue, fontPx) + 16));
              const problem = previewState.status === 'missing' || previewState.status === 'error';
              return (
                <>
                  <input
                    autoFocus
                    data-testid="text-line-input"
                    value={editValue}
                    disabled={!!busy}
                    spellCheck={false}
                    onChange={e => { setEditValue(e.target.value); markTyping(); }}
                    onKeyDown={e => {
                      if (e.key === 'Enter') commitLineEdit(editingLine, editValue);
                      if (e.key === 'Escape') { e.stopPropagation(); setEditingLine(null); }
                    }}
                    className={`absolute z-10 rounded-[3px] outline-none border-2 border-violet-500 px-[3px] py-0 transition-colors duration-150 ${
                      showPreview ? 'bg-transparent text-transparent selection:bg-transparent selection:text-transparent' : 'bg-white text-slate-900 shadow-sm'
                    }`}
                    style={{
                      left: r.x - 5, top: r.y - 3, width, height: r.h + 6,
                      fontSize: fontPx, lineHeight: `${r.h}px`,
                      fontFamily: 'Sarabun, Tahoma, sans-serif',
                      caretColor: '#7c3aed',
                    }}
                  />
                  <div
                    data-testid="text-line-preview-status"
                    title={previewState.message}
                    className={`absolute z-10 max-w-[420px] truncate whitespace-nowrap px-1.5 py-0.5 rounded text-[10px] font-semibold shadow-sm pointer-events-auto ${
                      problem ? 'bg-rose-600 text-white' : 'hidden'
                    }`}
                    style={{ left: r.x - 5, top: r.y + r.h + 5 }}
                  >
                    {problem && `✕ ${previewState.message}`}
                  </div>
                </>
              );
            })()}
            {ed?.pages[pageIndex]?.isScanned && !busy && (
              <div className="absolute left-1/2 top-6 -translate-x-1/2 w-[min(520px,90%)] p-4 rounded-2xl bg-white/95 border border-amber-300 shadow-lg text-xs text-slate-700 space-y-1.5" data-testid="scanned-page-notice">
                <div className="flex items-center gap-1.5 font-bold text-amber-800"><AlertTriangle size={15} /> หน้านี้เป็นภาพสแกน — ไม่มีข้อความจริงให้แก้</div>
                <div className="leading-relaxed">
                  ตัวหนังสือที่เห็นเป็นพิกเซลในรูปภาพ ไฟล์ไม่ได้เก็บข้อความหรือฟอนต์ไว้ จึงแก้แบบ "ใช้ฟอนต์เดิม" ไม่ได้
                  (ตามมาตรฐาน PDF ต้องแก้ที่ภาพ ไม่ใช่ที่ข้อความ)
                </div>
              </div>
            )}
            {/* เครื่องมือติ๊กถูก/กากบาท: ชั้นรับคลิกทั้งหน้า (อยู่บนสุด ระหว่างเลือกเครื่องมือ) */}
            {markTool && (
              <div data-testid="mark-layer" className="absolute inset-0 z-30 cursor-crosshair"
                onClick={e => placeMark(e.clientX, e.clientY, e.currentTarget)}
                title={markTool === 'check' ? 'คลิกเพื่อติ๊กถูก' : markTool === 'cross' ? 'คลิกเพื่อกากบาท' : 'คลิกเพื่อลบเครื่องหมาย'} />
            )}
            {busy && (
              <div className="absolute inset-0 bg-white/50 flex items-center justify-center">
                <div className="flex items-center gap-2 px-4 py-2 rounded-xl bg-white border border-violet-200 shadow text-xs font-bold text-violet-800">
                  <RefreshCw size={14} className="animate-spin" /> {busy}
                </div>
              </div>
            )}
          </div>
          {viewMode === 'continuous' && Array.from({ length: Math.max(0, pageCount - pageIndex - 1) }, (_, k) => pageIndex + 1 + k).map(p => (
            <StaticPage key={`sp${p}`} docPromise={sharedDoc} pageIndex={p} scale={scale} onActivate={activatePage} fallbackSize={pageSize} />
          ))}
        </div>

        </div>

        {/* แผงข้าง */}
        <aside className="w-[340px] shrink-0 border-l border-slate-200 bg-white overflow-y-auto p-4 space-y-4 text-xs">
          {editingGroup && (
            <div data-testid="group-editor" className="p-3 rounded-xl border-2 border-sky-400 bg-sky-50 space-y-2">
              <div className="font-bold text-sky-900">กรอกช่องตัวเลขทั้งชุด ({editingGroup.cells.length} ช่อง)</div>
              <div className="text-[11px] text-sky-800">
                รูปแบบ: <span className="font-mono font-bold">{editingGroup.pattern.map(n => 'X'.repeat(n)).join('-')}</span> — พิมพ์ต่อกันได้เลย (ขีด/ช่องว่างไม่นับ) • ลบออก = ช่องนั้นว่าง, ลบหมด = ล้างทั้งชุด
              </div>
              <input
                ref={groupInputRef}
                data-testid="group-input"
                value={groupValue}
                disabled={!!busy}
                onChange={e => {
                  const raw = e.target.value;
                  const chars = [...raw.replace(/[\s-]/g, '')].slice(0, editingGroup.cells.length);
                  // แสดงตามรูปแบบชุดกล่อง เช่น 1-2345-6789-0
                  let i = 0;
                  const parts = editingGroup.pattern.map(n => { const p = chars.slice(i, i + n).join(''); i += n; return p; }).filter(Boolean);
                  setGroupValue(parts.join('-'));
                }}
                onKeyDown={e => {
                  if (e.key === 'Enter') { e.preventDefault(); commitGroup(); }
                  if (e.key === 'Escape') { e.stopPropagation(); setEditingGroup(null); }
                }}
                placeholder={editingGroup.pattern.map(n => '0'.repeat(n)).join('-')}
                className="w-full px-2 py-1.5 rounded-lg border-2 border-sky-400 focus:border-sky-600 outline-none font-mono text-base tracking-wider bg-white"
              />
              <div className="text-[11px] text-sky-800">{groupChars.length}/{editingGroup.cells.length} ช่อง • ตัวที่พิมพ์แสดงในช่องบนหน้าทันที</div>
              <div className="flex gap-2">
                {(() => {
                  // ผลลัพธ์จะว่างทั้งชุด ทั้งที่เดิมมีตัวเลข → ปุ่มเปลี่ยนเป็น "ล้างทั้งชุด" สีแดง ให้เห็นชัดก่อนกด
                  const clearsAll = !groupChars.some(Boolean) && editingGroup.cells.some(c => c.existing);
                  return (
                    <button type="button" data-testid="group-save" disabled={!!busy || !groupChanged(editingGroup)} onClick={commitGroup}
                      className={`flex-1 flex items-center justify-center gap-1 px-3 py-1.5 rounded-lg disabled:opacity-40 text-white font-bold cursor-pointer ${clearsAll ? 'bg-rose-600 hover:bg-rose-700' : 'bg-sky-600 hover:bg-sky-700'}`}>
                      <Save size={13} /> {clearsAll ? 'ล้างทั้งชุด' : 'บันทึกทั้งชุด (Enter)'}
                    </button>
                  );
                })()}
                <button type="button" onClick={() => setEditingGroup(null)}
                  className="px-3 py-1.5 rounded-lg border border-slate-300 hover:bg-white text-slate-700 font-bold cursor-pointer">
                  ยกเลิก
                </button>
              </div>
            </div>
          )}

          {/* แก้ไขด้านข้าง: แสดงเมื่อคลิกบรรทัดบนหน้า — แก้ในช่องใหญ่ได้ */}
          {editingLine && (
          <div data-testid="side-editor" className="p-3 rounded-xl border border-slate-200 space-y-2">
            <div className="font-bold text-slate-800 flex items-center gap-1"><PencilLine size={13} /> แก้ไขด้านข้าง</div>
            {editingLine ? (
              <>
                <div className="text-[11px] text-slate-500">หน้า {editingLine.pageIndex + 1} • ฟอนต์ {editingLine.fontNames.join(', ')}</div>
                <textarea
                  data-testid="side-line-input"
                  value={editValue}
                  disabled={!!busy}
                  rows={3}
                  onChange={e => { setEditValue(e.target.value.replace(/\n/g, '')); markTyping(); }}
                  onKeyDown={e => {
                    if (e.key === 'Enter' && !e.shiftKey) { e.preventDefault(); commitLineEdit(editingLine, editValue); }
                    if (e.key === 'Escape') { e.stopPropagation(); setEditingLine(null); }
                  }}
                  className="w-full resize-y bg-white border-2 border-violet-400 focus:border-violet-600 rounded-lg px-2 py-1.5 outline-none text-slate-900 text-sm leading-relaxed"
                  style={{ fontFamily: 'Sarabun, Tahoma, sans-serif' }}
                />
                {(editingLine.text.includes('\uFFFD') || editValue.includes('\uFFFD')) && (
                  <div className="p-2.5 rounded-lg bg-amber-50 border border-amber-200 space-y-2 text-[11px] text-amber-900">
                    <div className="font-bold flex items-center gap-1">
                      <AlertTriangle size={12} className="text-amber-600 shrink-0" />
                      <span>พบตัวอักษรที่ไฟล์ไม่ได้แนบรหัสภาษาไทย ({'\uFFFD'})</span>
                    </div>
                    <div className="flex flex-wrap gap-1.5">
                      {localFontsSupported && (
                        <button
                          type="button"
                          disabled={!!busy}
                          onClick={recoverUnknownFromLocalFonts}
                          className="flex-1 inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-md bg-violet-600 hover:bg-violet-700 disabled:opacity-40 text-white font-bold cursor-pointer"
                        >
                          <Sparkles size={12} /> ถอดรหัสจากฟอนต์ในเครื่อง
                        </button>
                      )}
                      <button
                        type="button"
                        disabled={!!busy}
                        onClick={ocrEditingLine}
                        className="inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-md bg-white hover:bg-amber-100 disabled:opacity-40 text-amber-900 border border-amber-300 font-bold cursor-pointer"
                      >
                        <Scan size={12} /> อ่านด้วย OCR
                      </button>
                    </div>
                  </div>
                )}
                <div className={`px-2 py-1 rounded-md text-[11px] font-semibold ${
                  previewState.status === 'missing' || previewState.status === 'error' ? 'bg-rose-50 text-rose-700 border border-rose-200'
                    : previewState.status === 'ok' ? 'bg-emerald-50 text-emerald-700 border border-emerald-200'
                    : 'bg-slate-50 text-slate-600 border border-slate-200'
                }`}>
                  {previewState.status === 'working' && 'กำลังแสดงตัวอย่างด้วยฟอนต์เดิม...'}
                  {previewState.status === 'ok' && '✓ ตัวอย่างบนหน้าใช้ฟอนต์เดิม'}
                  {(previewState.status === 'missing' || previewState.status === 'error') && `✕ ${previewState.message}`}
                  {previewState.status === 'idle' && 'พิมพ์ได้เลย — บนหน้าจะแสดงผลจริงด้วยฟอนต์เดิม'}
                </div>
                <div className="flex gap-2">
                  <button type="button" data-testid="side-line-save" disabled={!!busy || editValue === editingLine.text}
                    onClick={() => commitLineEdit(editingLine, editValue)}
                    className="flex-1 flex items-center justify-center gap-1 px-3 py-1.5 rounded-lg bg-violet-600 hover:bg-violet-700 disabled:opacity-40 text-white font-bold cursor-pointer">
                    <Save size={13} /> บันทึก (Enter)
                  </button>
                  <button type="button" data-testid="side-line-cancel" disabled={!!busy}
                    onClick={() => setEditingLine(null)}
                    className="px-3 py-1.5 rounded-lg border border-slate-300 hover:bg-slate-50 text-slate-700 font-bold cursor-pointer">
                    ยกเลิก (Esc)
                  </button>
                </div>
              </>
            ) : null}
          </div>
          )}

          {report && (
            <div data-testid="text-editor-report" className={`p-3 rounded-xl border space-y-1 ${
              report.kind === 'ok' ? 'bg-emerald-50 border-emerald-200 text-emerald-900'
                : report.kind === 'warn' ? 'bg-amber-50 border-amber-200 text-amber-900'
                : 'bg-rose-50 border-rose-200 text-rose-900'
            }`}>
              <div className="flex items-center gap-1.5 font-bold">
                {report.kind === 'ok' ? <CheckCircle2 size={14} /> : <AlertTriangle size={14} />} {report.title}
              </div>
              {report.details.filter(Boolean).map((d, i) => <div key={i} className="leading-relaxed">{d}</div>)}
            </div>
          )}

          {missingFont && (
            <div className="p-3 rounded-xl border border-rose-200 bg-white space-y-2" data-testid="missing-font-panel">
              <div className="font-bold text-slate-800">เติมตัวอักษรด้วยฟอนต์ฉบับเต็ม</div>
              <div className="text-slate-600 leading-relaxed">
                ฟอนต์ <b>{missingFont.font.displayName}</b> ในไฟล์ฝังไว้เฉพาะตัวที่ใช้ ขาดตัว: <b className="text-rose-700">{missingFont.chars.join(' ')}</b>
                <br />เลือกไฟล์ฟอนต์ <b>เดียวกัน</b> (เช่น THSarabunPSK.ttf) ระบบจะตรวจทุก glyph ว่าตรงกันก่อนใช้ ถ้าไม่ตรงจะไม่ยอมใช้
              </div>
              <div className="flex flex-wrap gap-2">
                {localFontsSupported && (
                  <button type="button" onClick={() => pickLocalFont(missingFont.font)} className="px-2.5 py-1.5 rounded-lg bg-violet-600 text-white font-bold cursor-pointer">ค้นหาฟอนต์ในเครื่อง</button>
                )}
                <button type="button" onClick={() => pickFontFile(missingFont.font)} className="px-2.5 py-1.5 rounded-lg border border-violet-300 text-violet-700 font-bold cursor-pointer flex items-center gap-1"><FolderOpen size={12} /> เลือกไฟล์ฟอนต์ (.ttf)</button>
              </div>
            </div>
          )}


          {fontList.length > 0 && (() => {
            // ฟอนต์ในเอกสารแบบช่องเลือกของ Word: ชื่อแสดงด้วยฟอนต์นั้น (ถ้ามีในเครื่อง) แบ่งหมวด "ฟอนต์ของบรรทัดที่เลือก" / "ทั้งหมด"
            // ชื่อเดียวกันแสดงครั้งเดียว (ไฟล์บางไฟล์ฝังฟอนต์เดียวกันหลายชุด เช่น Type0 และ TrueType)
            const nameOf = (f: PdfFontInfo) => describeFont(f).name;
            const sameName = (f: PdfFontInfo) => fontList.filter(x => nameOf(x) === nameOf(f));
            const uniqueByName = (list: PdfFontInfo[]) => list.filter((f, i) => list.findIndex(x => nameOf(x) === nameOf(f)) === i);
            const lineFonts = uniqueByName(editingLine ? fontList.filter(f => editingLine.glyphs.some(g => g.font === f)) : []);
            const selected = fontList.find(f => f.id === selectedFontId) ?? lineFonts[0] ?? fontList[0];
            const d = describeFont(selected);
            // ปุ่ม "เพิ่มฟอนต์" ใช้กับชุดที่เติม glyph ได้ (Type0/CID ที่แก้ไขได้) ของฟอนต์ที่เลือก
            const addTarget = sameName(selected).find(v => v.editable && v.isCID) ?? null;
            const option = (f: PdfFontInfo, section: string) => {
              const all = sameName(f);
              const editable = all.some(x => x.editable);
              return (
                <button key={`${section}_${f.id}`} type="button" data-testid="font-option"
                  onClick={() => { setSelectedFontId(f.id); setFontMenuOpen(false); }}
                  className={`w-full flex items-center justify-between gap-2 px-3 py-1.5 text-left cursor-pointer hover:bg-violet-50 ${nameOf(f) === nameOf(selected) ? 'bg-violet-100' : ''}`}>
                  <span className="truncate text-[15px] text-slate-900" style={fontPreviewStyle(f)}>{nameOf(f)}</span>
                  <span className={`shrink-0 text-[10px] ${editable ? 'text-emerald-600' : 'text-slate-400'}`}>{editable ? 'แก้ได้' : 'แก้ไม่ได้'}</span>
                </button>
              );
            };
            return (
              <div className="space-y-2" data-testid="font-select">
                <div className="flex items-center justify-between gap-2">
                  <div className="font-bold text-slate-800 flex items-center gap-1"><Type size={13} /> ฟอนต์ในเอกสาร</div>
                  {/* เติมตัวอักษรที่ฟอนต์ในไฟล์ไม่มี: ใช้ไฟล์ฟอนต์ฉบับเต็มของฟอนต์ที่เลือกอยู่ */}
                  <button type="button" data-testid="add-font"
                    disabled={!addTarget || !!busy}
                    onClick={() => addTarget && pickFontFile(addTarget)}
                    title={addTarget ? `เลือกไฟล์ฟอนต์ ${nameOf(selected)} ฉบับเต็ม (.ttf/.otf) เพื่อเติมตัวอักษรที่ไฟล์ไม่มี` : 'ฟอนต์นี้เติมตัวอักษรไม่ได้'}
                    className="shrink-0 flex items-center gap-1 px-2 py-1 rounded-md border border-violet-300 text-violet-700 hover:bg-violet-50 disabled:opacity-40 disabled:cursor-not-allowed font-semibold cursor-pointer">
                    + เพิ่มฟอนต์
                  </button>
                </div>
                <div className="relative">
                  <button type="button" data-testid="font-select-button" onClick={() => setFontMenuOpen(v => !v)}
                    className={`w-full flex items-center justify-between gap-2 px-2.5 py-1.5 rounded-md border-2 bg-white text-left cursor-pointer ${fontMenuOpen ? 'border-violet-500' : 'border-slate-300 hover:border-slate-400'}`}>
                    <span className="truncate text-sm text-slate-900" style={fontPreviewStyle(selected)}>{d.name}</span>
                    <ArrowRight size={12} className={`shrink-0 text-slate-500 transition-transform ${fontMenuOpen ? '-rotate-90' : 'rotate-90'}`} />
                  </button>
                  {fontMenuOpen && (
                    <>
                      <div className="fixed inset-0 z-30" onClick={() => setFontMenuOpen(false)} />
                      <div className="absolute left-0 right-0 top-full mt-1 z-40 max-h-80 overflow-y-auto rounded-lg border border-slate-300 bg-white shadow-xl py-1">
                        {lineFonts.length > 0 && (
                          <>
                            <div className="px-3 pt-1 pb-0.5 text-[11px] font-bold text-slate-500">ฟอนต์ของบรรทัดที่เลือก</div>
                            {lineFonts.map(f => option(f, 'line'))}
                            <div className="my-1 border-t border-slate-200" />
                          </>
                        )}
                        <div className="px-3 pt-1 pb-0.5 text-[11px] font-bold text-slate-500">ฟอนต์ทั้งหมดในเอกสาร</div>
                        {uniqueByName([...fontList].sort((a, b) => nameOf(a).localeCompare(nameOf(b)))).map(f => option(f, 'all'))}
                      </div>
                    </>
                  )}
                </div>
              </div>
            );
          })()}

          {/* เครื่องมือใส่เครื่องหมาย: เลือกแล้วคลิกช่องบนหน้า */}
          <div className="space-y-2" data-testid="mark-tools">
            <div className="font-bold text-slate-800">เครื่องหมาย</div>
            <div className="flex gap-2">
              <button type="button" data-testid="tool-check" onClick={() => { setMarkTool(t => (t === 'check' ? null : 'check')); setEditingLine(null); setEditingSlot(null); setEditingGroup(null); setEditingField(null); }}
                className={`flex-1 flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-lg border-2 font-bold cursor-pointer ${markTool === 'check' ? 'bg-violet-600 border-violet-600 text-white' : 'border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
                <span className="text-sm leading-none">✓</span> ติ๊กถูก
              </button>
              <button type="button" data-testid="tool-cross" onClick={() => { setMarkTool(t => (t === 'cross' ? null : 'cross')); setEditingLine(null); setEditingSlot(null); setEditingGroup(null); setEditingField(null); }}
                className={`flex-1 flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-lg border-2 font-bold cursor-pointer ${markTool === 'cross' ? 'bg-violet-600 border-violet-600 text-white' : 'border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
                <span className="text-sm leading-none">✕</span> กากบาท
              </button>
              <button type="button" data-testid="tool-erase" onClick={() => { setMarkTool(t => (t === 'erase' ? null : 'erase')); setEditingLine(null); setEditingSlot(null); setEditingGroup(null); setEditingField(null); }}
                className={`flex-1 flex items-center justify-center gap-1.5 px-3 py-1.5 rounded-lg border-2 font-bold cursor-pointer ${markTool === 'erase' ? 'bg-rose-600 border-rose-600 text-white' : 'border-slate-200 text-slate-700 hover:bg-slate-50'}`}>
                <span className="text-sm leading-none">⌫</span> ลบ
              </button>
            </div>
            {markTool && (
              <div className={`text-[11px] ${markTool === 'erase' ? 'text-rose-700' : 'text-violet-700'}`}>
                {markTool === 'erase' ? 'คลิกช่องที่มีเครื่องหมายเพื่อลบ (ขอบช่องคงเดิม)' : 'คลิกที่ช่องบนหน้าเพื่อใส่เครื่องหมาย'} — กดปุ่มอีกครั้งหรือ Esc เพื่อเลิก
              </div>
            )}
          </div>

          {!!ed?.warnings.length && (
            <div className="space-y-1.5">
              <div className="font-bold text-slate-800 flex items-center gap-1"><Info size={13} /> ข้อควรรู้ของไฟล์นี้</div>
              {ed.warnings.map((w, i) => <div key={i} className="p-2 rounded-lg bg-amber-50 border border-amber-200 text-amber-900 leading-relaxed">{w}</div>)}
              {ed.unknownCount > 0 && (
                <div className="flex flex-wrap gap-1.5 pt-1">
                  {localFontsSupported && (
                    <button
                      type="button"
                      disabled={!!busy}
                      onClick={recoverUnknownFromLocalFonts}
                      className="flex-1 inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-lg bg-violet-600 hover:bg-violet-700 disabled:opacity-40 text-white font-bold cursor-pointer"
                    >
                      <Sparkles size={12} /> ถอดรหัสข้อความที่เพี้ยนอัตโนมัติ
                    </button>
                  )}
                  {ed.unknownFontIds[0] && ed.fonts.get(ed.unknownFontIds[0]) && (
                    <button
                      type="button"
                      disabled={!!busy}
                      onClick={() => pickFontFile(ed.fonts.get(ed.unknownFontIds[0])!)}
                      className="inline-flex items-center justify-center gap-1 px-2.5 py-1.5 rounded-lg border border-violet-300 text-violet-700 hover:bg-violet-50 disabled:opacity-40 font-bold cursor-pointer"
                    >
                      <FolderOpen size={12} /> เลือกไฟล์ .ttf
                    </button>
                  )}
                </div>
              )}
            </div>
          )}


        </aside>
      </div>

      <input
        ref={fontInputRef}
        type="file"
        accept=".ttf,.otf,font/ttf,font/otf"
        className="hidden"
        onChange={async e => {
          const f = e.target.files?.[0];
          const target = fontTargetRef.current;
          e.target.value = '';
          if (f && target) await useFullFont(target, new Uint8Array(await f.arrayBuffer()), f.name);
        }}
      />
    </div>
  );
}
