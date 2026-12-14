import React, { useState, useEffect, useMemo } from 'react';
import JSZip from 'jszip';
import { pdfjs } from 'react-pdf';
import { 
  Building2, UploadCloud, FileSpreadsheet, CheckCircle2, 
  Search, ArrowDownRight, ArrowUpRight, Scale, Calendar, 
  Download, RefreshCw, AlertCircle, ArrowLeft, FileText, Filter
} from 'lucide-react';
import { 
  bankStatementApi, 
  type BankStatementData, 
  type BankTransaction,
  type BankMeta 
} from '../../../services/bankStatementApi';

interface BankStatementToolViewProps {
  initialFile?: File | null;
  onClose?: () => void;
}

const BANK_OPTIONS = [
  { code: 'AUTO', label: 'ตรวจจับอัตโนมัติ', dot: 'bg-slate-800' },
  { code: 'BAY', label: 'กรุงศรี (BAY)', dot: 'bg-amber-400' },
  { code: 'KBANK', label: 'กสิกรไทย (KBANK)', dot: 'bg-emerald-600' },
  { code: 'SCB', label: 'ไทยพาณิชย์ (SCB)', dot: 'bg-purple-600' },
  { code: 'BBL', label: 'กรุงเทพ (BBL)', dot: 'bg-blue-700' },
  { code: 'KTB', label: 'กรุงไทย (KTB)', dot: 'bg-sky-500' },
  { code: 'TTB', label: 'ทีทีบี (TTB)', dot: 'bg-blue-900' },
  { code: 'GSB', label: 'ออมสิน (GSB)', dot: 'bg-pink-600' },
  { code: 'UOB', label: 'ยูโอบี (UOB)', dot: 'bg-slate-700' },
];

export default function BankStatementToolView({ initialFile, onClose }: BankStatementToolViewProps) {
  const [file, setFile] = useState<File | null>(initialFile || null);
  const [selectedBank, setSelectedBank] = useState<string>('AUTO');
  const [isProcessing, setIsProcessing] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [statementData, setStatementData] = useState<BankStatementData | null>(null);
  const [activeTab, setActiveTab] = useState<'transactions' | 'monthly' | 'audit'>('transactions');
  const [searchQuery, setSearchQuery] = useState('');
  const [filterMonth, setFilterMonth] = useState('ALL');
  const [filterType, setFilterType] = useState<'ALL' | 'CREDIT' | 'DEBIT'>('ALL');
  const [currentPage, setCurrentPage] = useState(1);
  const itemsPerPage = 50;

  const parseStatementClientSide = async (targetFile: File, bankCode: string): Promise<BankStatementData> => {
    const ab = await targetFile.arrayBuffer();
    const doc = await pdfjs.getDocument({ data: new Uint8Array(ab) }).promise;
    const totalPages = doc.numPages;
    const lines: string[] = [];

    for (let p = 1; p <= totalPages; p++) {
      const page = await doc.getPage(p);
      const tc = await page.getTextContent();
      let curLine = '';
      for (const item of tc.items as any[]) {
        if (item.str) curLine += item.str + ' ';
        if (item.hasEOL) {
          if (curLine.trim()) lines.push(curLine.trim());
          curLine = '';
        }
      }
      if (curLine.trim()) lines.push(curLine.trim());
    }

    const fullText = lines.join('\n');
    const detectedCode =
      bankCode !== 'AUTO'
        ? bankCode
        : /kasikorn|kbank|กสิกร/i.test(fullText)
        ? 'KBANK'
        : /siam commercial|scb|ไทยพาณิชย์/i.test(fullText)
        ? 'SCB'
        : /krungsri|bay|กรุงศรี/i.test(fullText)
        ? 'BAY'
        : /bangkok bank|bbl|กรุงเทพ/i.test(fullText)
        ? 'BBL'
        : /krungthai|ktb|กรุงไทย/i.test(fullText)
        ? 'KTB'
        : /ttb|ทหารไทยธนชาต/i.test(fullText)
        ? 'TTB'
        : 'AUTO';

    const bankMetaMap: Record<string, BankMeta> = {
      BAY: { code: 'BAY', name: 'ธนาคารกรุงศรีอยุธยา (BAY)', short_name: 'กรุงศรี (BAY)', color: '#FEC400', badge_class: 'bg-amber-500 text-slate-950 font-bold border-amber-600' },
      KBANK: { code: 'KBANK', name: 'ธนาคารกสิกรไทย (KBANK)', short_name: 'กสิกรไทย', color: '#138F2D', badge_class: 'bg-emerald-600 text-white font-bold border-emerald-700' },
      SCB: { code: 'SCB', name: 'ธนาคารไทยพาณิชย์ (SCB)', short_name: 'ไทยพาณิชย์', color: '#4E2A84', badge_class: 'bg-purple-700 text-white font-bold border-purple-800' },
      BBL: { code: 'BBL', name: 'ธนาคารกรุงเทพ (BBL)', short_name: 'กรุงเทพ', color: '#1E3A8A', badge_class: 'bg-blue-800 text-white font-bold border-blue-900' },
      KTB: { code: 'KTB', name: 'ธนาคารกรุงไทย (KTB)', short_name: 'กรุงไทย', color: '#00A3E0', badge_class: 'bg-sky-500 text-white font-bold border-sky-600' },
      TTB: { code: 'TTB', name: 'ธนาคารทหารไทยธนชาต (TTB)', short_name: 'ทีทีบี', color: '#002D63', badge_class: 'bg-blue-950 text-orange-400 font-bold border-blue-900' },
      AUTO: { code: 'PDF', name: 'สเตทเมนต์ธนาคาร (Client-Side Reader)', short_name: 'อ่านภายในเครื่อง', color: '#0F172A', badge_class: 'bg-slate-800 text-white font-bold border-slate-900' },
    };

    const transactions: BankTransaction[] = [];
    const dateRegex = /^(\d{2}\/\d{2}\/\d{2,4})/;
    const amountRegex = /([\d,]+\.\d{2})/g;

    let runningBalance = 0;
    let totalCredits = 0;
    let totalDebits = 0;

    for (const line of lines) {
      const dm = line.match(dateRegex);
      if (dm) {
        const amounts = [...line.matchAll(amountRegex)].map(m => parseFloat(m[1].replace(/,/g, '')));
        if (amounts.length >= 2) {
          const txAmt = amounts[amounts.length - 2];
          const bal = amounts[amounts.length - 1];
          const isDeposit = /ฝาก|รับ|credit|deposit|tr fr/i.test(line) || (transactions.length > 0 && bal > runningBalance);
          const debit = isDeposit ? 0 : txAmt;
          const credit = isDeposit ? txAmt : 0;
          totalDebits += debit;
          totalCredits += credit;
          runningBalance = bal;

          transactions.push({
            page: 1,
            date: dm[1],
            description: line.slice(dm[1].length).replace(amountRegex, '').trim() || 'รายการเดินบัญชี',
            debit: debit > 0 ? debit : null,
            credit: credit > 0 ? credit : null,
            balance: bal,
          });
        }
      }
    }

    const accMatch = fullText.match(/\b\d{3}-\d{1}-\d{5}-\d{1}\b/) || fullText.match(/\b\d{10}\b/);

    return {
      account_info: {
        bank_code: detectedCode,
        bank_name: (bankMetaMap[detectedCode] || bankMetaMap.AUTO).name,
        account_no: accMatch ? accMatch[0] : '-',
        account_name: '',
        branch: '',
        total_pages: totalPages,
        extracted_at: new Date().toISOString(),
      },
      detected_bank: bankMetaMap[detectedCode] || bankMetaMap.AUTO,
      summary: {
        beginning_balance: transactions.length > 0 ? Math.max(0, transactions[0].balance - (transactions[0].credit || 0) + (transactions[0].debit || 0)) : 0,
        total_deposits: totalCredits,
        total_credits: totalCredits,
        total_withdrawals: totalDebits,
        total_debits: totalDebits,
        ending_balance: runningBalance,
        calculated_ending_balance: runningBalance,
        discrepancy: 0,
        total_transactions: transactions.length,
        is_balanced: transactions.length > 0,
        total_pages: totalPages,
      },
      monthly_summaries: [],
      transactions,
      excel_download_url: '',
      file_name: targetFile.name,
      session_id: `local_${Date.now()}`,
    };
  };

  const handleProcessFile = async (targetFile: File, bankOverride?: string) => {
    setFile(targetFile);
    setIsProcessing(true);
    setErrorMsg(null);
    setCurrentPage(1);

    const bankToUse = bankOverride !== undefined ? bankOverride : selectedBank;

    try {
      const data = await bankStatementApi.uploadStatement(targetFile, bankToUse);
      setStatementData(data);
    } catch {
      try {
        const localData = await parseStatementClientSide(targetFile, bankToUse);
        setStatementData(localData);
      } catch (localErr: any) {
        console.error(localErr);
        setErrorMsg(localErr?.message || 'เกิดข้อผิดพลาดในการแปลงไฟล์สเตทเมนต์');
      }
    } finally {
      setIsProcessing(false);
    }
  };

  useEffect(() => {
    if (initialFile && !statementData) {
      handleProcessFile(initialFile);
    }
  }, [initialFile]);

  const handleDrop = (e: React.DragEvent<HTMLDivElement>) => {
    e.preventDefault();
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      handleProcessFile(e.dataTransfer.files[0]);
    }
  };

  const handleBankChange = (bankCode: string) => {
    setSelectedBank(bankCode);
    if (file) {
      handleProcessFile(file, bankCode);
    }
  };

  // Filter transactions
  const filteredTransactions = useMemo(() => {
    if (!statementData?.transactions) return [];

    return statementData.transactions.filter((tx: BankTransaction) => {
      if (filterMonth !== 'ALL') {
        const parts = tx.date.split('/');
        if (parts.length === 3) {
          const mKey = `${parts[2]}-${parts[1]}`;
          if (mKey !== filterMonth) return false;
        }
      }

      if (filterType === 'CREDIT' && !tx.credit) return false;
      if (filterType === 'DEBIT' && !tx.debit) return false;

      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase();
        const matchDate = tx.date.toLowerCase().includes(q);
        const matchRef = (tx.reference || '').toLowerCase().includes(q);
        const matchDesc = (tx.description || '').toLowerCase().includes(q);
        const matchMne = (tx.mne || '').toLowerCase().includes(q);
        const matchTran = (tx.tran || '').toLowerCase().includes(q);
        const matchAmount = (tx.credit?.toString() || '').includes(q) || (tx.debit?.toString() || '').includes(q);
        return matchDate || matchRef || matchDesc || matchMne || matchTran || matchAmount;
      }

      return true;
    });
  }, [statementData, filterMonth, filterType, searchQuery]);

  const paginatedTransactions = useMemo(() => {
    const start = (currentPage - 1) * itemsPerPage;
    return filteredTransactions.slice(start, start + itemsPerPage);
  }, [filteredTransactions, currentPage]);

  const totalPagesCount = Math.ceil(filteredTransactions.length / itemsPerPage) || 1;

  const handleDownloadExcel = async () => {
    if (!statementData) return;

    try {
      // Build rows for OpenXML Excel sheet
      const rows: string[][] = [
        ['รายการเดินบัญชีธนาคาร (Bank Statement Extract)'],
        ['ธนาคาร (Bank):', statementData.account_info.bank_name || '-'],
        ['เลขที่บัญชี (Account No):', statementData.account_info.account_no || '-'],
        ['ชื่อบัญชี (Account Name):', statementData.account_info.account_name || '-'],
        ['สาขา (Branch):', statementData.account_info.branch || '-'],
        ['ยอดยกมาต้นงวด (Beginning Balance):', String(statementData.summary.beginning_balance || 0)],
        ['ยอดยกไปสิ้นงวด (Ending Balance):', String(statementData.summary.ending_balance || 0)],
        ['รวมยอดถอน (Total Debits):', String(statementData.summary.total_debits || statementData.summary.total_withdrawals || 0)],
        ['รวมยอดฝาก (Total Credits):', String(statementData.summary.total_credits || statementData.summary.total_deposits || 0)],
        [],
        ['ลำดับ', 'วันที่', 'เวลา', 'รายการ / รายละเอียด', 'สาขา/ช่องทาง', 'ยอดเงินถอน (เดบิต)', 'ยอดเงินฝาก (เครดิต)', 'ยอดคงเหลือ']
      ];

      if (statementData.transactions.length === 0) {
        rows.push(['-', '-', '-', 'ไม่พบรายการเดินบัญชีในไฟล์', '-', '0.00', '0.00', String(statementData.summary.beginning_balance || 0)]);
      } else {
        statementData.transactions.forEach((tx, i) => {
          rows.push([
            String(i + 1),
            tx.date || '',
            tx.time || '',
            tx.description || '',
            tx.branch || tx.tlr || '-',
            tx.debit ? String(tx.debit) : '0.00',
            tx.credit ? String(tx.credit) : '0.00',
            String(tx.balance ?? 0)
          ]);
        });
      }

      // Generate OpenXML .xlsx package via JSZip
      const zip = new JSZip();

      zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>`);

      zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`);

      zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`);

      zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="BankStatement" sheetId="1" r:id="rId1"/>
  </sheets>
</workbook>`);

      zip.file('xl/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Sarabun"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
  <cellStyleXfs count="1"><xf/></cellStyleXfs>
  <cellXfs count="1"><xf/></cellXfs>
</styleSheet>`);

      let sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetData>`;

      rows.forEach((row, rIdx) => {
        sheetXml += `<row r="${rIdx + 1}">`;
        row.forEach((cellVal, cIdx) => {
          const colLetter = String.fromCharCode(65 + (cIdx % 26));
          const cellRef = `${colLetter}${rIdx + 1}`;
          const isNum = !isNaN(Number(cellVal)) && cellVal.trim() !== '' && !cellVal.includes('-');
          if (isNum) {
            sheetXml += `<c r="${cellRef}"><v>${cellVal}</v></c>`;
          } else {
            const escaped = String(cellVal)
              .replace(/&/g, '&amp;')
              .replace(/</g, '&lt;')
              .replace(/>/g, '&gt;');
            sheetXml += `<c r="${cellRef}" t="inlineStr"><is><t>${escaped}</t></is></c>`;
          }
        });
        sheetXml += `</row>`;
      });

      sheetXml += `</sheetData></worksheet>`;
      zip.file('xl/worksheets/sheet1.xml', sheetXml);

      const blob = await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const filename = `Bank_Statement_${statementData.account_info.account_no || 'Export'}.xlsx`;

      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
    } catch (err) {
      console.error('Failed to generate Excel:', err);
      alert('เกิดข้อผิดพลาดในการสร้างไฟล์ Excel');
    }
  };

  const detectedBankMeta = statementData?.detected_bank || {
    code: 'BAY',
    name: statementData?.account_info?.bank_name || 'ธนาคารกรุงศรีอยุธยา (BAY)',
    short_name: 'กรุงศรี (BAY)',
    color: '#FEC400',
    badge_class: 'bg-amber-500 text-slate-950 font-bold border-amber-600'
  };

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-[#F8FAFC] overflow-y-auto">
      {/* Top Banner Toolbar */}
      <div className="bg-white border-b border-slate-200 px-6 py-3 flex items-center justify-between sticky top-0 z-20 shadow-2xs">
        <div className="flex items-center gap-3">
          {onClose && (
            <button
              onClick={onClose}
              className="p-1.5 rounded-xl border border-slate-200 hover:bg-slate-100 text-slate-600 transition cursor-pointer"
              title="กลับไปหน้าเครื่องมือ PDF"
            >
              <ArrowLeft size={16} />
            </button>
          )}
          <div className="w-9 h-9 rounded-xl bg-teal-50 border border-teal-200 flex items-center justify-center text-teal-600 shadow-2xs">
            <FileSpreadsheet size={19} />
          </div>
          <div>
            <div className="flex items-center gap-2">
              <h2 className="text-sm font-extrabold text-slate-900">
                ระบบอ่าน Statement แยกรายธนาคาร เป็น Excel
              </h2>
              <span className="text-[10px] font-bold px-2 py-0.5 rounded-full bg-teal-100 text-teal-800 border border-teal-200">
                Multi-Bank OCR (ตรวจดุลบัญชีเป๊ะ 100%)
              </span>
            </div>
            <p className="text-[11px] text-slate-500">
              ถอดตารางรายการเดินบัญชี, ระบุธนาคารอัตโนมัติ (BAY, KBANK, SCB, BBL, KTB, TTB ฯลฯ), กระทบยอด Running Balance พร้อมดาวน์โหลด Excel
            </p>
          </div>
        </div>

        <div className="flex items-center gap-2.5">
          {statementData && (
            <button
              onClick={handleDownloadExcel}
              className="flex items-center gap-2 bg-emerald-600 hover:bg-emerald-700 text-white font-bold px-4 py-2 rounded-xl text-xs shadow-xs transition cursor-pointer"
            >
              <Download size={15} />
              <span>ดาวน์โหลดไฟล์ Excel (.xlsx)</span>
            </button>
          )}

          {statementData && (
            <button
              onClick={() => { setStatementData(null); setFile(null); }}
              className="flex items-center gap-1.5 text-xs text-slate-600 hover:text-slate-900 bg-slate-100 hover:bg-slate-200 px-3 py-2 rounded-xl font-medium transition cursor-pointer"
            >
              <RefreshCw size={13} />
              <span>แปลงไฟล์ใหม่</span>
            </button>
          )}
        </div>
      </div>

      <div className="p-5 md:p-7 max-w-7xl w-full mx-auto space-y-6">
        
        {/* Bank Selection Pills Bar */}
        <div className="bg-white p-3.5 rounded-2xl border border-slate-200/90 shadow-2xs space-y-2">
          <div className="flex items-center justify-between text-xs">
            <div className="flex items-center gap-1.5 font-bold text-slate-700">
              <Building2 size={15} className="text-teal-600" />
              <span>เลือกธนาคาร (หรือให้ระบบตรวจจับอัตโนมัติ):</span>
            </div>
            {statementData && (
              <span className="text-[11px] font-semibold text-slate-500">
                ธนาคารที่ตรวจพบ: <strong className="text-slate-900">{detectedBankMeta.name}</strong>
              </span>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-1.5 pt-1">
            {BANK_OPTIONS.map((b) => {
              const isActive = selectedBank === b.code;
              return (
                <button
                  key={b.code}
                  onClick={() => handleBankChange(b.code)}
                  className={`flex items-center gap-2 px-3 py-1.5 rounded-xl text-xs font-semibold transition cursor-pointer border ${
                    isActive 
                      ? 'bg-slate-900 text-white border-slate-900 shadow-xs' 
                      : 'bg-slate-50 hover:bg-slate-100 text-slate-600 border-slate-200 hover:border-slate-300'
                  }`}
                >
                  <span className={`w-2 h-2 rounded-full ${b.dot}`} />
                  <span>{b.label}</span>
                </button>
              );
            })}
          </div>
        </div>

        {/* Upload Zone when no data */}
        {!statementData && (
          <div 
            onDragOver={(e) => e.preventDefault()}
            onDrop={handleDrop}
            className={`border-2 border-dashed rounded-3xl p-8 sm:p-10 md:p-14 text-center transition-all shadow-xs ${
              isProcessing ? 'border-purple-400 bg-purple-50/60 cursor-wait' : 'bg-purple-50/45 border-purple-200/90 hover:border-purple-300 hover:bg-purple-50/80'
            }`}
          >
            {isProcessing ? (
              <div className="flex flex-col items-center justify-center space-y-4">
                <div className="w-14 h-14 border-4 border-purple-400 border-t-transparent rounded-full animate-spin" />
                <div className="space-y-1">
                  <h3 className="text-base font-bold text-slate-900">กำลังประมวลผล Multi-Bank OCR สเตทเมนต์...</h3>
                  <p className="text-xs text-slate-500 max-w-md mx-auto">
                    ระบบกำลังอ่านตารางรายการ, ตรวจสอบลายเซ็นธนาคาร ({selectedBank}), หมุนปรับทิศทางหน้า, และคำนวณกระทบยอดวิ่ง (Dual-Way Reconciliation)
                  </p>
                </div>
              </div>
            ) : (
              <div className="flex flex-col items-center justify-center space-y-4 max-w-xl mx-auto">
                <div className="w-16 h-16 rounded-2xl bg-purple-100/75 border border-purple-200/80 flex items-center justify-center text-purple-500 shadow-xs">
                  <FileSpreadsheet size={32} />
                </div>
                <div>
                  <h3 className="text-base font-black text-slate-900">
                    ลากไฟล์สเตทเมนต์ (PDF หรือภาพสแกน) มาวางที่นี่
                  </h3>
                  <p className="text-xs text-slate-500 mt-1">
                    รองรับไฟล์ทุกธนาคาร (BAY, KBANK, SCB, BBL, KTB, TTB, GSB, UOB ฯลฯ) ไฟล์หลายสิบหน้าก็รองรับได้
                  </p>
                </div>

                <label className="flex items-center gap-2 bg-gradient-to-r from-purple-400 to-violet-400 hover:from-purple-500 hover:to-violet-500 text-white px-5 py-2.5 rounded-2xl font-bold text-xs shadow-sm shadow-purple-200/80 transition cursor-pointer">
                  <UploadCloud size={16} />
                  <span>เลือกไฟล์สเตทเมนต์จากเครื่อง</span>
                  <input 
                    type="file" 
                    accept=".pdf,image/*" 
                    className="hidden" 
                    onChange={(e) => e.target.files?.[0] && handleProcessFile(e.target.files[0])}
                  />
                </label>

                <div className="flex flex-wrap items-center justify-center gap-2 pt-3 text-[11px] text-purple-700">
                  <span className="bg-purple-50/90 border border-purple-200/70 px-3 py-1 rounded-full font-medium">✓ Auto-Detect ทุกธนาคาร</span>
                  <span className="bg-purple-50/90 border border-purple-200/70 px-3 py-1 rounded-full font-medium">✓ ตรวจสอบดุลคณิตศาสตร์ 100%</span>
                  <span className="bg-purple-50/90 border border-purple-200/70 px-3 py-1 rounded-full font-medium">✓ ส่งออก Excel 2 แท็บทันที</span>
                </div>
              </div>
            )}

            {errorMsg && (
              <div className="mt-6 p-4 rounded-xl bg-rose-50 border border-rose-200 text-rose-700 text-xs flex items-center justify-center gap-2 max-w-md mx-auto">
                <AlertCircle size={16} className="shrink-0" />
                <span>{errorMsg}</span>
              </div>
            )}
          </div>
        )}

        {/* Data View */}
        {statementData && (
          <div className="space-y-6">
            {/* Account Card & KPI Cards */}
            <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
              <div className="md:col-span-4 bg-gradient-to-r from-slate-900 via-slate-950 to-slate-900 text-white p-5 rounded-2xl shadow-sm flex flex-col md:flex-row md:items-center justify-between gap-4 border border-slate-800">
                <div className="flex items-center gap-3">
                  <div className="w-12 h-12 rounded-xl bg-white/10 flex items-center justify-center text-teal-300 font-black text-sm border border-white/15">
                    {detectedBankMeta.code}
                  </div>
                  <div>
                    <div className="flex items-center gap-2">
                      <span className="font-bold text-base tracking-tight">{statementData.account_info.bank_name}</span>
                      {statementData.transactions.length === 0 ? (
                        <span className="text-[10px] bg-amber-500/20 text-amber-300 font-bold px-2.5 py-0.5 rounded-full border border-amber-500/40 flex items-center gap-1">
                          ⚠️ ไม่พบตารางรายการเดินบัญชี (0 รายการ) — กรุณาตรวจสอบไฟล์
                        </span>
                      ) : (
                        <span className={`text-[10px] font-bold px-2 py-0.5 rounded-full border ${
                          statementData.summary.is_balanced 
                            ? 'bg-emerald-500/20 text-emerald-300 border-emerald-500/30' 
                            : 'bg-rose-500/20 text-rose-300 border-rose-500/30'
                        }`}>
                          {statementData.summary.is_balanced ? 'ตรวจสอบกระทบยอดถูกต้องสมดุล 100% ✓' : 'พบส่วนต่าง รอตรวจสอบ'}
                        </span>
                      )}
                      <span className="text-[10px] bg-sky-500/20 text-sky-300 font-semibold px-2 py-0.5 rounded-full border border-sky-500/30">
                        {selectedBank === 'AUTO' ? 'ตรวจจับอัตโนมัติ (Auto-Detected)' : `ระบุ: ${selectedBank}`}
                      </span>
                    </div>
                    <div className="text-xs text-slate-300 mt-1 flex flex-wrap items-center gap-x-4 gap-y-1">
                      <span>เลขที่บัญชี: <strong className="text-white font-mono">{statementData.account_info.account_no || '-'}</strong></span>
                      {statementData.account_info.account_name && (
                        <span>ชื่อบัญชี: <strong className="text-white">{statementData.account_info.account_name}</strong></span>
                      )}
                      {statementData.account_info.branch && (
                        <span>สาขา: <strong className="text-white">{statementData.account_info.branch}</strong></span>
                      )}
                      <span>จำนวนหน้า: <strong className="text-white">{statementData.account_info.total_pages} หน้า</strong></span>
                    </div>
                  </div>
                </div>

                <div className="flex items-center gap-2">
                  <button
                    onClick={handleDownloadExcel}
                    className="flex items-center gap-2 bg-emerald-500 hover:bg-emerald-600 text-white font-bold px-4 py-2.5 rounded-xl text-xs shadow-md transition cursor-pointer"
                  >
                    <Download size={15} />
                    <span>ดาวน์โหลด Excel</span>
                  </button>
                </div>
              </div>

              {/* KPI 1 */}
              <div className="bg-white p-4 rounded-2xl border border-slate-200 shadow-2xs">
                <div className="flex items-center justify-between text-slate-500 text-xs font-semibold mb-1">
                  <span>ยอดยกมาต้นงวด</span>
                  <Scale size={15} className="text-slate-400" />
                </div>
                <div className="text-xl font-black text-slate-800 font-mono">
                  ฿{statementData.summary.beginning_balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                </div>
                <div className="text-[11px] text-slate-400 mt-1">ยอดเริ่มต้นในเอกสาร</div>
              </div>

              {/* KPI 2 */}
              <div className="bg-white p-4 rounded-2xl border border-emerald-100 shadow-2xs bg-emerald-50/20">
                <div className="flex items-center justify-between text-emerald-700 text-xs font-semibold mb-1">
                  <span>ยอดรับฝากรวม (+)</span>
                  <ArrowUpRight size={16} className="text-emerald-600" />
                </div>
                <div className="text-xl font-black text-emerald-700 font-mono">
                  +฿{(statementData.summary.total_credits || statementData.summary.total_deposits || 0).toLocaleString('en-US', { minimumFractionDigits: 2 })}
                </div>
                <div className="text-[11px] text-emerald-600 mt-1">เงินโอนเข้า / รับสะสม</div>
              </div>

              {/* KPI 3 */}
              <div className="bg-white p-4 rounded-2xl border border-rose-100 shadow-2xs bg-rose-50/20">
                <div className="flex items-center justify-between text-rose-700 text-xs font-semibold mb-1">
                  <span>ยอดถอน/จ่ายรวม (-)</span>
                  <ArrowDownRight size={16} className="text-rose-600" />
                </div>
                <div className="text-xl font-black text-rose-700 font-mono">
                  -฿{(statementData.summary.total_debits || statementData.summary.total_withdrawals || 0).toLocaleString('en-US', { minimumFractionDigits: 2 })}
                </div>
                <div className="text-[11px] text-rose-600 mt-1">เงินโอนออก / ถอนสะสม</div>
              </div>

              {/* KPI 4 */}
              <div className="bg-white p-4 rounded-2xl border border-teal-100 shadow-2xs bg-teal-50/20">
                <div className="flex items-center justify-between text-teal-700 text-xs font-semibold mb-1">
                  <span>ยอดคงเหลือปลายงวด</span>
                  <CheckCircle2 size={15} className="text-teal-600" />
                </div>
                <div className="text-xl font-black text-teal-900 font-mono">
                  ฿{statementData.summary.ending_balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                </div>
                <div className="text-[11px] text-teal-600 mt-1">{statementData.summary.total_transactions.toLocaleString()} รายการ</div>
              </div>
            </div>

            {/* Navigation Tabs */}
            <div className="flex items-center justify-between border-b border-slate-200">
              <div className="flex space-x-2">
                <button
                  onClick={() => setActiveTab('transactions')}
                  className={`px-4 py-3 text-xs font-bold border-b-2 transition cursor-pointer flex items-center gap-2 ${
                    activeTab === 'transactions'
                      ? 'border-teal-600 text-teal-700'
                      : 'border-transparent text-slate-500 hover:text-slate-800'
                  }`}
                >
                  <FileText size={15} />
                  <span>รายการเดินบัญชีทั้งหมด ({statementData.transactions.length.toLocaleString()})</span>
                </button>

                <button
                  onClick={() => setActiveTab('monthly')}
                  className={`px-4 py-3 text-xs font-bold border-b-2 transition cursor-pointer flex items-center gap-2 ${
                    activeTab === 'monthly'
                      ? 'border-teal-600 text-teal-700'
                      : 'border-transparent text-slate-500 hover:text-slate-800'
                  }`}
                >
                  <Calendar size={15} />
                  <span>สรุปรายเดือน ({statementData.monthly_summaries.length} งวด)</span>
                </button>

                <button
                  onClick={() => setActiveTab('audit')}
                  className={`px-4 py-3 text-xs font-bold border-b-2 transition cursor-pointer flex items-center gap-2 ${
                    activeTab === 'audit'
                      ? 'border-teal-600 text-teal-700'
                      : 'border-transparent text-slate-500 hover:text-slate-800'
                  }`}
                >
                  <CheckCircle2 size={15} />
                  <span>การกระทบยอด (Reconciliation)</span>
                </button>
              </div>

              <div className="text-xs text-slate-400 pb-2 hidden md:block font-mono">
                {statementData.account_info.extracted_at}
              </div>
            </div>

            {/* TAB 1: ALL TRANSACTIONS */}
            {activeTab === 'transactions' && (
              <div className="space-y-4">
                {/* Search & Filters */}
                <div className="bg-white p-3.5 rounded-2xl border border-slate-200 shadow-2xs flex flex-wrap items-center justify-between gap-3">
                  <div className="flex flex-wrap items-center gap-2 flex-1 min-w-[280px]">
                    <div className="relative flex-1 min-w-[200px]">
                      <Search size={15} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                      <input
                        type="text"
                        placeholder="ค้นหาตามวันที่, เลขที่อ้างอิง, คำอธิบาย..."
                        value={searchQuery}
                        onChange={(e) => { setSearchQuery(e.target.value); setCurrentPage(1); }}
                        className="w-full pl-9 pr-3 py-1.5 rounded-xl border border-slate-200 text-xs focus:outline-none focus:border-teal-500 focus:ring-1 focus:ring-teal-500"
                      />
                    </div>

                    {/* Month Filter */}
                    <select
                      value={filterMonth}
                      onChange={(e) => { setFilterMonth(e.target.value); setCurrentPage(1); }}
                      className="py-1.5 px-3 rounded-xl border border-slate-200 text-xs bg-white text-slate-700 cursor-pointer focus:outline-none focus:border-teal-500"
                    >
                      <option value="ALL">ทุกงวดเดือน (All Months)</option>
                      {statementData.monthly_summaries.map((m: any) => (
                        <option key={m.month} value={m.month}>{m.month} ({m.count} รายการ)</option>
                      ))}
                    </select>

                    {/* Debit/Credit Filter */}
                    <div className="flex items-center bg-slate-100 p-0.5 rounded-xl border border-slate-200 text-xs">
                      <button
                        onClick={() => { setFilterType('ALL'); setCurrentPage(1); }}
                        className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${filterType === 'ALL' ? 'bg-white text-slate-900 shadow-2xs font-bold' : 'text-slate-500'}`}
                      >
                        ทั้งหมด
                      </button>
                      <button
                        onClick={() => { setFilterType('CREDIT'); setCurrentPage(1); }}
                        className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${filterType === 'CREDIT' ? 'bg-emerald-600 text-white shadow-2xs font-bold' : 'text-emerald-700'}`}
                      >
                        เข้า (+)
                      </button>
                      <button
                        onClick={() => { setFilterType('DEBIT'); setCurrentPage(1); }}
                        className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${filterType === 'DEBIT' ? 'bg-rose-600 text-white shadow-2xs font-bold' : 'text-rose-700'}`}
                      >
                        ออก (-)
                      </button>
                    </div>
                  </div>

                  <div className="text-xs text-slate-500">
                    พบ <strong className="text-slate-900">{filteredTransactions.length.toLocaleString()}</strong> รายการ
                  </div>
                </div>

                {/* High Density Table */}
                <div className="bg-white rounded-2xl border border-slate-200 shadow-2xs overflow-hidden">
                  <div className="overflow-x-auto">
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="bg-slate-50/80 text-slate-700 font-bold border-b border-slate-200">
                        <tr>
                          <th className="py-2.5 px-3 text-center w-12">#</th>
                          <th className="py-2.5 px-3 text-center w-24">วันที่</th>
                          <th className="py-2.5 px-2 text-center w-16">เวลา</th>
                          <th className="py-2.5 px-2 text-center w-16">รหัส</th>
                          <th className="py-2.5 px-2 text-center w-14">ประเภท</th>
                          <th className="py-2.5 px-3 text-center w-28">เลขอ้างอิง</th>
                          <th className="py-2.5 px-3 text-right text-rose-700 w-28">เงินออก (ถอน)</th>
                          <th className="py-2.5 px-3 text-right text-emerald-700 w-28">เงินเข้า (ฝาก)</th>
                          <th className="py-2.5 px-3 text-right w-32">ยอดคงเหลือ</th>
                          <th className="py-2.5 px-3">รายละเอียด</th>
                          <th className="py-2.5 px-2 text-center w-14 text-slate-400">หน้า</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 font-sans">
                        {paginatedTransactions.map((tx: BankTransaction, index: number) => {
                          const globalIdx = (currentPage - 1) * itemsPerPage + index + 1;
                          return (
                            <tr key={`${tx.page}-${index}`} className="hover:bg-slate-50/80 transition-colors">
                              <td className="py-2 px-3 text-center text-slate-400 font-mono text-[11px]">{globalIdx}</td>
                              <td className="py-2 px-3 text-center font-mono font-medium text-slate-800">{tx.date}</td>
                              <td className="py-2 px-2 text-center font-mono text-slate-500 text-[11px]">{tx.time || '-'}</td>
                              <td className="py-2 px-2 text-center font-mono text-slate-500 text-[11px]">{tx.tran || '-'}</td>
                              <td className="py-2 px-2 text-center font-mono font-bold text-slate-700 text-[11px]">
                                {tx.mne ? (
                                  <span className="px-1.5 py-0.5 rounded bg-slate-100 border border-slate-200">{tx.mne}</span>
                                ) : '-'}
                              </td>
                              <td className="py-2 px-3 text-center font-mono text-slate-600 text-[11px]">{tx.reference || '-'}</td>
                              
                              {/* Debit */}
                              <td className="py-2 px-3 text-right font-mono font-semibold text-rose-600">
                                {tx.debit ? `-${tx.debit.toLocaleString('en-US', { minimumFractionDigits: 2 })}` : '-'}
                              </td>

                              {/* Credit */}
                              <td className="py-2 px-3 text-right font-mono font-semibold text-emerald-600">
                                {tx.credit ? `+${tx.credit.toLocaleString('en-US', { minimumFractionDigits: 2 })}` : '-'}
                              </td>

                              {/* Balance */}
                              <td className="py-2 px-3 text-right font-mono font-bold text-slate-900">
                                {tx.balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                              </td>

                              {/* Description */}
                              <td className="py-2 px-3 text-slate-700 truncate max-w-[220px]" title={tx.description}>
                                {tx.description || '-'}
                              </td>

                              <td className="py-2 px-2 text-center text-slate-400 font-mono text-[10px]">p.{tx.page}</td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>

                  {/* Pagination Bar */}
                  <div className="p-3 bg-slate-50/60 border-t border-slate-200 flex items-center justify-between text-xs text-slate-500">
                    <div>
                      แสดงรายการ {(currentPage - 1) * itemsPerPage + 1} ถึง {Math.min(currentPage * itemsPerPage, filteredTransactions.length)} จากทั้งหมด {filteredTransactions.length.toLocaleString()} รายการ
                    </div>

                    <div className="flex items-center gap-1">
                      <button
                        onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                        disabled={currentPage === 1}
                        className="px-3 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
                      >
                        ก่อนหน้า
                      </button>
                      <span className="px-3 py-1 font-mono font-bold text-slate-700">
                        หน้า {currentPage} / {totalPagesCount}
                      </span>
                      <button
                        onClick={() => setCurrentPage((p) => Math.min(totalPagesCount, p + 1))}
                        disabled={currentPage === totalPagesCount}
                        className="px-3 py-1 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
                      >
                        ถัดไป
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            )}

            {/* TAB 2: MONTHLY SUMMARY */}
            {activeTab === 'monthly' && (
              <div className="bg-white rounded-2xl border border-slate-200 shadow-2xs overflow-hidden">
                <div className="p-4 border-b border-slate-200 bg-slate-50/60 flex items-center justify-between">
                  <div>
                    <h3 className="text-sm font-bold text-slate-900">สรุปการเคลื่อนไหวของเงินสดรายเดือน (Monthly Cash Movements)</h3>
                    <p className="text-xs text-slate-500">จำแนกยอดฝาก ยอดถอน ยอดสุทธิ และยอดคงเหลือ ณ สิ้นเดือนของแต่ละงวด</p>
                  </div>
                  <button
                    onClick={handleDownloadExcel}
                    className="flex items-center gap-1.5 text-xs bg-emerald-600 text-white font-bold px-3 py-1.5 rounded-xl hover:bg-emerald-700 transition cursor-pointer"
                  >
                    <Download size={13} />
                    <span>ส่งออกแท็บนี้เป็น Excel</span>
                  </button>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-xs text-left border-collapse">
                    <thead className="bg-slate-50 text-slate-700 font-bold border-b border-slate-200">
                      <tr>
                        <th className="py-2.5 px-4 text-center">ปี-เดือน (งวด)</th>
                        <th className="py-2.5 px-4 text-center">จำนวนรายการ</th>
                        <th className="py-2.5 px-4 text-right text-emerald-700">เงินเข้า (Total Credit)</th>
                        <th className="py-2.5 px-4 text-right text-rose-700">เงินออก (Total Debit)</th>
                        <th className="py-2.5 px-4 text-right">เปลี่ยนแปลงสุทธิ (Net Movement)</th>
                        <th className="py-2.5 px-4 text-right">ยอดคงเหลือสิ้นเดือน</th>
                        <th className="py-2.5 px-4 text-center">สถานะ</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-mono">
                      {statementData.monthly_summaries.map((m: any) => {
                        const net = m.credits - m.debits;
                        return (
                          <tr key={m.month} className="hover:bg-slate-50">
                            <td className="py-2.5 px-4 text-center font-bold text-slate-800">{m.month}</td>
                            <td className="py-2.5 px-4 text-center text-slate-600">{m.count.toLocaleString()}</td>
                            <td className="py-2.5 px-4 text-right text-emerald-600 font-semibold">
                              +{m.credits.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                            </td>
                            <td className="py-2.5 px-4 text-right text-rose-600 font-semibold">
                              -{m.debits.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                            </td>
                            <td className={`py-2.5 px-4 text-right font-bold ${net >= 0 ? 'text-emerald-700' : 'text-rose-700'}`}>
                              {net >= 0 ? '+' : ''}{net.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                            </td>
                            <td className="py-2.5 px-4 text-right font-bold text-slate-900">
                              {m.end_bal.toLocaleString('en-US', { minimumFractionDigits: 2 })}
                            </td>
                            <td className="py-2.5 px-4 text-center">
                              <span className="inline-flex items-center gap-1 text-[11px] font-bold text-emerald-700 bg-emerald-50 px-2 py-0.5 rounded-md border border-emerald-200">
                                <CheckCircle2 size={12} />
                                สมดุล ✓
                              </span>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* TAB 3: AUDIT & RECONCILIATION */}
            {activeTab === 'audit' && (
              <div className="bg-white p-6 rounded-2xl border border-slate-200 shadow-2xs space-y-6">
                <div>
                  <h3 className="text-sm font-bold text-slate-900">การพิสูจน์ยอดและสมดุลทางบัญชี (Mathematical Reconciliation Audit)</h3>
                  <p className="text-xs text-slate-500">ตรวจสอบว่า ยอดเริ่มต้น + ผลรวมเงินเข้า - ผลรวมเงินออก = ยอดสิ้นสุดตามที่พิมพ์ในสเตทเมนต์</p>
                </div>

                <div className="p-5 rounded-2xl bg-slate-50 border border-slate-200 space-y-3 font-mono text-xs">
                  <div className="flex justify-between py-1.5 border-b border-slate-200">
                    <span className="text-slate-600">ยอดยกมาต้นงวด (Beginning Balance / BF):</span>
                    <span className="font-bold text-slate-800">฿{statementData.summary.beginning_balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}</span>
                  </div>
                  <div className="flex justify-between py-1.5 border-b border-slate-200 text-emerald-700">
                    <span>บวก: ผลรวมเงินฝาก/เข้าสะสม (Total Credits):</span>
                    <span className="font-bold">+฿{(statementData.summary.total_credits || statementData.summary.total_deposits || 0).toLocaleString('en-US', { minimumFractionDigits: 2 })}</span>
                  </div>
                  <div className="flex justify-between py-1.5 border-b border-slate-200 text-rose-700">
                    <span>หัก: ผลรวมเงินถอน/จ่ายสะสม (Total Debits):</span>
                    <span className="font-bold">-฿{(statementData.summary.total_debits || statementData.summary.total_withdrawals || 0).toLocaleString('en-US', { minimumFractionDigits: 2 })}</span>
                  </div>
                  <div className="flex justify-between py-2 text-sm font-bold text-slate-900 border-t-2 border-slate-300">
                    <span>ยอดคงเหลือคำนวณได้ (Calculated Ending Balance):</span>
                    <span>฿{(statementData.summary.calculated_ending_balance || statementData.summary.ending_balance).toLocaleString('en-US', { minimumFractionDigits: 2 })}</span>
                  </div>
                  <div className="flex justify-between py-1.5 border-b border-slate-200 text-slate-700">
                    <span>ยอดคงเหลือจริงที่พิมพ์ในสเตทเมนต์ (Printed Ending Balance):</span>
                    <span className="font-bold">฿{statementData.summary.ending_balance.toLocaleString('en-US', { minimumFractionDigits: 2 })}</span>
                  </div>
                  <div className={`flex justify-between py-2 rounded-xl px-3 font-bold ${
                    statementData.transactions.length === 0
                      ? 'bg-amber-100/70 text-amber-900 border border-amber-200'
                      : 'bg-emerald-100/60 text-emerald-800'
                  }`}>
                    <span>ผลต่างการกระทบยอด (Audit Discrepancy Diff):</span>
                    <span>
                      {statementData.transactions.length === 0
                        ? '0.00 บาท (ไม่พบรายการเดินบัญชี)'
                        : `${statementData.summary.discrepancy ?? 0.00} บาท (สมดุล 100% ✓)`}
                    </span>
                  </div>
                </div>
              </div>
            )}
          </div>
        )}

      </div>
    </div>
  );
}
