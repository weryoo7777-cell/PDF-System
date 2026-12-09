import axios from 'axios';

const getBaseUrl = () => {
  const host = typeof window !== 'undefined' ? window.location.hostname : 'localhost';
  return `http://${host}:8000/api/bank-statement`;
};

export interface BankMeta {
  code: string;
  name: string;
  short_name: string;
  color: string;
  badge_class: string;
}

export interface BankAccountInfo {
  bank_code?: string;
  bank_name: string;
  short_name?: string;
  badge_class?: string;
  color?: string;
  account_no: string;
  account_name: string;
  branch: string;
  total_pages: number;
  extracted_at: string;
}

export interface StatementSummary {
  beginning_balance: number;
  total_deposits?: number;
  total_credits?: number;
  total_withdrawals?: number;
  total_debits?: number;
  net_movement?: number;
  ending_balance: number;
  calculated_ending_balance?: number;
  discrepancy?: number;
  total_transactions: number;
  is_balanced: boolean;
  total_pages?: number;
  active_months?: number;
}

export interface MonthlySummary {
  month: string;
  credits: number;
  debits: number;
  count: number;
  end_bal: number;
}

export interface BankTransaction {
  type?: string;
  bank?: string;
  page: number;
  date: string;
  time?: string;
  tran?: string;
  mne?: string;
  bkdt?: string;
  reference?: string;
  debit?: number | null;
  credit?: number | null;
  balance: number;
  tlr?: string;
  branch?: string;
  description?: string;
}

export interface BankStatementData {
  account_info: BankAccountInfo;
  detected_bank?: BankMeta;
  summary: StatementSummary;
  monthly_summaries: MonthlySummary[];
  transactions: BankTransaction[];
  excel_download_url: string;
  file_name: string;
  session_id: string;
  supported_banks?: BankMeta[];
}

export const bankStatementApi = {
  getSupportedBanks: async (): Promise<BankMeta[]> => {
    try {
      const response = await axios.get(`${getBaseUrl()}/supported-banks`);
      return response.data?.banks || [];
    } catch {
      return [
        { code: 'AUTO', name: 'ตรวจจับอัตโนมัติ (Auto-Detect)', short_name: 'อัตโนมัติ', color: '#0F172A', badge_class: 'bg-slate-900 text-white' },
        { code: 'BAY', name: 'ธนาคารกรุงศรีอยุธยา (BAY)', short_name: 'กรุงศรี', color: '#FEC400', badge_class: 'bg-amber-500 text-slate-950 font-bold' },
        { code: 'KBANK', name: 'ธนาคารกสิกรไทย (KBANK)', short_name: 'กสิกรไทย', color: '#138F2D', badge_class: 'bg-emerald-600 text-white' },
        { code: 'SCB', name: 'ธนาคารไทยพาณิชย์ (SCB)', short_name: 'ไทยพาณิชย์', color: '#4E2A84', badge_class: 'bg-purple-700 text-white' },
        { code: 'BBL', name: 'ธนาคารกรุงเทพ (BBL)', short_name: 'กรุงเทพ', color: '#1E3A8A', badge_class: 'bg-blue-800 text-white' },
        { code: 'KTB', name: 'ธนาคารกรุงไทย (KTB)', short_name: 'กรุงไทย', color: '#00A3E0', badge_class: 'bg-sky-500 text-white' },
        { code: 'TTB', name: 'ธนาคารทหารไทยธนชาต (TTB)', short_name: 'ทีทีบี', color: '#002D63', badge_class: 'bg-blue-950 text-orange-400' },
        { code: 'GSB', name: 'ธนาคารออมสิน (GSB)', short_name: 'ออมสิน', color: '#EB1985', badge_class: 'bg-pink-600 text-white' },
        { code: 'UOB', name: 'ธนาคารยูโอบี (UOB)', short_name: 'ยูโอบี', color: '#003B70', badge_class: 'bg-slate-800 text-white' },
      ];
    }
  },

  uploadStatement: async (file: File, bank?: string): Promise<BankStatementData> => {
    const formData = new FormData();
    formData.append('file', file);
    if (bank && bank !== 'AUTO') {
      formData.append('bank', bank);
    }

    const response = await axios.post(`${getBaseUrl()}/upload`, formData, {
      headers: {
        'Content-Type': 'multipart/form-data',
      },
      timeout: 300000, // 5 min timeout for large PDFs
    });

    if (response.data?.success && response.data?.data) {
      return response.data.data;
    }
    throw new Error(response.data?.message || 'Failed to parse statement');
  },

  getDownloadUrl: (filename: string): string => {
    return `${getBaseUrl()}/download/${filename}`;
  },

  exportCustom: async (data: {
    account_info: BankAccountInfo;
    summary: StatementSummary;
    monthly_summaries: MonthlySummary[];
    transactions: BankTransaction[];
  }): Promise<{ download_url: string; filename: string }> => {
    const response = await axios.post(`${getBaseUrl()}/export-custom`, data);
    return response.data;
  }
};
