import axios from 'axios';

const getBaseUrl = () => {
  const host = typeof window !== 'undefined' ? window.location.hostname : 'localhost';
  return `http://${host}:8000/api/wht`;
};

export interface CompanyProfile {
  id?: string;
  name: string;
  tax_id: string;
  branch?: string;
  address: string;
  phone?: string;
  email?: string;
  signer_name: string;
  book_no: string;
  condition: string; // 1 = หัก ณ ที่จ่าย
  is_juristic: boolean;
  logo_base64?: string;
  signature_base64?: string;
}

export interface WhtFormData {
  book_no: string;
  doc_no: string;
  payer_name: string;
  payer_tax_id: string;
  payer_address: string;
  payee_name: string;
  payee_tax_id: string;
  payee_address: string;
  tax_form_type: string; // 'PND53' | 'PND3' | 'PND1' | 'PND2'
  income_category?: string; // "1" to "6"
  income_description: string;
  raw_invoice_description?: string; // Full text from original invoice / PDF
  tax_rate_percent: number;
  tax_base_amount: number;
  wht_amount: number;
  vat_amount?: number;
  grand_total?: number;
  payment_date: string;
  document_date: string;
  cert_date: string;
  payer_condition: string;
  signer_name: string;
  wht_baht_text?: string;
  social_security_amount?: number;
  provident_fund_amount?: number;
  gov_pension_fund_amount?: number;
  items?: any[];
  slip_matched?: boolean;
  slip_transferred_amount?: number;
  slip_transaction_ref?: string;
  filename?: string;
  page_number?: number;
  total_pages?: number;
}

export interface AuditTraceItem {
  target_field: string;
  value: string;
  source_type: string;
  source_document: string;
  source_file: string;
  accounting_rationale: string;
  raw_extracted?: any;
  tax_rule?: any;
}

export interface AuditTrail {
  certificate_no: string;
  traces: AuditTraceItem[];
  verified_status: string;
}

export interface FieldQA {
  is_valid: boolean;
  errors: string[];
}

export interface ExtractResponse {
  status: string;
  total_documents?: number;
  extracted_items?: any[];
  raw_extractions?: any[];
  merged_forms?: WhtFormData[];
  merged_form?: WhtFormData;
  audit_trails?: AuditTrail[];
  audit_trail?: AuditTrail;
  field_qas?: FieldQA[];
  field_qa?: FieldQA;
}

export interface Pnd1EmployeeRecord {
  row_number: number;
  excel_row_index: number;
  payee_tax_id: string;
  payee_name: string;
  payee_address: string;
  income_40_1: number;
  income_40_2: number;
  tax_base_amount: number;
  wht_amount: number;
  social_security_amount: number;
  provident_fund_amount: number;
  payment_date: string;
  cert_date: string;
  is_valid: boolean;
  validation_errors: string[];
}

export interface Pnd1ImportSummary {
  total_income_40_1: number;
  total_income_40_2: number;
  total_income_all: number;
  total_tax_withheld: number;
  total_social_security: number;
  total_provident_fund: number;
}

export interface Pnd1ImportResponse {
  success: boolean;
  total_count: number;
  valid_count: number;
  error_count: number;
  errors: string[];
  employees: Pnd1EmployeeRecord[];
  summary: Pnd1ImportSummary;
}

export interface ModelOption {
  id: string;
  name: string;
  badge: string;
  description: string;
}

export interface AvailableModelsResponse {
  current: string;
  models: ModelOption[];
}

export function numToThaiBaht(num: number | undefined | null): string {
  if (num === null || num === undefined || isNaN(num)) return '';
  const rounded = Math.round(num * 100) / 100;
  if (rounded === 0) return 'ศูนย์บาทถ้วน';

  const units = ['', 'สิบ', 'ร้อย', 'พัน', 'หมื่น', 'แสน', 'ล้าน'];
  const digits = ['ศูนย์', 'หนึ่ง', 'สอง', 'สาม', 'สี่', 'ห้า', 'หก', 'เจ็ด', 'แปด', 'เก้า'];

  const isNegative = rounded < 0;
  const absVal = Math.abs(rounded);
  const parts = absVal.toFixed(2).split('.');
  const bahtStr = parts[0];
  const satangStr = parts[1];
  const bahtInt = parseInt(bahtStr, 10);
  const satangInt = parseInt(satangStr, 10);

  function readSection(s: string): string {
    let res = '';
    const len = s.length;
    for (let i = 0; i < len; i++) {
      const d = parseInt(s[i], 10);
      const pos = len - i - 1;
      if (d !== 0) {
        if (pos === 0 && d === 1 && len > 1) {
          res += 'เอ็ด';
        } else if (pos === 1 && d === 1) {
          res += 'สิบ';
        } else if (pos === 1 && d === 2) {
          res += 'ยี่สิบ';
        } else if (pos === 1) {
          res += digits[d] + 'สิบ';
        } else {
          res += digits[d] + units[pos];
        }
      }
    }
    return res;
  }

  let result = '';
  if (bahtInt > 0) {
    if (bahtStr.length > 6) {
      const millions = bahtStr.slice(0, -6);
      const remainder = bahtStr.slice(-6);
      result += readSection(millions) + 'ล้าน' + readSection(remainder);
    } else {
      result += readSection(bahtStr);
    }
    result += 'บาท';
  } else {
    if (satangInt === 0) {
      result += 'ศูนย์บาท';
    }
  }

  if (satangInt === 0) {
    result += 'ถ้วน';
  } else {
    const d1 = parseInt(satangStr[0], 10);
    const d2 = parseInt(satangStr[1], 10);
    let satRes = '';
    if (d1 === 1) satRes += 'สิบ';
    else if (d1 === 2) satRes += 'ยี่สิบ';
    else if (d1 > 2) satRes += digits[d1] + 'สิบ';

    if (d2 === 1 && d1 > 0) satRes += 'เอ็ด';
    else if (d2 > 0) satRes += digits[d2];

    result += satRes + 'สตางค์';
  }

  return (isNegative ? 'ลบ' : '') + result;
}

export const whtApi = {
  getAvailableModels: async (): Promise<AvailableModelsResponse> => {
    const res = await axios.get(`${getBaseUrl()}/models`);
    return res.data;
  },

  getCompanyProfile: async (): Promise<CompanyProfile> => {
    const res = await axios.get(`${getBaseUrl()}/company-profile`);
    return res.data;
  },

  saveCompanyProfile: async (profile: CompanyProfile): Promise<CompanyProfile> => {
    const res = await axios.post(`${getBaseUrl()}/company-profile`, profile);
    return res.data;
  },

  extractDocuments: async (files: File[], model?: string): Promise<ExtractResponse> => {
    const formData = new FormData();
    files.forEach(file => {
      formData.append('files', file);
    });
    if (model) {
      formData.append('model', model);
    }
    const res = await axios.post(`${getBaseUrl()}/extract`, formData, {
      headers: {
        'Content-Type': 'multipart/form-data',
      },
    });
    return res.data;
  },

  calculate: async (tax_base_amount: number, tax_rate_percent: number, vat_rate_percent = 7) => {
    const res = await axios.post(`${getBaseUrl()}/calculate`, {
      tax_base_amount,
      tax_rate_percent,
      vat_rate_percent,
    });
    return res.data;
  },

  validateForm: async (formData: WhtFormData): Promise<FieldQA> => {
    const res = await axios.post(`${getBaseUrl()}/validate`, formData);
    return res.data;
  },

  generatePdfBlob: async (formData: WhtFormData): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/generate-pdf`, formData, {
      responseType: 'blob',
    });
    return res.data;
  },

  generateBatchPdfBlob: async (documents: WhtFormData[]): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/generate-batch-pdf`, { documents }, {
      responseType: 'blob',
    });
    return res.data;
  },

  generateBatchZipBlob: async (documents: WhtFormData[]): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/generate-batch-zip`, { documents }, {
      responseType: 'blob',
    });
    return res.data;
  },

  downloadPnd1Template: async (): Promise<Blob> => {
    const res = await axios.get(`${getBaseUrl()}/template/pnd1`, {
      responseType: 'blob',
    });
    return res.data;
  },

  importPnd1Excel: async (file: File, taxYear = '2567', paymentDate = ''): Promise<Pnd1ImportResponse> => {
    const formData = new FormData();
    formData.append('file', file);
    formData.append('tax_year', taxYear);
    formData.append('payment_date', paymentDate);
    const res = await axios.post(`${getBaseUrl()}/pnd1/import-excel`, formData, {
      headers: {
        'Content-Type': 'multipart/form-data',
      },
    });
    return res.data;
  },

  generatePnd1ZipBlob: async (
    employees: Pnd1EmployeeRecord[],
    taxYear = '2567',
    defaultPaymentDate = '',
    companyProfile?: CompanyProfile
  ): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/pnd1/generate-zip`, {
      tax_year: taxYear,
      default_payment_date: defaultPaymentDate,
      company_profile: companyProfile,
      employees,
    }, {
      responseType: 'blob',
    });
    return res.data;
  },

  exportRdprepPnd1: async (
    employees: Pnd1EmployeeRecord[],
    taxYear = '2567'
  ): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/rdprep/export-pnd1`, {
      tax_year: taxYear,
      employees,
    }, {
      responseType: 'blob',
    });
    return res.data;
  },

  exportRdprepPnd3: async (documents: WhtFormData[]): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/rdprep/export-pnd3`, {
      documents,
    }, {
      responseType: 'blob',
    });
    return res.data;
  },

  exportRdprepPnd53: async (documents: WhtFormData[]): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/rdprep/export-pnd53`, {
      documents,
    }, {
      responseType: 'blob',
    });
    return res.data;
  },
};
