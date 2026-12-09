import axios from 'axios';

const getBaseUrl = () => {
  const host = typeof window !== 'undefined' ? window.location.hostname : 'localhost';
  return `http://${host}:8000/api/invoicing`;
};

export interface LineItem {
  line_no: number;
  item_code?: string;
  description: string;
  qty: number;
  unit?: string;
  unit_price: number;
  discount_amount?: number;
  amount: number;
}

export interface BusinessDocument {
  id: string;
  doc_type: 'QUOTATION' | 'BILLING_NOTE' | 'TAX_INVOICE' | 'RECEIPT';
  doc_number: string;
  doc_date: string;
  due_date?: string;
  reference_doc_id?: string;
  reference_doc_number?: string;
  status: 'DRAFT' | 'PENDING' | 'PAID' | 'VOID';
  created_source: string;

  seller_name?: string;
  seller_tax_id?: string;
  seller_branch?: string;
  seller_address?: string;
  seller_phone?: string;
  seller_email?: string;

  buyer_id?: string;
  buyer_name: string;
  buyer_tax_id?: string;
  buyer_branch?: string;
  buyer_address?: string;
  buyer_phone?: string;
  buyer_email?: string;

  items_json: LineItem[];

  subtotal_amount: number;
  discount_percent: number;
  discount_amount: number;
  subtotal_after_discount: number;
  is_vat_inclusive: number;
  vat_rate_percent: number;
  vat_amount: number;
  grand_total: number;
  wht_rate_percent: number;
  wht_amount: number;
  net_payable_amount: number;
  baht_text?: string;

  payment_info_json?: {
    bank_name?: string;
    account_no?: string;
    account_name?: string;
  };
  notes?: string;
  created_at?: string;
  updated_at?: string;
}

export interface DashboardSummary {
  total_documents: number;
  tax_invoice_count: number;
  quotation_count: number;
  billing_note_count: number;
  total_sales_amount: number;
  paid_amount: number;
  pending_amount: number;
}

export interface CreateDocumentPayload {
  doc_type: string;
  doc_number?: string;
  doc_date?: string;
  due_date?: string;
  reference_doc_id?: string;
  reference_doc_number?: string;
  status?: string;
  created_source?: string;

  seller_name?: string;
  seller_tax_id?: string;
  seller_branch?: string;
  seller_address?: string;
  seller_phone?: string;
  seller_email?: string;

  buyer_id?: string;
  buyer_name: string;
  buyer_tax_id?: string;
  buyer_branch?: string;
  buyer_address?: string;
  buyer_phone?: string;
  buyer_email?: string;

  items: LineItem[];
  discount_percent?: number;
  discount_amount?: number;
  is_vat_inclusive?: number;
  vat_rate_percent?: number;
  wht_rate_percent?: number;
  payment_info?: any;
  notes?: string;
}

export interface ChatbotResponse {
  status: string;
  message: string;
  document_id?: string;
  doc_number?: string;
  doc_type?: string;
  buyer_name?: string;
  grand_total?: number;
  net_payable_amount?: number;
  baht_text?: string;
  pdf_url?: string;
  extracted_data?: any;
}

export const invoicingApi = {
  getSummary: async (): Promise<DashboardSummary> => {
    const res = await axios.get(`${getBaseUrl()}/summary`);
    return res.data;
  },

  getNextNumber: async (docType: string): Promise<{ doc_type: string; next_number: string }> => {
    const res = await axios.get(`${getBaseUrl()}/next-number/${docType}`);
    return res.data;
  },

  listDocuments: async (params?: {
    doc_type?: string;
    status?: string;
    search?: string;
    start_date?: string;
    end_date?: string;
    skip?: number;
    limit?: number;
  }): Promise<{ total: number; items: BusinessDocument[] }> => {
    const res = await axios.get(`${getBaseUrl()}/documents`, { params });
    return res.data;
  },

  getDocument: async (id: string): Promise<BusinessDocument> => {
    const res = await axios.get(`${getBaseUrl()}/documents/${id}`);
    return res.data;
  },

  createDocument: async (payload: CreateDocumentPayload): Promise<BusinessDocument> => {
    const res = await axios.post(`${getBaseUrl()}/documents`, payload);
    return res.data;
  },

  updateDocument: async (id: string, payload: Partial<CreateDocumentPayload>): Promise<BusinessDocument> => {
    const res = await axios.put(`${getBaseUrl()}/documents/${id}`, payload);
    return res.data;
  },

  updateStatus: async (id: string, status: string): Promise<BusinessDocument> => {
    const res = await axios.post(`${getBaseUrl()}/documents/${id}/status`, { status });
    return res.data;
  },

  convertDocument: async (id: string, target_doc_type: string): Promise<BusinessDocument> => {
    const res = await axios.post(`${getBaseUrl()}/documents/${id}/convert`, { target_doc_type });
    return res.data;
  },

  deleteDocument: async (id: string): Promise<{ status: string; message: string }> => {
    const res = await axios.delete(`${getBaseUrl()}/documents/${id}`);
    return res.data;
  },

  calculate: async (payload: {
    items: LineItem[];
    discount_percent?: number;
    discount_amount?: number;
    is_vat_inclusive?: number;
    vat_rate_percent?: number;
    wht_rate_percent?: number;
  }) => {
    const res = await axios.post(`${getBaseUrl()}/calculate`, payload);
    return res.data;
  },

  chatGenerate: async (message: string, channel = 'WEB_CHAT', doc_type?: string): Promise<ChatbotResponse> => {
    const res = await axios.post(`${getBaseUrl()}/chat-generate`, {
      message,
      channel,
      doc_type,
    });
    return res.data;
  },

  smartImport: async (file: File) => {
    const formData = new FormData();
    formData.append('file', file);
    const res = await axios.post(`${getBaseUrl()}/smart-import`, formData, {
      headers: { 'Content-Type': 'multipart/form-data' }
    });
    return res.data;
  },

  previewPdfBlob: async (payload: CreateDocumentPayload, copy = 'ORIGINAL'): Promise<Blob> => {
    const res = await axios.post(`${getBaseUrl()}/preview-pdf?copy=${copy}`, payload, {
      responseType: 'blob'
    });
    return res.data;
  },

  getCustomers: async (search?: string): Promise<any[]> => {
    const host = typeof window !== 'undefined' ? window.location.hostname : 'localhost';
    const res = await axios.get(`http://${host}:8000/api/v1/customers`, {
      params: search ? { search } : undefined
    });
    return res.data;
  },

  createCustomer: async (data: { customer_code: string; display_name: string; fields_json: any }): Promise<any> => {
    const host = typeof window !== 'undefined' ? window.location.hostname : 'localhost';
    const res = await axios.post(`http://${host}:8000/api/v1/customers`, data);
    return res.data;
  },

  getPdfUrl: (id: string, copy = 'ORIGINAL') => {
    return `${getBaseUrl()}/documents/${id}/pdf?copy=${copy}`;
  },

  getExportCsvUrl: (month?: string, startDate?: string, endDate?: string) => {
    const params = new URLSearchParams();
    if (month) params.append('month', month);
    if (startDate) params.append('start_date', startDate);
    if (endDate) params.append('end_date', endDate);
    const qs = params.toString();
    return `${getBaseUrl()}/export/csv${qs ? `?${qs}` : ''}`;
  }
};
