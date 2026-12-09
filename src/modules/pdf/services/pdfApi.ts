import axios from 'axios';
import type { PdfOperation } from '../store/usePdfStore';

// We map to the backend port
const API_BASE_URL = `http://${window.location.hostname}:8000/api/v1/pdf`;
const CORE_API_URL = `http://${window.location.hostname}:8000/api/v1`;

export interface DocumentFieldValueResponse {
  field_key: string;
  value: any;
  confidence: number;
  source: string;
  is_overridden: boolean;
}

export const pdfApi = {
  uploadPdf: async (file: File): Promise<{ id: string; filename: string }> => {
    const formData = new FormData();
    formData.append('file', file);
    const response = await axios.post(`${API_BASE_URL}/upload`, formData, {
      headers: {
        'Content-Type': 'multipart/form-data',
      },
    });
    return response.data;
  },

  getPdfUrl: (id: string): string => {
    return `${API_BASE_URL}/${id}`;
  },

  exportPdf: async (id: string, operations: PdfOperation[], filename: string = 'exported.pdf'): Promise<void> => {
    const response = await axios.post(`${API_BASE_URL}/${id}/export`, {
      operations
    }, {
      responseType: 'blob'
    });
    
    // Create download link
    const url = window.URL.createObjectURL(new Blob([response.data]));
    const link = document.createElement('a');
    link.href = url;
    link.setAttribute('download', filename);
    document.body.appendChild(link);
    link.click();
    link.remove();
    window.URL.revokeObjectURL(url);
  },

  getTemplates: async (): Promise<any[]> => {
    const res = await axios.get(`${CORE_API_URL}/templates`);
    return res.data;
  },

  getTemplate: async (id: string): Promise<any> => {
    const res = await axios.get(`${CORE_API_URL}/templates/${id}`);
    return res.data;
  },

  getCustomers: async (): Promise<any[]> => {
    const res = await axios.get(`${CORE_API_URL}/customers`);
    return res.data;
  },

  createDocument: async (payload: { file_id: string; template_id: string; customer_id?: string }): Promise<{ id: string }> => {
    const res = await axios.post(`${CORE_API_URL}/document-instances`, payload);
    return res.data;
  },

  autoFillDocument: async (documentId: string): Promise<any> => {
    const res = await axios.post(`${CORE_API_URL}/document-instances/${documentId}/auto-fill`);
    return res.data;
  }
};
