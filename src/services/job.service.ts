import api from './api';

export const JobService = {
  uploadJobs: async (files: File[], company_id?: string) => {
    const formData = new FormData();
    files.forEach((file) => {
      formData.append('files', file);
    });
    // Add default metadata
    formData.append('document_type', 'AUTO');
    formData.append('ocr_profile', 'accounting_th');
    formData.append('export_template', 'express_import_v1');
    if (company_id) {
      formData.append('company_id', company_id);
    }

    const response = await api.post('/jobs/upload', formData, {
      headers: {
        'Content-Type': 'multipart/form-data',
      },
    });
    return response.data;
  },

  getJobs: async (companyId?: string) => {
    const params = companyId ? { company_id: companyId } : {};
    const response = await api.get('/jobs', { params });
    return response.data;
  },

  getJobById: async (jobId: string) => {
    const response = await api.get(`/jobs/${jobId}`);
    return response.data;
  },
  
  getJobDocuments: async (jobId: string) => {
    const response = await api.get(`/jobs/${jobId}/documents`);
    return response.data;
  },

  deleteJob: async (jobId: string) => {
    const response = await api.delete(`/jobs/${jobId}`);
    return response.data;
  }
};
