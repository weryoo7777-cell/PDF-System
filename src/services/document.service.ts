import api from './api';

export const DocumentService = {
  getDocument: async (docId: string) => {
    const response = await api.get(`/documents/${docId}`);
    return response.data;
  },

  updateStatus: async (docId: string, status: string, userAction?: string, changedFields?: string[], correctedData?: any) => {
    const response = await api.patch(`/documents/${docId}`, {
      status,
      user_action: userAction,
      changed_fields: changedFields,
      corrected_data: correctedData
    });
    return response.data;
  },

  deleteDocument: async (docId: string) => {
    const response = await api.delete(`/documents/${docId}`);
    return response.data;
  },

  bulkDeleteDocuments: async (docIds: string[]) => {
    const response = await api.post('/documents/bulk-delete', { document_ids: docIds });
    return response.data;
  }
};
