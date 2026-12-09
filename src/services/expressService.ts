import api from './api';

export interface ExpressCompany {
  code: string;
  name: string;
  folder: string;
  has_data: boolean;
  full_path: string;
}

export interface ExpressAccount {
  accnum: string;
  accnam: string;
  category: string;
  group: string;
  nature: string;
  level: string;
  is_leaf: boolean;
}

export interface ExpressItem {
  stkcod: string;
  stkdes: string;
  type: string;
  acccod: string;
  assigned_accnum: string;
  account_name: string;
}

export const ExpressService = {
  getCompanies: async (q?: string, onlyWithData = true): Promise<{ total: number; companies: ExpressCompany[] }> => {
    const params: any = { only_with_data: onlyWithData };
    if (q) params.q = q;
    const response = await api.get('/express/companies', { params });
    return response.data;
  },

  getCompanyAccounts: async (companyKey: string, q?: string): Promise<{ total: number; accounts: ExpressAccount[] }> => {
    const params: any = {};
    if (q) params.q = q;
    const response = await api.get(`/express/companies/${encodeURIComponent(companyKey)}/accounts`, { params });
    return response.data;
  },

  getCompanyItems: async (companyKey: string, q?: string): Promise<{ total: number; items: ExpressItem[] }> => {
    const params: any = {};
    if (q) params.q = q;
    const response = await api.get(`/express/companies/${encodeURIComponent(companyKey)}/items`, { params });
    return response.data;
  },

  classifyItem: async (companyKey: string, description: string, vendorName?: string) => {
    const response = await api.post(`/express/companies/${encodeURIComponent(companyKey)}/classify`, {
      description,
      vendor_name: vendorName
    });
    return response.data;
  },

  learnMapping: async (companyKey: string, data: { pattern_type: string; pattern_key: string; accnum: string; accnam?: string; stkcod?: string }) => {
    const response = await api.post(`/express/companies/${encodeURIComponent(companyKey)}/learn`, data);
    return response.data;
  }
};
