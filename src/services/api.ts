import axios from 'axios';

// Dynamically use the host name so LAN access works
export const API_BASE_URL = `http://${window.location.hostname}:8000`;
export const API_URL = `${API_BASE_URL}/api/v1`;

const api = axios.create({
  baseURL: API_URL,
  headers: {
    'Content-Type': 'application/json',
  },
});

// Mock Auth Token Injector
api.interceptors.request.use((config) => {
  const token = localStorage.getItem('token') || 'mock-jwt-token-for-dev';
  config.headers.Authorization = `Bearer ${token}`;
  return config;
});

export default api;
