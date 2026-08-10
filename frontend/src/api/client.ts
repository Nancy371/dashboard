import axios from 'axios';

export const api = axios.create({
  baseURL: '/api',
  timeout: 30000,
});

export async function downloadExport(type: string) {
  const response = await api.get('/export', { params: { export_type: type }, responseType: 'blob' });
  const url = URL.createObjectURL(response.data);
  const link = document.createElement('a');
  link.href = url;
  link.download = `${type}.xlsx`;
  link.click();
  URL.revokeObjectURL(url);
}
