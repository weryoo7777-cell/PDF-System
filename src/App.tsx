import { BrowserRouter, Routes, Route, Navigate } from 'react-router-dom';
import { PdfToolsPage } from './modules/pdf';
import './index.css';

export default function App() {
  return (
    <BrowserRouter>
      <Routes>
        <Route path="/" element={<PdfToolsPage />} />
        <Route path="/tools/pdf" element={<PdfToolsPage />} />
        <Route path="/tools/pdf/:toolId" element={<PdfToolsPage />} />
        <Route path="*" element={<Navigate to="/" replace />} />
      </Routes>
    </BrowserRouter>
  );
}


