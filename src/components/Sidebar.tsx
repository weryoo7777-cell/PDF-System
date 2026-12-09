import React from 'react';
import { NavLink } from 'react-router-dom';
import { FileText, Wrench, Home, Users, Receipt, ShieldCheck, FileSpreadsheet } from 'lucide-react';

export default function Sidebar() {
  return (
    <div className="w-64 h-full bg-slate-900 text-slate-300 flex flex-col">
      <div className="p-4 font-bold text-white text-xl border-b border-slate-800 flex items-center gap-2">
        <div className="w-7 h-7 bg-indigo-600 rounded-lg flex items-center justify-center text-white text-sm font-black">
          QS
        </div>
        <span>QS Platform</span>
      </div>
      <nav className="flex-1 p-4 space-y-1.5 overflow-y-auto">
        <NavLink 
          to="/workspace" 
          className={({ isActive }) => `flex items-center gap-3 p-2.5 rounded-xl hover:bg-slate-800 hover:text-white transition-colors text-xs font-semibold ${isActive ? 'bg-indigo-600 text-white shadow-xs' : ''}`}
        >
          <Home size={17} />
          <span>Workspace (OCR บัญชี)</span>
        </NavLink>

        <NavLink 
          to="/invoicing" 
          className={({ isActive }) => `flex items-center gap-3 p-2.5 rounded-xl hover:bg-slate-800 hover:text-white transition-colors text-xs font-semibold ${isActive ? 'bg-indigo-600 text-white shadow-xs' : ''}`}
        >
          <Receipt size={17} />
          <span>ใบกำกับภาษี & เอกสาร</span>
        </NavLink>

        <NavLink 
          to="/workspace/wht" 
          className={({ isActive }) => `flex items-center gap-3 p-2.5 rounded-xl hover:bg-slate-800 hover:text-white transition-colors text-xs font-semibold ${isActive ? 'bg-indigo-600 text-white shadow-xs' : ''}`}
        >
          <ShieldCheck size={17} />
          <span>หัก ณ ที่จ่าย (50 ทวิ)</span>
        </NavLink>

        <NavLink 
          to="/customers" 
          className={({ isActive }) => `flex items-center gap-3 p-2.5 rounded-xl hover:bg-slate-800 hover:text-white transition-colors text-xs font-semibold ${isActive ? 'bg-indigo-600 text-white shadow-xs' : ''}`}
        >
          <Users size={17} />
          <span>Customers</span>
        </NavLink>

        <NavLink 
          to="/tools/pdf" 
          className={({ isActive }) => `flex items-center gap-3 p-2.5 rounded-xl hover:bg-slate-800 hover:text-white transition-colors text-xs font-semibold ${isActive ? 'bg-indigo-600 text-white shadow-xs' : ''}`}
        >
          <Wrench size={17} />
          <span>เครื่องมือ PDF</span>
        </NavLink>
      </nav>
    </div>
  );
}
