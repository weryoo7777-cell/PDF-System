import React from 'react';
import { useNavigate, useLocation } from 'react-router-dom';
import { 
  Home, Receipt, ShieldCheck, FileText, Wrench, 
  Users, ChevronRight, FileSpreadsheet
} from 'lucide-react';

export interface BreadcrumbItem {
  label: string;
  href?: string;
  active?: boolean;
}

interface ModuleTaskbarProps {
  currentModule?: 'ocr' | 'invoicing' | 'wht' | 'pdf_tools' | 'customers' | 'review';
  breadcrumbs?: BreadcrumbItem[];
  children?: React.ReactNode;
}

export const ModuleTaskbar: React.FC<ModuleTaskbarProps> = ({
  currentModule,
  breadcrumbs = [],
  children,
}) => {
  const navigate = useNavigate();
  const location = useLocation();

  // Auto-detect current module if not explicitly provided
  const activeMod = currentModule || (() => {
    const p = location.pathname;
    if (p.startsWith('/invoicing')) return 'invoicing';
    if (p.startsWith('/workspace/wht')) return 'wht';
    if (
      p.startsWith('/tools/pdf') ||
      p.startsWith('/workspace/pdf') ||
      p.startsWith('/tools/bank-statement') ||
      p.startsWith('/workspace/bank-statement')
    ) {
      return 'pdf_tools';
    }
    if (p.startsWith('/customers')) return 'customers';
    if (p.startsWith('/review')) return 'review';
    return 'ocr';
  })();

  const modules = [
    {
      id: 'ocr',
      label: 'OCR บัญชี',
      shortLabel: 'OCR',
      path: '/workspace',
      icon: Home,
    },
    {
      id: 'invoicing',
      label: 'ใบกำกับภาษี & เอกสาร',
      shortLabel: 'ใบกำกับภาษี',
      path: '/invoicing',
      icon: Receipt,
    },
    {
      id: 'wht',
      label: 'ภาษีหัก ณ ที่จ่าย (50 ทวิ)',
      shortLabel: 'หัก ณ ที่จ่าย',
      path: '/workspace/wht',
      icon: ShieldCheck,
    },
    {
      id: 'pdf_tools',
      label: 'เครื่องมือ PDF',
      shortLabel: 'PDF Tools',
      path: '/',
      icon: Wrench,
    },
    {
      id: 'customers',
      label: 'สมุดรายชื่อ (Customers)',
      shortLabel: 'สมุดรายชื่อ',
      path: '/customers',
      icon: Users,
    },
  ];

  return (
    <header className="h-14 bg-white border-b border-slate-200 px-3 md:px-5 shadow-xs flex items-center justify-between sticky top-0 z-30 shrink-0 select-none w-full max-w-full overflow-hidden">
      {/* 1. Left: Brand & Breadcrumb */}
      <div className="flex items-center space-x-2 text-xs md:text-sm font-medium text-slate-600 min-w-0 max-w-[240px] sm:max-w-[300px] md:max-w-[380px] lg:max-w-[460px] xl:max-w-[500px] shrink py-1">
        <button
          onClick={() => navigate('/')}
          className="flex items-center gap-1.5 font-bold text-indigo-600 hover:text-indigo-700 transition cursor-pointer shrink-0"
        >
          <div className="w-6 h-6 bg-indigo-600 text-white rounded-lg flex items-center justify-center text-xs font-black shadow-xs">
            QS
          </div>
          <span className="tracking-tight text-sm font-black hidden sm:inline">QS Platform</span>
        </button>

        {breadcrumbs.length > 0 ? (
          breadcrumbs.map((b, idx) => (
            <React.Fragment key={idx}>
              <ChevronRight size={13} className="text-slate-400 shrink-0" />
              {b.href && !b.active ? (
                <button
                  onClick={() => navigate(b.href!)}
                  className="hover:text-indigo-600 cursor-pointer transition font-medium whitespace-nowrap shrink-0 truncate max-w-[100px] sm:max-w-[130px]"
                >
                  {b.label}
                </button>
              ) : (
                <span className="text-slate-900 font-bold whitespace-nowrap shrink-0 truncate max-w-[120px] sm:max-w-[160px] lg:max-w-[220px]">
                  {b.label}
                </span>
              )}
            </React.Fragment>
          ))
        ) : (
          <>
            <ChevronRight size={13} className="text-slate-400 shrink-0" />
            <span className="text-slate-900 font-bold whitespace-nowrap shrink-0 truncate">
              {modules.find(m => m.id === activeMod)?.label || 'Workspace'}
            </span>
          </>
        )}
      </div>

      {/* 2. Right: Quick Module Switcher Buttons + Page Actions */}
      <div className="flex items-center space-x-2 py-1 pl-1 relative shrink-0">
        {/* Module Switcher Buttons */}
        <div className="flex items-center space-x-1 bg-slate-100/90 p-1 rounded-xl border border-slate-200/80 shrink-0">
          {modules.map((m) => {
            const Icon = m.icon;
            const isActive = activeMod === m.id;
            return (
              <button
                key={m.id}
                onClick={() => navigate(m.path)}
                className={`px-2 py-1.5 rounded-lg text-xs font-semibold flex items-center space-x-1.5 transition cursor-pointer shrink-0 whitespace-nowrap ${
                  isActive
                    ? 'bg-indigo-600 text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900 hover:bg-white/70'
                }`}
                title={`ไปที่โมดูล ${m.label}`}
              >
                <Icon size={14} className={isActive ? 'text-white shrink-0' : 'text-slate-500 shrink-0'} />
                <span className="hidden 2xl:inline whitespace-nowrap">{m.label}</span>
                <span className="hidden md:inline 2xl:hidden whitespace-nowrap">{m.shortLabel}</span>
              </button>
            );
          })}
        </div>

        {/* Page Specific Actions (e.g. Upload, Export, Settings, etc.) */}
        {children && (
          <div className="flex items-center space-x-1.5 border-l border-slate-200 pl-1.5 relative shrink-0">
            {children}
          </div>
        )}
      </div>
    </header>
  );
};
