import {
  FileSpreadsheet,
  Layers,
  Radio,
  ShieldCheck,
  Table2,
} from 'lucide-react';
import { TAB_DEFINITIONS, TabKey } from '../types/sheets';

interface SidebarProps {
  activeTab: TabKey;
  onSelectTab: (tab: TabKey) => void;
  rowCounts: Record<TabKey, number>;
}

const TAB_ICONS: Record<TabKey, typeof Table2> = {
  NTT: Layers,
  HARIAN: Table2,
  HIU: ShieldCheck,
  INFOCOM: Radio,
};

const HARIAN_GROUP: readonly TabKey[] = ['NTT', 'HARIAN'];
const HIU_GROUP: readonly TabKey[] = ['HIU', 'INFOCOM'];

export function Sidebar({ activeTab, onSelectTab, rowCounts }: SidebarProps) {
  const currentDef = TAB_DEFINITIONS[activeTab];

  const renderTabButton = (tabKey: TabKey) => {
    const def = TAB_DEFINITIONS[tabKey];
    const Icon = TAB_ICONS[tabKey];
    const isActive = activeTab === tabKey;
    const count = rowCounts[tabKey];

    return (
      <button
        key={tabKey}
        type="button"
        role="tab"
        aria-selected={isActive}
        onClick={() => onSelectTab(tabKey)}
        className={`group flex items-center justify-between gap-2.5 px-3 py-2.5 rounded-lg text-left transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-1 focus-visible:outline-teal-700 ${
          isActive
            ? 'bg-teal-50 text-teal-900 font-semibold'
            : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900 font-medium'
        }`}
      >
        <span className="flex items-center gap-2.5 min-w-0">
          <Icon
            className={`w-4 h-4 shrink-0 ${
              isActive
                ? 'text-teal-700'
                : 'text-slate-400 group-hover:text-slate-600'
            }`}
            aria-hidden="true"
          />
          <span className="text-sm truncate">{def.shortLabel}</span>
        </span>
        <span
          className={`text-xs font-mono tabular-nums shrink-0 ${
            count > 0 ? 'text-teal-700 font-semibold' : 'text-slate-500'
          }`}
        >
          {count > 0 ? `${count} brs` : `${def.columns.length} kol`}
        </span>
      </button>
    );
  };

  return (
    <aside className="w-full lg:w-64 shrink-0 bg-white border-b lg:border-b-0 lg:border-r border-slate-200 flex flex-col">
      {/* Brand Header */}
      <div className="h-14 px-5 flex items-center gap-2.5 border-b border-slate-200 shrink-0">
        <div className="w-7 h-7 rounded-md bg-teal-700 text-white flex items-center justify-center shrink-0">
          <FileSpreadsheet className="w-4 h-4" aria-hidden="true" />
        </div>
        <span className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap">
          SheetOps
        </span>
      </div>

      {/* Navigation Tabs Grouped by Target Webhook */}
      <nav
        aria-label="Tab Operasional"
        role="tablist"
        className="p-3 flex lg:flex-col gap-1 overflow-x-auto lg:overflow-visible ops-scroll"
      >
        <div className="hidden lg:block px-2.5 pb-1 pt-1 text-[11px] font-semibold text-slate-500">
          List Incoming TA 2026 · URL 2
        </div>
        {HARIAN_GROUP.map(renderTabButton)}

        <div className="hidden lg:block px-2.5 pb-1 pt-3.5 text-[11px] font-semibold text-slate-500">
          Update HIU &amp; Infocom · URL 1
        </div>
        {HIU_GROUP.map(renderTabButton)}
      </nav>

      {/* Active Tab Auto-Fill Rules Reference (Desktop Sidebar) */}
      <div className="hidden lg:flex flex-col flex-1 justify-between px-4 py-4 border-t border-slate-200 mt-auto bg-slate-50/60">
        <div>
          <h2 className="text-xs font-semibold text-slate-900 mb-2">
            Aturan Auto-Fill · {currentDef.key}
          </h2>
          <ul className="space-y-2 text-xs leading-relaxed text-slate-600">
            {currentDef.autoFillRulesSummary.map((rule, idx) => (
              <li key={idx} className="flex items-start gap-2">
                <span className="font-mono text-teal-700 shrink-0">
                  {String(idx + 1).padStart(2, '0')}.
                </span>
                <span>{rule}</span>
              </li>
            ))}
          </ul>
        </div>

        <div className="pt-4 mt-4 border-t border-slate-200 text-xs text-slate-500 leading-relaxed">
          Angka berawalan <span className="font-mono text-slate-700">0</span>{' '}
          (Site ID / Account) otomatis diberi tanda{' '}
          <span className="font-mono text-slate-700">&apos;</span> saat kirim ke
          Google Sheets.
        </div>
      </div>
    </aside>
  );
}
