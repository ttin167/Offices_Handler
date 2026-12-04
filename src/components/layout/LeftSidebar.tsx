import React from 'react';
import {
  BookOpen,
  Briefcase,
  Calculator,
  ChevronLeft,
  ChevronRight,
  Command,
  FileCheck2,
  FileDiff,
  FileSpreadsheet,
  FileText,
  FolderKanban,
  GitBranch,
  Home,
  ImagePlus,
  Layers,
  Mail,
  Presentation,
  RefreshCw,
  ScanText,
  ShieldAlert,
  Sigma,
  Sparkles,
  Stamp,
  Workflow,
  Wrench,
  X,
} from 'lucide-react';
import { DOMAIN_GROUPS, TOOL_CATALOG } from '../../config/navigation';
import { useWorkspace } from '../../context/WorkspaceContext';
import type { DomainGroupId, ToolId } from '../../types/workspace';

const DOMAIN_RAIL_ICONS: Record<DomainGroupId, React.ReactNode> = {
  home: <Home className="h-4 w-4" />,
  word: <FileText className="h-4 w-4" />,
  excel: <FileSpreadsheet className="h-4 w-4" />,
  pdf: <Stamp className="h-4 w-4" />,
  visual: <Presentation className="h-4 w-4" />,
  convert: <RefreshCw className="h-4 w-4" />,
};

const TOOL_ICONS: Record<ToolId, React.ReactNode> = {
  home: <Home className="h-4 w-4" />,
  'template-library': <FolderKanban className="h-4 w-4" />,
  'word-polish': <Sparkles className="h-4 w-4" />,
  'word-merge-split': <Layers className="h-4 w-4" />,
  'word-mail-merge': <Mail className="h-4 w-4" />,
  'word-quick-patch': <FileText className="h-4 w-4" />,
  'word-diff': <FileDiff className="h-4 w-4" />,
  'word-math': <Sigma className="h-4 w-4" />,
  'pdf-pro': <Stamp className="h-4 w-4" />,
  'excel-power': <FileSpreadsheet className="h-4 w-4" />,
  'excel-reporting': <Briefcase className="h-4 w-4" />,
  'excel-tracker': <FileCheck2 className="h-4 w-4" />,
  'excel-formulas': <BookOpen className="h-4 w-4" />,
  'excel-template': <Calculator className="h-4 w-4" />,
  'convert-universal': <RefreshCw className="h-4 w-4" />,
  'workflow-pipeline': <Workflow className="h-4 w-4" />,
  'ocr-vietnamese': <ScanText className="h-4 w-4" />,
  'scan-enhance': <ImagePlus className="h-4 w-4" />,
  'qa-security': <ShieldAlert className="h-4 w-4" />,
  'presentation-studio': <Presentation className="h-4 w-4" />,
  'diagram-studio': <GitBranch className="h-4 w-4" />,
};

const RAIL_ACTIVE_STYLE: Record<DomainGroupId, string> = {
  home: 'bg-slate-900 text-white shadow-subtle dark:bg-slate-100 dark:text-slate-900',
  word: 'bg-blue-600 text-white shadow-subtle',
  excel: 'bg-emerald-600 text-white shadow-subtle',
  pdf: 'bg-red-600 text-white shadow-subtle',
  visual: 'bg-orange-600 text-white shadow-subtle',
  convert: 'bg-indigo-600 text-white shadow-subtle',
};

const RAIL_PILL_BAR: Record<DomainGroupId, string> = {
  home: 'bg-slate-900 dark:bg-slate-100',
  word: 'bg-blue-600',
  excel: 'bg-emerald-600',
  pdf: 'bg-red-600',
  visual: 'bg-orange-600',
  convert: 'bg-indigo-600',
};

const ACTIVE_TOOL_STYLE: Record<DomainGroupId, string> = {
  home: 'border-slate-300 bg-slate-100/90 text-slate-950 dark:border-slate-700 dark:bg-slate-800/90 dark:text-white',
  word: 'border-blue-200 bg-blue-50/90 text-blue-900 dark:border-blue-800/80 dark:bg-blue-950/50 dark:text-blue-200',
  excel: 'border-emerald-200 bg-emerald-50/90 text-emerald-900 dark:border-emerald-800/80 dark:bg-emerald-950/50 dark:text-emerald-200',
  pdf: 'border-red-200 bg-red-50/90 text-red-900 dark:border-red-800/80 dark:bg-red-950/50 dark:text-red-200',
  visual: 'border-orange-200 bg-orange-50/90 text-orange-900 dark:border-orange-800/80 dark:bg-orange-950/50 dark:text-orange-200',
  convert: 'border-indigo-200 bg-indigo-50/90 text-indigo-900 dark:border-indigo-800/80 dark:bg-indigo-950/50 dark:text-indigo-200',
};

function TwoTierSidebarBody({ isMobileDrawer = false }: { isMobileDrawer?: boolean }) {
  const {
    activeTool,
    activeDomain,
    setActiveDomain,
    navigateToTool,
    sidebarCollapsed,
    setSidebarCollapsed,
    setMobileNavOpen,
    setDiagnosticsOpen,
    setCommandPaletteOpen,
  } = useWorkspace();

  const currentGroup = DOMAIN_GROUPS.find((g) => g.id === activeDomain) || DOMAIN_GROUPS[0];
  const domainTools = TOOL_CATALOG.filter((t) => t.domain === currentGroup.id);

  const handleSelectDomain = (domainId: DomainGroupId) => {
    if (domainId === 'home') {
      navigateToTool('home');
      setSidebarCollapsed(false);
      return;
    }
    if (activeDomain === domainId && !isMobileDrawer) {
      setSidebarCollapsed((c) => !c);
      return;
    }
    setActiveDomain(domainId);
    // If domain only has 1 tool (like PDF Pro), jump directly so user saves a click
    const toolsInDomain = TOOL_CATALOG.filter((t) => t.domain === domainId);
    if (toolsInDomain.length === 1) {
      navigateToTool(toolsInDomain[0].id);
    }
  };

  return (
    <div className="flex h-full select-none">
      {/* Tier 1: Primary Domain Icon Rail (64px) */}
      <div className="flex w-[64px] shrink-0 flex-col items-center justify-between border-r border-slate-200/85 bg-slate-100/70 py-2.5 dark:border-slate-800/90 dark:bg-slate-950/90">
        <div className="flex w-full flex-col items-center gap-1.5 px-1.5">
          {DOMAIN_GROUPS.map((group) => {
            const isDomainActive = activeDomain === group.id;
            return (
              <button
                key={group.id}
                type="button"
                data-testid={`rail-${group.id}`}
                aria-label={group.label}
                title={group.label}
                onClick={() => handleSelectDomain(group.id)}
                className="group relative flex w-full flex-col items-center gap-1 rounded-xl py-1.5 text-center transition-colors"
              >
                {isDomainActive ? (
                  <span
                    className={`absolute left-0 top-2.5 h-5 w-1 rounded-r-full ${RAIL_PILL_BAR[group.id]}`}
                  />
                ) : null}
                <span
                  className={`flex h-9 w-9 items-center justify-center rounded-xl transition-all ${
                    isDomainActive
                      ? RAIL_ACTIVE_STYLE[group.id]
                      : 'text-slate-500 group-hover:bg-white group-hover:text-slate-900 dark:text-slate-400 dark:group-hover:bg-slate-800 dark:group-hover:text-slate-100'
                  }`}
                >
                  {DOMAIN_RAIL_ICONS[group.id]}
                </span>
                <span
                  className={`max-w-[54px] truncate text-[10px] font-medium leading-tight ${
                    isDomainActive
                      ? 'font-semibold text-slate-900 dark:text-slate-100'
                      : 'text-slate-500 dark:text-slate-400'
                  }`}
                >
                  {group.shortLabel}
                </span>
              </button>
            );
          })}
        </div>

        <div className="flex w-full flex-col items-center gap-1.5 border-t border-slate-200/70 px-1.5 pt-2.5 dark:border-slate-800">
          <button
            type="button"
            onClick={() => {
              setDiagnosticsOpen(true);
              setMobileNavOpen(false);
            }}
            title="Chẩn đoán môi trường & Bảo trì"
            className="flex w-full flex-col items-center gap-1 rounded-xl py-1.5 text-slate-500 hover:bg-white hover:text-slate-900 dark:text-slate-400 dark:hover:bg-slate-800 dark:hover:text-slate-100"
          >
            <Wrench className="h-4 w-4" />
            <span className="text-[10px] font-medium">Hệ thống</span>
          </button>
        </div>
      </div>

      {/* Tier 2: Contextual Sub-Sidebar (236px) */}
      {!sidebarCollapsed || isMobileDrawer ? (
        <div className="flex w-[236px] shrink-0 flex-col justify-between border-r border-slate-200/85 bg-white dark:border-slate-800/90 dark:bg-slate-900">
          <div className="flex min-h-0 flex-1 flex-col">
            <div className="flex items-center justify-between gap-2 border-b border-slate-100 px-3.5 py-3 dark:border-slate-800/80">
              <div className="min-w-0">
                <div className="truncate text-[12.5px] font-semibold text-slate-900 dark:text-slate-100">
                  {currentGroup.label}
                </div>
                <div className="text-[11px] text-slate-400 dark:text-slate-500">
                  {domainTools.length} mô-đun chuyên sâu
                </div>
              </div>
              {isMobileDrawer ? (
                <button
                  type="button"
                  onClick={() => setMobileNavOpen(false)}
                  className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800"
                  aria-label="Đóng thanh điều hướng"
                >
                  <X className="h-4 w-4" />
                </button>
              ) : (
                <button
                  type="button"
                  onClick={() => setSidebarCollapsed(true)}
                  title="Thu gọn cột danh mục phụ"
                  className="rounded-lg p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700 dark:hover:bg-slate-800 dark:hover:text-slate-200"
                >
                  <ChevronLeft className="h-4 w-4" />
                </button>
              )}
            </div>

            <nav className="flex-1 space-y-1.5 overflow-y-auto p-2.5">
              {domainTools.map((item) => {
                const active = activeTool === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    aria-label={item.label}
                    onClick={() => navigateToTool(item.id)}
                    className={`group flex w-full items-start gap-2.5 rounded-xl border p-2.5 text-left transition-all ${
                      active
                        ? `${ACTIVE_TOOL_STYLE[currentGroup.id]} shadow-subtle`
                        : 'border-transparent text-slate-700 hover:border-slate-200/80 hover:bg-slate-50/90 dark:text-slate-300 dark:hover:border-slate-800 dark:hover:bg-slate-800/60'
                    }`}
                  >
                    <span
                      className={`mt-0.5 shrink-0 ${
                        active ? 'opacity-100' : 'text-slate-400 group-hover:text-slate-700 dark:group-hover:text-slate-200'
                      }`}
                    >
                      {TOOL_ICONS[item.id]}
                    </span>
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center justify-between gap-1">
                        <span className="truncate text-[12.5px] font-semibold leading-snug">{item.label}</span>
                        {active ? <ChevronRight className="h-3.5 w-3.5 shrink-0 opacity-70" /> : null}
                      </div>
                      <p
                        className={`mt-0.5 line-clamp-2 text-[11px] leading-relaxed ${
                          active ? 'opacity-80' : 'text-slate-400 dark:text-slate-500'
                        }`}
                      >
                        {item.shortDesc}
                      </p>
                    </div>
                  </button>
                );
              })}
            </nav>
          </div>

          <div className="border-t border-slate-100 p-2.5 dark:border-slate-800/80">
            <button
              type="button"
              onClick={() => {
                setCommandPaletteOpen(true);
                setMobileNavOpen(false);
              }}
              className="flex w-full items-center justify-between rounded-lg border border-slate-200/80 bg-slate-50/80 px-2.5 py-1.5 text-[11.5px] font-medium text-slate-600 transition-colors hover:border-indigo-300 hover:bg-indigo-50/60 hover:text-indigo-700 dark:border-slate-800 dark:bg-slate-950 dark:text-slate-400 dark:hover:border-indigo-800 dark:hover:text-indigo-300"
            >
              <span className="inline-flex items-center gap-1.5">
                <Command className="h-3.5 w-3.5" />
                <span>Tìm mọi công cụ</span>
              </span>
              <kbd className="rounded border border-slate-200 bg-white px-1.5 py-0.5 font-mono text-[10px] dark:border-slate-700 dark:bg-slate-800">
                Ctrl+K
              </kbd>
            </button>
          </div>
        </div>
      ) : null}
    </div>
  );
}

export function LeftSidebar() {
  const { mobileNavOpen, setMobileNavOpen } = useWorkspace();

  return (
    <>
      <aside className="hidden lg:flex lg:h-full lg:shrink-0">
        <TwoTierSidebarBody isMobileDrawer={false} />
      </aside>

      {mobileNavOpen ? (
        <div className="fixed inset-0 z-50 flex lg:hidden">
          <div
            className="fixed inset-0 bg-slate-950/45 backdrop-blur-[2px]"
            onClick={() => setMobileNavOpen(false)}
          />
          <div className="relative z-10 flex h-full shadow-elevated">
            <TwoTierSidebarBody isMobileDrawer />
          </div>
        </div>
      ) : null}
    </>
  );
}
