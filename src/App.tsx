import React, { Component, Suspense, lazy, type ErrorInfo, type ReactNode } from 'react';
import { Lock, RefreshCw } from 'lucide-react';
import { HeaderBar } from './components/layout/HeaderBar';
import { LeftSidebar } from './components/layout/LeftSidebar';
import { SessionFileTray } from './components/layout/SessionFileTray';
import { CommandPalette } from './components/layout/CommandPalette';
import { CopilotSidebar } from './components/modals/CopilotSidebar';
import { PrintStudioModal } from './components/modals/PrintStudioModal';
import { HistoryDrawer } from './components/modals/HistoryDrawer';
import { SystemDiagnosticsModal } from './components/modals/SystemDiagnosticsModal';
import { QuickGuideModal } from './components/modals/QuickGuideModal';
import { useWorkspace } from './context/WorkspaceContext';
import { HomeLauncherPage } from './features/home/HomeLauncherPage';
import type { ToolId } from './types/workspace';

function lazyPage<T extends Record<string, React.ComponentType<unknown>>, K extends keyof T>(
  loader: () => Promise<T>,
  exportName: K,
) {
  return lazy(async () => {
    const mod = await loader();
    return { default: mod[exportName] as React.ComponentType<unknown> };
  });
}

const TemplateLibraryPage = lazyPage(() => import('./features/templates/TemplateLibraryPage'), 'TemplateLibraryPage');
const WordPolishPage = lazyPage(() => import('./features/word/WordPolishPage'), 'WordPolishPage');
const WordMergeSplitWatermarkPage = lazyPage(() => import('./features/word/WordMergeSplitWatermarkPage'), 'WordMergeSplitWatermarkPage');
const MailMergePage = lazyPage(() => import('./features/word/MailMergePage'), 'MailMergePage');
const QuickPatchPage = lazyPage(() => import('./features/word/QuickPatchPage'), 'QuickPatchPage');
const WordDiffPage = lazyPage(() => import('./features/word/WordDiffPage'), 'WordDiffPage');
const MathStudioPage = lazyPage(() => import('./features/word/MathStudioPage'), 'MathStudioPage');
const PdfProHubPage = lazyPage(() => import('./features/pdf/PdfProHubPage'), 'PdfProHubPage');
const ExcelPowerSuitePage = lazyPage(() => import('./features/excel/ExcelPowerSuitePage'), 'ExcelPowerSuitePage');
const ExcelReportingPage = lazyPage(() => import('./features/excel/ExcelReportingPage'), 'ExcelReportingPage');
const WorkTrackerPage = lazyPage(() => import('./features/excel/WorkTrackerPage'), 'WorkTrackerPage');
const FormulaPlaybookPage = lazyPage(() => import('./features/excel/FormulaPlaybookPage'), 'FormulaPlaybookPage');
const ExcelTemplatePage = lazyPage(() => import('./features/excel/ExcelTemplatePage'), 'ExcelTemplatePage');
const UniversalConverterPage = lazyPage(() => import('./features/convert/UniversalConverterPage'), 'UniversalConverterPage');
const WorkflowPipelinePage = lazyPage(() => import('./features/convert/WorkflowPipelinePage'), 'WorkflowPipelinePage');
const OcrVietnamesePage = lazyPage(() => import('./features/convert/OcrVietnamesePage'), 'OcrVietnamesePage');
const ImageEnhancePage = lazyPage(() => import('./features/convert/ImageEnhancePage'), 'ImageEnhancePage');
const QaSecurityPage = lazyPage(() => import('./features/convert/QaSecurityPage'), 'QaSecurityPage');
const PresentationStudioPage = lazyPage(() => import('./features/visual/PresentationStudioPage'), 'PresentationStudioPage');
const DiagramStudioPage = lazyPage(() => import('./features/visual/DiagramStudioPage'), 'DiagramStudioPage');

function PageChunkFallback() {
  return (
    <div className="space-y-3 rounded-2xl border border-slate-200/80 bg-white p-6 dark:border-slate-800 dark:bg-slate-900">
      <div className="shimmer-bar h-6 w-60 rounded" />
      <div className="shimmer-bar h-4 w-96 rounded" />
      <div className="grid grid-cols-1 gap-4 pt-2 lg:grid-cols-12">
        <div className="shimmer-bar h-64 rounded-xl lg:col-span-5" />
        <div className="shimmer-bar h-64 rounded-xl lg:col-span-7" />
      </div>
    </div>
  );
}

const APP_VER = typeof __APP_VERSION__ !== 'undefined' ? __APP_VERSION__ : '5.2.0';

interface ErrorBoundaryState {
  hasError: boolean;
  message: string;
}

class StudioErrorBoundary extends Component<{ children: ReactNode }, ErrorBoundaryState> {
  state: ErrorBoundaryState = { hasError: false, message: '' };

  static getDerivedStateFromError(error: Error): ErrorBoundaryState {
    return { hasError: true, message: error.message || 'Lỗi hiển thị giao diện' };
  }

  componentDidCatch(error: Error, info: ErrorInfo): void {
    console.error('Office Studio ErrorBoundary:', error, info);
  }

  render() {
    if (this.state.hasError) {
      return (
        <div className="flex min-h-[320px] flex-col items-center justify-center gap-3 rounded-xl border border-red-200 bg-red-50/60 p-8 text-center dark:border-red-900/60 dark:bg-red-950/30">
          <h3 className="text-base font-semibold text-red-900 dark:text-red-200">
            Đã xảy ra sự cố cục bộ ở mô-đun này
          </h3>
          <p className="max-w-md text-xs text-red-700 dark:text-red-300">{this.state.message}</p>
          <button
            type="button"
            onClick={() => this.setState({ hasError: false, message: '' })}
            className="inline-flex items-center gap-1.5 rounded-lg bg-red-600 px-3.5 py-2 text-xs font-medium text-white hover:bg-red-700"
          >
            <RefreshCw className="h-3.5 w-3.5" />
            <span>Tải lại mô-đun</span>
          </button>
        </div>
      );
    }
    return this.props.children;
  }
}

function renderActivePage(tool: ToolId): React.ReactNode {
  switch (tool) {
    case 'home':
      return <HomeLauncherPage />;
    case 'template-library':
      return <TemplateLibraryPage />;
    case 'word-polish':
      return <WordPolishPage />;
    case 'word-merge-split':
      return <WordMergeSplitWatermarkPage />;
    case 'word-mail-merge':
      return <MailMergePage />;
    case 'word-quick-patch':
      return <QuickPatchPage />;
    case 'word-diff':
      return <WordDiffPage />;
    case 'word-math':
      return <MathStudioPage />;
    case 'pdf-pro':
      return <PdfProHubPage />;
    case 'excel-power':
      return <ExcelPowerSuitePage />;
    case 'excel-reporting':
      return <ExcelReportingPage />;
    case 'excel-tracker':
      return <WorkTrackerPage />;
    case 'excel-formulas':
      return <FormulaPlaybookPage />;
    case 'excel-template':
      return <ExcelTemplatePage />;
    case 'convert-universal':
      return <UniversalConverterPage />;
    case 'workflow-pipeline':
      return <WorkflowPipelinePage />;
    case 'ocr-vietnamese':
      return <OcrVietnamesePage />;
    case 'scan-enhance':
      return <ImageEnhancePage />;
    case 'qa-security':
      return <QaSecurityPage />;
    case 'presentation-studio':
      return <PresentationStudioPage />;
    case 'diagram-studio':
      return <DiagramStudioPage />;
  }
}

export function App() {
  const { activeTool } = useWorkspace();

  return (
    <div className="flex min-h-screen flex-col bg-[#F4F6F9] text-slate-900 antialiased lg:h-screen lg:overflow-hidden dark:bg-[#0B1120] dark:text-slate-100">
      <HeaderBar />

      <div className="flex min-h-0 flex-1">
        <LeftSidebar />

        <div className="flex min-w-0 flex-1 flex-col lg:overflow-y-auto">
          <SessionFileTray />

          <main className="mx-auto w-full max-w-[1640px] flex-1 px-4 py-5 sm:px-6">
            <StudioErrorBoundary key={activeTool}>
              <Suspense fallback={<PageChunkFallback />}>
                {renderActivePage(activeTool)}
              </Suspense>
            </StudioErrorBoundary>
          </main>

          <footer className="border-t border-slate-200/80 bg-white/80 px-4 py-2 text-[11px] text-slate-500 dark:border-slate-800/80 dark:bg-slate-900/70 dark:text-slate-400">
            <div className="mx-auto flex max-w-[1640px] flex-wrap items-center justify-between gap-2">
              <div className="flex items-center gap-1.5">
                <Lock className="h-3 w-3 text-emerald-600 dark:text-emerald-400" />
                <span>
                  Antigravity Pure Office Studio v{APP_VER} · Bảo mật Thuần Local (<code>127.0.0.1</code>) · Zero Cloud Leakage
                </span>
              </div>
              <span>Nhấn Ctrl+K để mở Bảng Lệnh Nhanh</span>
            </div>
          </footer>
        </div>
      </div>

      <CommandPalette />
      <CopilotSidebar />
      <PrintStudioModal />
      <HistoryDrawer />
      <SystemDiagnosticsModal />
      <QuickGuideModal />
    </div>
  );
}

export default App;
