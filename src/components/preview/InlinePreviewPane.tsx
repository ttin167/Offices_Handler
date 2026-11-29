import { useEffect, useState, type CSSProperties } from 'react';
import {
  Code2,
  Download,
  Eye,
  FileText,
  Maximize2,
  Minimize2,
  RotateCcw,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { apiPost, buildPreviewUrl } from '../../services/api';
import type { DocxSnapshot, XlsxSnapshot } from '../../types/api';
import { DocxAstViewer } from './viewers/DocxAstViewer';
import { XlsxGridViewer } from './viewers/XlsxGridViewer';
import { MarkdownRichViewer, PptxSlideGridViewer } from './viewers/PdfAndMediaViewer';

export interface PreviewTarget {
  filePath?: string;
  filename: string;
  ext: string;
  previewUrl?: string;
  downloadUrl?: string;
}

function ShimmerSkeleton({ isGrid }: { isGrid: boolean }) {
  return (
    <div className="space-y-3 p-5">
      <div className="flex items-center justify-between">
        <div className="shimmer-bar h-5 w-48 rounded" />
        <div className="shimmer-bar h-5 w-16 rounded" />
      </div>
      {isGrid ? (
        <div className="space-y-2 pt-2">
          <div className="shimmer-bar h-8 w-full rounded" />
          <div className="shimmer-bar h-7 w-full rounded" />
          <div className="shimmer-bar h-7 w-full rounded" />
          <div className="shimmer-bar h-7 w-5/6 rounded" />
        </div>
      ) : (
        <div className="space-y-2.5 pt-2">
          <div className="shimmer-bar h-4 w-11/12 rounded" />
          <div className="shimmer-bar h-4 w-3/4 rounded" />
          <div className="shimmer-bar h-4 w-full rounded" />
          <div className="shimmer-bar h-28 w-full rounded-lg" />
          <div className="shimmer-bar h-4 w-5/6 rounded" />
        </div>
      )}
      <p className="text-center text-xs text-slate-400">Đang nạp bản xem trước nội bộ...</p>
    </div>
  );
}

function isSameTarget(a?: PreviewTarget | null, b?: PreviewTarget | null): boolean {
  if (!a || !b) return false;
  if (a.filePath && b.filePath) return a.filePath === b.filePath;
  return a.filename === b.filename;
}

export function InlinePreviewPane({
  target,
  compareSourceTarget,
  emptyTitle = 'Khung xem trước trực tiếp',
  emptyDescription = 'Chọn tệp ở cột bên trái hoặc chạy công cụ để xem nội dung PDF, Word, Excel, Ảnh ngay tại đây.',
}: {
  target: PreviewTarget | null;
  compareSourceTarget?: PreviewTarget | null;
  emptyTitle?: string;
  emptyDescription?: string;
}) {
  const canCompare = Boolean(compareSourceTarget && target && !isSameTarget(compareSourceTarget, target));
  const [viewMode, setViewMode] = useState<'result' | 'source'>('result');
  const [fullscreen, setFullscreen] = useState(false);

  const [loading, setLoading] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [docxData, setDocxData] = useState<DocxSnapshot | null>(null);
  const [xlsxData, setXlsxData] = useState<XlsxSnapshot | null>(null);
  const [textContent, setTextContent] = useState<string | null>(null);
  const [pptxSlides, setPptxSlides] = useState<
    Array<{ slide_number?: number; url?: string; filename?: string }>
  >([]);
  const [mdRawMode, setMdRawMode] = useState(false);
  const [zoom, setZoom] = useState(1);

  // Reset back to result whenever a fresh primary target is produced
  useEffect(() => {
    setViewMode('result');
  }, [target?.filePath, target?.filename]);

  useEffect(() => {
    if (!fullscreen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setFullscreen(false);
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [fullscreen]);

  const effectiveTarget = canCompare && viewMode === 'source' ? compareSourceTarget! : target;
  const ext = effectiveTarget?.ext.toLowerCase().replace('.', '') || '';

  const handleXlsxPageRequest = async (sheetName: string, rowOffset: number, rowLimit: number) => {
    if (!effectiveTarget) return;
    const payload = effectiveTarget.filePath
      ? {
          filepath: effectiveTarget.filePath,
          sheet_name: sheetName,
          row_offset: rowOffset,
          row_limit: rowLimit,
          max_cols: 60,
        }
      : {
          filename: effectiveTarget.filename,
          sheet_name: sheetName,
          row_offset: rowOffset,
          row_limit: rowLimit,
          max_cols: 60,
        };
    const res = await apiPost<{ snapshot?: XlsxSnapshot } & XlsxSnapshot>('/api/xlsx/read', payload);
    const pagedSnap = res.snapshot || res;
    const fetchedSheet = pagedSnap.sheets?.[0];
    if (!fetchedSheet) return;
    setXlsxData((prev) => {
      if (!prev || !Array.isArray(prev.sheets)) return pagedSnap;
      const updatedSheets = prev.sheets.map((s) =>
        (s.sheet_name || s.name) === (fetchedSheet.sheet_name || fetchedSheet.name)
          ? fetchedSheet
          : s,
      );
      return { ...prev, sheets: updatedSheets };
    });
  };

  useEffect(() => {
    let cancelled = false;
    setErrorMsg(null);
    setDocxData(null);
    setXlsxData(null);
    setTextContent(null);
    setPptxSlides([]);
    setMdRawMode(false);
    setZoom(1);

    if (!effectiveTarget) return;

    const loadPreview = async () => {
      if (ext === 'docx') {
        setLoading(true);
        try {
          const payload = effectiveTarget.filePath
            ? { filepath: effectiveTarget.filePath }
            : { filename: effectiveTarget.filename };
          const res = await apiPost<{ snapshot?: DocxSnapshot } & DocxSnapshot>('/api/docx/read', payload);
          if (!cancelled) setDocxData(res.snapshot || res);
        } catch (err) {
          if (!cancelled) setErrorMsg(err instanceof Error ? err.message : String(err));
        } finally {
          if (!cancelled) setLoading(false);
        }
      } else if (ext === 'xlsx' || ext === 'xls' || ext === 'xlsm' || ext === 'xlsb') {
        setLoading(true);
        try {
          const payload = effectiveTarget.filePath
            ? { filepath: effectiveTarget.filePath, row_offset: 0, row_limit: 200, max_cols: 60 }
            : { filename: effectiveTarget.filename, row_offset: 0, row_limit: 200, max_cols: 60 };
          const res = await apiPost<{ snapshot?: XlsxSnapshot } & XlsxSnapshot>('/api/xlsx/read', payload);
          if (!cancelled) setXlsxData(res.snapshot || res);
        } catch (err) {
          if (!cancelled) setErrorMsg(err instanceof Error ? err.message : String(err));
        } finally {
          if (!cancelled) setLoading(false);
        }
      } else if (ext === 'pptx') {
        setLoading(true);
        try {
          const payload = effectiveTarget.filePath
            ? { pptx_path: effectiveTarget.filePath, slides: 'all' }
            : { filename: effectiveTarget.filename, slides: 'all' };
          const res = await apiPost<{
            previews?: Array<{ slide_number?: number; url?: string; filename?: string }>;
          }>('/api/pptx/preview', payload);
          if (!cancelled) setPptxSlides(res.previews || []);
        } catch {
          if (!cancelled) setPptxSlides([]);
        } finally {
          if (!cancelled) setLoading(false);
        }
      } else if (
        ['md', 'txt', 'json', 'csv', 'mmd', 'puml', 'xml', 'drawio', 'py', 'sql', 'prisma'].includes(ext)
      ) {
        const url = effectiveTarget.previewUrl || buildPreviewUrl(effectiveTarget.filename);
        setLoading(true);
        try {
          const r = await fetch(url);
          if (!r.ok) throw new Error('Không thể đọc nội dung tệp văn bản.');
          const txt = await r.text();
          if (!cancelled) setTextContent(txt.slice(0, 60000));
        } catch (err) {
          if (!cancelled) setErrorMsg(err instanceof Error ? err.message : String(err));
        } finally {
          if (!cancelled) setLoading(false);
        }
      }
    };

    void loadPreview();
    return () => {
      cancelled = true;
    };
  }, [effectiveTarget?.filePath, effectiveTarget?.filename, ext, effectiveTarget?.previewUrl]);

  if (!effectiveTarget) {
    return (
      <div className="flex h-[540px] flex-col items-center justify-center rounded-2xl border border-slate-200/90 bg-white p-8 text-center shadow-panel dark:border-slate-800 dark:bg-slate-900">
        <div className="mb-3 flex h-12 w-12 items-center justify-center rounded-2xl bg-slate-100 text-slate-400 dark:bg-slate-800">
          <Eye className="h-5 w-5" />
        </div>
        <h4 className="text-sm font-semibold text-slate-800 dark:text-slate-100">{emptyTitle}</h4>
        <p className="mt-1 max-w-sm text-xs leading-relaxed text-slate-500 dark:text-slate-400">
          {emptyDescription}
        </p>
      </div>
    );
  }

  const previewUrl = effectiveTarget.previewUrl || buildPreviewUrl(effectiveTarget.filename);
  const isImage = ['png', 'jpg', 'jpeg', 'svg', 'webp', 'gif'].includes(ext);

  const renderCard = (isFullModal: boolean) => (
    <div
      className={`flex flex-col overflow-hidden rounded-2xl border border-slate-200/90 bg-white shadow-panel dark:border-slate-800 dark:bg-slate-900 ${
        isFullModal ? 'h-full w-full shadow-elevated' : 'h-[580px]'
      }`}
    >
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200/80 bg-slate-50/90 px-3.5 py-2 dark:border-slate-800 dark:bg-slate-950/70">
        <div className="flex min-w-0 items-center gap-2">
          <FileText className="h-4 w-4 shrink-0 text-slate-400" />
          <span className="max-w-[260px] truncate text-[12.5px] font-semibold text-slate-800 dark:text-slate-100">
            {effectiveTarget.filename}
          </span>
          <span className="rounded bg-slate-200/80 px-1.5 py-0.5 font-mono text-[10px] font-semibold uppercase text-slate-700 dark:bg-slate-800 dark:text-slate-300">
            {ext}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {canCompare ? (
            <div
              data-testid="preview-compare-switch"
              className="inline-flex items-center rounded-lg border border-slate-200 bg-white p-0.5 text-[11px] font-medium shadow-subtle dark:border-slate-700 dark:bg-slate-900"
            >
              <button
                type="button"
                onClick={() => setViewMode('source')}
                className={`rounded-md px-2.5 py-1 transition-colors ${
                  viewMode === 'source'
                    ? 'bg-slate-900 text-white dark:bg-slate-100 dark:text-slate-900'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
                }`}
              >
                Bản gốc
              </button>
              <button
                type="button"
                onClick={() => setViewMode('result')}
                className={`rounded-md px-2.5 py-1 transition-colors ${
                  viewMode === 'result'
                    ? 'bg-emerald-600 text-white'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
                }`}
              >
                Kết quả
              </button>
            </div>
          ) : null}

          {ext === 'md' && textContent !== null ? (
            <button
              type="button"
              onClick={() => setMdRawMode((m) => !m)}
              className="inline-flex items-center gap-1 rounded-lg border border-slate-200 bg-white px-2 py-1 text-[11px] font-medium text-slate-600 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-300"
            >
              {mdRawMode ? <Eye className="h-3 w-3" /> : <Code2 className="h-3 w-3" />}
              <span>{mdRawMode ? 'Xem định dạng' : 'Mã nguồn MD'}</span>
            </button>
          ) : null}

          {(isImage || ext === 'docx') ? (
            <div className="flex items-center gap-0.5 shrink-0 rounded-lg border border-slate-200/80 bg-white px-1 py-0.5 dark:border-slate-700 dark:bg-slate-900">
              <button
                type="button"
                onClick={() => setZoom((z) => Math.max(0.6, +(z - 0.1).toFixed(1)))}
                className="rounded p-1 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Thu nhỏ"
              >
                <ZoomOut className="h-3.5 w-3.5" />
              </button>
              <span className="w-10 text-center font-mono text-[11px] text-slate-600 dark:text-slate-300">
                {Math.round(zoom * 100)}%
              </span>
              <button
                type="button"
                onClick={() => setZoom((z) => Math.min(1.8, +(z + 0.1).toFixed(1)))}
                className="rounded p-1 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Phóng to"
              >
                <ZoomIn className="h-3.5 w-3.5" />
              </button>
              <button
                type="button"
                onClick={() => setZoom(1)}
                className="rounded p-1 text-slate-500 hover:bg-slate-100 dark:hover:bg-slate-800"
                title="Đặt lại 100%"
              >
                <RotateCcw className="h-3.5 w-3.5" />
              </button>
            </div>
          ) : null}

          <button
            type="button"
            data-testid="preview-maximize-btn"
            onClick={() => setFullscreen((f) => !f)}
            className="rounded-lg border border-slate-200/80 bg-white p-1.5 text-slate-600 hover:bg-slate-100 hover:text-slate-900 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800"
            title={isFullModal ? 'Thu nhỏ khung xem trước (Esc)' : 'Phóng to khung xem trước toàn màn hình'}
          >
            {isFullModal ? <Minimize2 className="h-3.5 w-3.5" /> : <Maximize2 className="h-3.5 w-3.5" />}
          </button>
        </div>
      </div>

      <div className="flex-1 overflow-auto bg-slate-100/70 dark:bg-slate-950">
        {loading ? (
          <ShimmerSkeleton isGrid={['xlsx', 'xls', 'xlsm', 'xlsb'].includes(ext)} />
        ) : errorMsg ? (
          <div className="flex h-full flex-col items-center justify-center p-6 text-center">
            <p className="text-xs font-medium text-red-600 dark:text-red-400">{errorMsg}</p>
            {effectiveTarget.downloadUrl ? (
              <a
                href={effectiveTarget.downloadUrl}
                download={effectiveTarget.filename}
                className="mt-3 inline-flex items-center gap-1.5 rounded-lg border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                <Download className="h-3.5 w-3.5" />
                Tải tệp xuống
              </a>
            ) : null}
          </div>
        ) : ext === 'pdf' ? (
          <iframe
            src={`${previewUrl}#toolbar=1&navpanes=0`}
            title={`Xem trước ${effectiveTarget.filename}`}
            className="h-full w-full border-0 bg-white"
          />
        ) : ext === 'docx' && docxData ? (
          <div style={{ zoom } as CSSProperties}>
            <DocxAstViewer snapshot={docxData} />
          </div>
        ) : ['xlsx', 'xls', 'xlsm', 'xlsb'].includes(ext) && xlsxData ? (
          <XlsxGridViewer snapshot={xlsxData} onRequestPage={handleXlsxPageRequest} />
        ) : isImage ? (
          <div className="flex min-h-full items-center justify-center p-4">
            <img
              src={previewUrl}
              alt={effectiveTarget.filename}
              style={
                zoom === 1
                  ? undefined
                  : { width: `${Math.round(zoom * 100)}%`, maxWidth: 'none', maxHeight: 'none' }
              }
              className="max-h-full max-w-full rounded-lg border border-slate-200 bg-white shadow-subtle transition-all dark:border-slate-800"
            />
          </div>
        ) : ext === 'html' || ext === 'htm' ? (
          <iframe
            sandbox=""
            src={previewUrl}
            title={`Xem trước HTML ${effectiveTarget.filename}`}
            className="h-full w-full border-0 bg-white"
          />
        ) : ext === 'pptx' && pptxSlides.length > 0 ? (
          <PptxSlideGridViewer slides={pptxSlides} />
        ) : textContent !== null ? (
          ext === 'md' && !mdRawMode ? (
            <MarkdownRichViewer content={textContent} />
          ) : (
            <pre className="whitespace-pre-wrap break-words p-4 font-mono text-xs leading-5 text-slate-800 dark:text-slate-200">
              {textContent}
            </pre>
          )
        ) : (
          <div className="flex h-full flex-col items-center justify-center p-6 text-center">
            <p className="text-xs text-slate-500">
              Định dạng <span className="font-mono font-semibold uppercase">.{ext}</span> sẵn sàng để tải xuống.
            </p>
            {effectiveTarget.downloadUrl ? (
              <a
                href={effectiveTarget.downloadUrl}
                download={effectiveTarget.filename}
                className="mt-3 inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-slate-800 dark:bg-slate-100 dark:text-slate-900"
              >
                <Download className="h-3.5 w-3.5" />
                Tải xuống {effectiveTarget.filename}
              </a>
            ) : null}
          </div>
        )}
      </div>
    </div>
  );

  return (
    <>
      {renderCard(false)}

      {fullscreen ? (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/60 p-3 sm:p-5 backdrop-blur-[2px]"
          onClick={() => setFullscreen(false)}
        >
          <div className="h-[92vh] w-[96vw] max-w-[1700px]" onClick={(e) => e.stopPropagation()}>
            {renderCard(true)}
          </div>
        </div>
      ) : null}
    </>
  );
}
