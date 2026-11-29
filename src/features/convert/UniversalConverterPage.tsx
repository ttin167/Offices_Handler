import { useEffect, useState } from 'react';
import { ArrowRightLeft, FileScan, Layers, Mail, Paperclip, RefreshCw, Trash2, UploadCloud } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
  Badge,
  Button,
  CollapsibleSection,
  FileDropZone,
  ResultPreviewCard,
  Tabs,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../../components/ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import { apiPost, buildDownloadUrl, buildPreviewUrl, runAsyncJob, uploadFiles } from '../../services/api';
import type { SessionFile } from '../../types/workspace';

interface ConvertResponse {
  success: boolean;
  filename: string;
  download_url?: string;
  result_path?: string;
  elapsed?: number;
}

interface EmailInspectResponse {
  success: boolean;
  format?: string;
  engine?: string;
  subject?: string;
  from?: string;
  to?: string;
  date?: string;
  attachment_count?: number;
  attachments?: Array<{ filename: string; size_bytes: number; content_type?: string }>;
}

const TARGET_OPTIONS: Array<{ value: string; label: string }> = [
  { value: '.docx', label: 'Word OpenXML (.docx)' },
  { value: '.pdf', label: 'PDF Chuẩn in (.pdf)' },
  { value: '.md', label: 'Markdown Tách biệt (.md)' },
  { value: '.html', label: 'Web HTML5 (.html)' },
  { value: '.pptx', label: 'Slide PowerPoint 16:9 (.pptx)' },
  { value: '.xlsx', label: 'Bảng tính Excel (.xlsx)' },
  { value: '.csv', label: 'Dữ liệu bảng CSV UTF-8 (.csv)' },
  { value: '.json', label: 'Dữ liệu JSON (.json)' },
];

export function UniversalConverterPage() {
  const { consumeHandoffFile, navigateToTool } = useWorkspace();
  const { sessionFiles, addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [convMode, setConvMode] = useState<'single' | 'batch'>('single');
  const [sourceFile, setSourceFile] = useState<SelectedFileInfo | null>(null);
  const [batchFiles, setBatchFiles] = useState<SelectedFileInfo[]>([]);
  const [uploadingBatch, setUploadingBatch] = useState(false);

  const [targetExt, setTargetExt] = useState('.docx');
  const [pageRange, setPageRange] = useState('');
  const [theme, setTheme] = useState('modern_tech');
  const [pageSize, setPageSize] = useState('A4');
  const [coverPage, setCoverPage] = useState(false);
  const [deckScope, setDeckScope] = useState<'auto' | 'executive' | 'standard'>('auto');
  const [isScannedPdf, setIsScannedPdf] = useState(false);
  const [emailMeta, setEmailMeta] = useState<EmailInspectResponse | null>(null);
  const [extractingAttachments, setExtractingAttachments] = useState(false);

  const [running, setRunning] = useState(false);
  const [progressPct, setProgressPct] = useState(0);
  const [progressMsg, setProgressMsg] = useState('');
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [elapsedSec, setElapsedSec] = useState<number | null>(null);
  const [batchSummary, setBatchSummary] = useState<{ total?: number; ok?: number; fail?: number } | null>(null);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (
      hf &&
      ['pdf', 'docx', 'md', 'markdown', 'html', 'htm', 'xlsx', 'xls', 'xlsm', 'xlsb', 'pptx', 'csv', 'json', 'eml', 'msg'].includes(
        hf.ext.toLowerCase(),
      )
    ) {
      const sel = sessionFileToSelected(hf);
      setSourceFile(sel);
      suggestDefaultTarget(sel.ext);
      void inspectEmail(sel);
    }
  }, [consumeHandoffFile]);

  const suggestDefaultTarget = (ext: string) => {
    const clean = ext.toLowerCase().replace('.', '');
    if (clean === 'pdf') setTargetExt('.docx');
    else if (clean === 'docx') setTargetExt('.pdf');
    else if (clean === 'pptx') setTargetExt('.pdf');
    else if (clean === 'xls' || clean === 'xlsb' || clean === 'csv' || clean === 'json') setTargetExt('.xlsx');
    else if (clean === 'xlsx' || clean === 'xlsm') setTargetExt('.docx');
    else if (clean === 'eml' || clean === 'msg') setTargetExt('.pdf');
    else if (clean === 'md' || clean === 'markdown' || clean === 'html' || clean === 'htm') setTargetExt('.docx');
    else setTargetExt('.docx');
  };

  const inspectEmail = async (file: SelectedFileInfo) => {
    setEmailMeta(null);
    const extClean = file.ext.toLowerCase().replace('.', '');
    if (extClean !== 'eml' && extClean !== 'msg') return;
    try {
      const res = await apiPost<EmailInspectResponse>('/api/email/inspect', {
        file_path: file.filePath,
      });
      if (res.success) {
        setEmailMeta(res);
      }
    } catch {
      // Non-fatal silent probe
    }
  };

  const inspectScanned = async (file: SelectedFileInfo) => {
    setIsScannedPdf(false);
    if (file.ext.toLowerCase() !== 'pdf') return;
    try {
      const res = await apiPost<{ success: boolean; is_scanned?: boolean }>('/api/ocr/inspect-scanned', {
        file_path: file.filePath,
      });
      if (res.is_scanned) {
        setIsScannedPdf(true);
      }
    } catch {
      // Non-fatal silent probe
    }
  };

  const handleSelectFile = (f: SelectedFileInfo) => {
    setSourceFile(f);
    setOutputSession(null);
    suggestDefaultTarget(f.ext);
    void inspectScanned(f);
    void inspectEmail(f);
  };

  const handleExtractEmailAttachments = async () => {
    if (!sourceFile) return;
    setExtractingAttachments(true);
    try {
      const res = await apiPost<ConvertResponse & { attachment_count?: number }>(
        '/api/email/extract-attachments',
        { file_path: sourceFile.filePath },
      );
      const outName = res.filename || 'attachments.zip';
      const sf = addSessionFile({
        filePath: res.result_path || outName,
        filename: outName,
        previewUrl: buildPreviewUrl(outName),
        downloadUrl: res.download_url || buildDownloadUrl(outName),
        sourceLabel: 'Tệp đính kèm Email (.ZIP)',
      });
      setOutputSession(sf);
      toast.success('Tách tệp đính kèm thành công', `${res.attachment_count ?? ''} tệp -> ${outName}`);
    } catch (err) {
      toast.error('Lỗi tách đính kèm', err instanceof Error ? err.message : String(err));
    } finally {
      setExtractingAttachments(false);
    }
  };

  const handleBatchUpload = async (fileList: FileList | null) => {
    const arr = Array.from(fileList || []);
    if (!arr.length) return;
    setUploadingBatch(true);
    try {
      const up = await uploadFiles(arr);
      const uploaded = up.files && up.files.length
        ? up.files
        : up.first_file
        ? [up.first_file]
        : up.file_path || up.filepath
        ? [{ file_path: String(up.file_path || up.filepath), filename: up.filename || arr[0].name, size: up.size || arr[0].size, preview_url: up.preview_url }]
        : [];
      const nextItems: SelectedFileInfo[] = [];
      for (const item of uploaded) {
        const sf = addSessionFile({
          filePath: item.file_path,
          filename: item.filename,
          previewUrl: item.preview_url || buildPreviewUrl(item.filename),
          downloadUrl: buildDownloadUrl(item.filename),
          size: item.size,
          sourceLabel: 'Tải lên Hàng loạt',
        });
        nextItems.push(sessionFileToSelected(sf));
      }
      setBatchFiles((prev) => {
        const seen = new Set(prev.map((p) => p.filePath));
        return [...prev, ...nextItems.filter((n) => !seen.has(n.filePath))];
      });
      toast.success(`Đã thêm ${nextItems.length} tệp vào danh sách lô`);
    } catch (err) {
      toast.error('Lỗi tải tệp lên hàng loạt', err instanceof Error ? err.message : String(err));
    } finally {
      setUploadingBatch(false);
    }
  };

  const handleConvert = async () => {
    if (convMode === 'batch') {
      if (!batchFiles.length) {
        toast.warning('Chưa có tệp trong danh sách lô', 'Tải lên hoặc chọn tối thiểu 1 tệp.');
        return;
      }
      setRunning(true);
      setProgressPct(5);
      setProgressMsg('Đang khởi tạo lô chuyển đổi...');
      setBatchSummary(null);
      try {
        const raw = await runAsyncJob(
          'batch-convert',
          {
            file_paths: batchFiles.map((b) => b.filePath),
            target_ext: targetExt,
            page_range: pageRange.trim() || undefined,
            theme: targetExt === '.docx' || targetExt === '.pdf' ? theme : undefined,
            page_size: targetExt === '.docx' || targetExt === '.pdf' ? pageSize : undefined,
            cover_page: targetExt === '.docx' || targetExt === '.pdf' ? coverPage : false,
            deck_scope: targetExt === '.pptx' ? deckScope : undefined,
          },
          (pct, msg) => {
            setProgressPct(pct);
            if (msg) setProgressMsg(msg);
          }
        );
        const filename = String(raw.filename || 'batch_converted.zip');
        const sf = addSessionFile({
          filePath: filename,
          filename,
          previewUrl: buildPreviewUrl(filename),
          downloadUrl: String(raw.download_url || buildDownloadUrl(filename)),
          sourceLabel: `Batch -> ${targetExt.toUpperCase()} (.zip)`,
        });
        setOutputSession(sf);
        setElapsedSec(null);
        setBatchSummary({
          total: Number(raw.total_files ?? batchFiles.length),
          ok: Number(raw.succeeded_count ?? batchFiles.length),
          fail: Number(raw.failed_count ?? 0),
        });
        toast.success('Đã đóng gói chuyển đổi hàng loạt (.zip)', filename);
      } catch (err) {
        toast.error('Lỗi chuyển đổi hàng loạt', err instanceof Error ? err.message : String(err));
      } finally {
        setRunning(false);
      }
      return;
    }

    if (!sourceFile) {
      toast.warning('Chưa chọn tệp nguồn', 'Vui lòng tải lên PDF, Word, Markdown hoặc HTML.');
      return;
    }
    setRunning(true);
    setBatchSummary(null);
    setProgressPct(5);
    setProgressMsg('Đang đưa tác vụ chuyển đổi vào hàng đợi...');
    try {
      const raw = await runAsyncJob(
        'convert',
        {
          source_path: sourceFile.filePath,
          target_ext: targetExt,
          page_range: pageRange.trim() || undefined,
          theme: targetExt === '.docx' || targetExt === '.pdf' ? theme : undefined,
          page_size: targetExt === '.docx' || targetExt === '.pdf' ? pageSize : undefined,
          cover_page: targetExt === '.docx' || targetExt === '.pdf' ? coverPage : false,
          deck_scope: targetExt === '.pptx' ? deckScope : undefined,
        },
        (pct, msg) => {
          setProgressPct(pct);
          if (msg) setProgressMsg(msg);
        }
      );
      const res = raw as unknown as ConvertResponse;
      const sf = addSessionFile({
        filePath: res.result_path || res.filename,
        filename: res.filename,
        previewUrl: buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: `Chuyển -> ${targetExt.toUpperCase()}`,
      });
      setOutputSession(sf);
      setElapsedSec(res.elapsed ?? null);
      toast.success('Chuyển đổi tài liệu hoàn tất', res.filename);
    } catch (err) {
      toast.error('Lỗi chuyển đổi', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleSwitchToOcr = () => {
    if (!sourceFile) return;
    navigateToTool('ocr-vietnamese', {
      id: `ocr-${Date.now()}`,
      filePath: sourceFile.filePath,
      filename: sourceFile.filename,
      ext: 'pdf',
      size: sourceFile.size,
      previewUrl: sourceFile.previewUrl,
      downloadUrl: sourceFile.downloadUrl,
      sourceLabel: 'Chuyển từ Scan PDF',
      addedAt: Date.now(),
    });
  };

  const previewTarget = outputSession
    ? {
        filePath: outputSession.filePath,
        filename: outputSession.filename,
        ext: outputSession.ext,
        previewUrl: outputSession.previewUrl,
        downloadUrl: outputSession.downloadUrl,
      }
    : sourceFile
      ? {
          filePath: sourceFile.filePath,
          filename: sourceFile.filename,
          ext: sourceFile.ext,
          previewUrl: sourceFile.previewUrl,
          downloadUrl: sourceFile.downloadUrl,
        }
      : null;

  const leftPanel = (
    <div className="space-y-4">
      <Tabs
        activeId={convMode}
        onChange={(id) => setConvMode(id as 'single' | 'batch')}
        className="w-full"
        options={[
          { id: 'single', label: 'Chuyển đổi 1 tệp', icon: <ArrowRightLeft className="h-3.5 w-3.5" /> },
          { id: 'batch', label: 'Xử lý Lô (Nhiều tệp -> .ZIP)', icon: <Layers className="h-3.5 w-3.5" /> },
        ]}
      />

      {convMode === 'single' ? (
        <FileDropZone
          label="Tài liệu nguồn (PDF, Word, PowerPoint, MD, HTML, Excel/XLSB, CSV, JSON, Email .EML/.MSG)"
          accept=".pdf,.docx,.pptx,.md,.markdown,.html,.htm,.xlsx,.xls,.xlsm,.xlsb,.csv,.json,.eml,.msg"
          selectedFile={sourceFile}
          onFileSelected={handleSelectFile}
          onClear={() => {
            setSourceFile(null);
            setIsScannedPdf(false);
            setEmailMeta(null);
          }}
          sourceLabel="Chuyển đổi đa năng"
        />
      ) : (
        <div className="space-y-2 rounded-xl border border-slate-200 bg-slate-50/70 p-3 dark:border-slate-800 dark:bg-slate-900/50">
          <div className="flex items-center justify-between gap-2">
            <span className="text-xs font-medium text-slate-700 dark:text-slate-200">
              Danh sách tệp chuyển đổi ({batchFiles.length} tệp)
            </span>
            <label className="inline-flex cursor-pointer items-center gap-1 rounded-lg bg-indigo-600 px-2.5 py-1 text-[11px] font-medium text-white hover:bg-indigo-700">
              <UploadCloud className="h-3.5 w-3.5" />
              <span>{uploadingBatch ? 'Đang tải...' : 'Thêm nhiều tệp'}</span>
              <input
                type="file"
                multiple
                accept=".pdf,.docx,.pptx,.md,.markdown,.html,.htm,.xlsx,.xls,.xlsm,.xlsb,.csv,.json,.eml,.msg"
                className="hidden"
                onChange={(e) => {
                  void handleBatchUpload(e.target.files);
                  e.target.value = '';
                }}
              />
            </label>
          </div>
          {sessionFiles.length > 0 ? (
            <div className="flex flex-wrap items-center gap-1">
              <span className="text-[11px] text-slate-500">Từ phiên:</span>
              {sessionFiles.slice(0, 4).map((sf) => (
                <button
                  key={sf.id}
                  type="button"
                  onClick={() => {
                    const sel = sessionFileToSelected(sf);
                    setBatchFiles((prev) =>
                      prev.some((p) => p.filePath === sel.filePath) ? prev : [...prev, sel]
                    );
                  }}
                  className="rounded border border-slate-200 bg-white px-2 py-0.5 text-[10px] text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                >
                  + {sf.filename}
                </button>
              ))}
            </div>
          ) : null}
          {batchFiles.length > 0 ? (
            <div className="max-h-36 space-y-1 overflow-y-auto">
              {batchFiles.map((bf) => (
                <div
                  key={bf.filePath}
                  className="flex items-center justify-between rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-xs dark:border-slate-700 dark:bg-slate-950"
                >
                  <span className="truncate text-slate-700 dark:text-slate-200">{bf.filename}</span>
                  <button
                    type="button"
                    onClick={() => setBatchFiles((prev) => prev.filter((p) => p.filePath !== bf.filePath))}
                    className="p-0.5 text-slate-400 hover:text-red-500"
                    aria-label={`Bỏ ${bf.filename}`}
                  >
                    <Trash2 className="h-3.5 w-3.5" />
                  </button>
                </div>
              ))}
            </div>
          ) : (
            <p className="py-2 text-center text-[11px] text-slate-400">
              Chọn nhiều tệp nguồn để xuất đồng loạt thành một gói .ZIP.
            </p>
          )}
        </div>
      )}

      {emailMeta ? (
        <div className="space-y-2 rounded-xl border border-indigo-200/90 bg-indigo-50/60 px-3 py-2.5 text-xs text-slate-800 dark:border-indigo-900/70 dark:bg-indigo-950/30 dark:text-slate-200">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 font-semibold text-indigo-800 dark:text-indigo-300">
              <Mail className="h-4 w-4 shrink-0" />
              <span className="truncate">{emailMeta.subject || '(Email không tiêu đề)'}</span>
            </div>
            {(emailMeta.attachment_count ?? 0) > 0 ? (
              <Button
                size="sm"
                variant="outline"
                loading={extractingAttachments}
                onClick={() => void handleExtractEmailAttachments()}
              >
                <Paperclip className="h-3.5 w-3.5" />
                Tách {emailMeta.attachment_count} đính kèm (.ZIP)
              </Button>
            ) : null}
          </div>
          <div className="grid grid-cols-1 gap-1 text-[11px] text-slate-600 dark:text-slate-300 sm:grid-cols-2">
            <div className="truncate"><span className="font-medium">Từ:</span> {emailMeta.from || '—'}</div>
            <div className="truncate"><span className="font-medium">Đến:</span> {emailMeta.to || '—'}</div>
          </div>
          {emailMeta.attachments && emailMeta.attachments.length > 0 ? (
            <div className="flex flex-wrap gap-1 pt-0.5">
              {emailMeta.attachments.slice(0, 6).map((att) => (
                <span
                  key={att.filename}
                  className="inline-flex items-center gap-1 rounded-md border border-indigo-200 bg-white px-2 py-0.5 text-[10.5px] text-slate-700 dark:border-indigo-800 dark:bg-slate-900 dark:text-slate-300"
                >
                  <Paperclip className="h-2.5 w-2.5 text-indigo-500" />
                  {att.filename}
                </span>
              ))}
            </div>
          ) : null}
        </div>
      ) : null}

      {isScannedPdf ? (
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-amber-300 bg-amber-50 px-3 py-2.5 text-xs text-amber-900 dark:border-amber-800 dark:bg-amber-950/40 dark:text-amber-200">
          <div className="flex items-center gap-2">
            <FileScan className="h-4 w-4 shrink-0 text-amber-600" />
            <span>Tệp PDF này là bản Scan dạng ảnh. Khuyên dùng OCR Tiếng Việt để bóc chữ chuẩn xác.</span>
          </div>
          <Button size="sm" variant="outline" onClick={handleSwitchToOcr}>
            Chuyển sang OCR ngay
          </Button>
        </div>
      ) : null}

      <div>
        <label className="mb-1.5 block text-xs font-medium text-slate-700 dark:text-slate-300">
          Định dạng đầu ra mong muốn
        </label>
        <div className="grid grid-cols-2 gap-2">
          {TARGET_OPTIONS.map((opt) => {
            const active = targetExt === opt.value;
            return (
              <button
                key={opt.value}
                type="button"
                onClick={() => setTargetExt(opt.value)}
                className={`rounded-xl border px-3 py-2.5 text-left text-xs font-medium transition ${
                  active
                    ? 'border-indigo-500 bg-indigo-50 text-indigo-800 shadow-subtle dark:border-indigo-700 dark:bg-indigo-950/40 dark:text-indigo-200'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-300'
                }`}
              >
                {opt.label}
              </button>
            );
          })}
        </div>
      </div>

      <CollapsibleSection title="Tùy chọn nâng cao (Bố cục, Phông chữ, Khổ giấy & Trang PDF)">
        <div className="space-y-3 text-xs">
          {targetExt === '.docx' || targetExt === '.pdf' ? (
            <>
              <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-400">
                    Phong cách &amp; Phông chữ (Markdown)
                  </label>
                  <select
                    value={theme}
                    onChange={(e) => setTheme(e.target.value)}
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
                  >
                    <option value="modern_tech">Modern Tech (Calibri 11pt)</option>
                    <option value="nghidinh30">Nghị định 30/2020 (Times New Roman 13pt)</option>
                    <option value="executive_classic">Executive Classic (Times New Roman 11.5pt)</option>
                  </select>
                </div>
                <div>
                  <label className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-400">
                    Khổ giấy đầu ra
                  </label>
                  <select
                    value={pageSize}
                    onChange={(e) => setPageSize(e.target.value)}
                    className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
                  >
                    <option value="A4">A4 (210 × 297 mm - Chuẩn VN)</option>
                    <option value="Letter">Letter (US)</option>
                  </select>
                </div>
              </div>
              <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
                <input
                  type="checkbox"
                  checked={coverPage}
                  onChange={(e) => setCoverPage(e.target.checked)}
                />
                <span>Tạo thêm Trang bìa Executive khi biên dịch từ Markdown</span>
              </label>
            </>
          ) : targetExt === '.pptx' ? (
            <div>
              <label className="mb-1 block text-[11px] font-medium text-slate-600 dark:text-slate-400">
                Mật độ tổng hợp Slide (PowerPoint)
              </label>
              <select
                value={deckScope}
                onChange={(e) => setDeckScope(e.target.value as 'auto' | 'executive' | 'standard')}
                className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              >
                <option value="auto">Tự động cân bằng (Khuyên dùng)</option>
                <option value="executive">Tóm tắt Lãnh đạo (15–25 slides)</option>
                <option value="standard">Chi tiết Tiêu chuẩn</option>
              </select>
            </div>
          ) : null}

          <div>
            <label className="mb-1 block text-[11px] text-slate-500">
              Khoảng trang PDF (ví dụ: 1-5 hoặc 1,3,6 — để trống để chuyển toàn bộ)
            </label>
            <input
              type="text"
              value={pageRange}
              onChange={(e) => setPageRange(e.target.value)}
              placeholder="VD: 1-10"
              className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
            />
          </div>
        </div>
      </CollapsibleSection>

      {running ? (
        <div className="space-y-1.5 rounded-xl border border-indigo-200 bg-indigo-50/70 p-3 text-xs dark:border-indigo-900/50 dark:bg-indigo-950/30">
          <div className="flex items-center justify-between font-medium text-indigo-800 dark:text-indigo-200">
            <span className="truncate">{progressMsg || 'Đang xử lý chuyển đổi...'}</span>
            <span className="font-mono">{Math.round(progressPct)}%</span>
          </div>
          <div className="h-2 w-full overflow-hidden rounded-full bg-indigo-200 dark:bg-indigo-900">
            <div
              className="h-full bg-indigo-600 transition-all duration-300"
              style={{ width: `${Math.min(100, Math.max(5, progressPct))}%` }}
            />
          </div>
        </div>
      ) : null}
    </div>
  );

  const sourcePreviewTarget =
    convMode === 'single' && sourceFile
      ? {
          filePath: sourceFile.filePath,
          filename: sourceFile.filename,
          ext: sourceFile.ext,
          previewUrl: sourceFile.previewUrl,
          downloadUrl: sourceFile.downloadUrl,
        }
      : null;

  return (
    <SplitWorkspace
      title="Chuyển Đổi Tài Liệu Đa Chiều (Lossless)"
      subtitle="Chuyển đổi đa chiều PDF ↔ Word DOCX ↔ Markdown ↔ HTML ↔ PowerPoint 16:9 ↔ Excel/CSV/JSON, bảo toàn bảng biểu."
      badgeText="Universal Engine"
      accent="studio"
      leftPanel={leftPanel}
      stickyFooter={
        <Button
          variant="primary"
          accent="studio"
          loading={running}
          disabled={convMode === 'single' ? !sourceFile : batchFiles.length === 0}
          icon={<ArrowRightLeft className="h-4 w-4" />}
          onClick={handleConvert}
          className="w-full"
        >
          {convMode === 'batch'
            ? `Chuyển đổi ${batchFiles.length} tệp sang ${targetExt.toUpperCase()} (.ZIP)`
            : `Chuyển đổi sang ${targetExt.toUpperCase()}`}
        </Button>
      }
      resultPanel={
        outputSession ? (
          <ResultPreviewCard
            title="Chuyển đổi định dạng thành công"
            outputFile={outputSession}
            summaryItems={[
              { label: 'Định dạng đích', value: targetExt.toUpperCase() },
              ...(batchSummary
                ? [
                    {
                      label: 'Kết quả lô',
                      value: `${batchSummary.ok ?? 0}/${batchSummary.total ?? 0} thành công`,
                    },
                  ]
                : []),
              ...(elapsedSec !== null ? [{ label: 'Thời gian', value: `${elapsedSec.toFixed(2)}s` }] : []),
            ]}
            extraActions={
              <Button
                size="sm"
                variant="outline"
                icon={<RefreshCw className="h-3.5 w-3.5" />}
                onClick={() => handleSelectFile(sessionFileToSelected(outputSession))}
              >
                Chuyển đổi tiếp tệp này
              </Button>
            }
          />
        ) : undefined
      }
      previewTarget={previewTarget}
      compareSourceTarget={sourcePreviewTarget}
      rightHeaderExtra={<Badge tone="indigo">Zero-Data-Loss AST</Badge>}
    />
  );
}
