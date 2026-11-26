import { useEffect, useState } from 'react';
import { FileCheck2 } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
  Badge,
  Button,
  FileDropZone,
  ResultPreviewCard,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../../components/ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import { apiPost, buildDownloadUrl, buildPreviewUrl, uploadFiles } from '../../services/api';
import type { SessionFile } from '../../types/workspace';
import { PdfOrganizePanels } from './panels/PdfOrganizePanels';
import { PdfSignStampPanels } from './panels/PdfSignStampPanels';
import { PdfSecurityArchivalPanels } from './panels/PdfSecurityArchivalPanels';
import { GROUP_TOOLS, PDF_GROUPS, type PdfGroupId, type PdfToolKey } from './panels/types';

interface PdfActionResponse {
  success?: boolean;
  filename?: string;
  output_file?: string;
  output_path?: string;
  download_url?: string;
  detail?: string;
  details?: Record<string, unknown>;
}

export function PdfProHubPage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [group, setGroup] = useState<PdfGroupId>('organize');
  const [activeTool, setActiveTool] = useState<PdfToolKey>('reorganize');

  const [primaryPdf, setPrimaryPdf] = useState<SelectedFileInfo | null>(null);
  const [mergeList, setMergeList] = useState<SelectedFileInfo[]>([]);
  const [imageList, setImageList] = useState<SelectedFileInfo[]>([]);

  const [running, setRunning] = useState(false);
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [lastActionTitle, setLastActionTitle] = useState('');
  const [lastDetailText, setLastDetailText] = useState('');

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (!hf) return;
    const ext = hf.ext.toLowerCase();
    if (ext === 'pdf') {
      const sel = sessionFileToSelected(hf);
      setPrimaryPdf(sel);
      setMergeList((prev) => (prev.some((x) => x.filePath === sel.filePath) ? prev : [...prev, sel]));
    } else if (['png', 'jpg', 'jpeg', 'webp'].includes(ext)) {
      const sel = sessionFileToSelected(hf);
      setImageList((prev) => (prev.some((x) => x.filePath === sel.filePath) ? prev : [...prev, sel]));
      setGroup('organize');
      setActiveTool('images_to_pdf');
    }
  }, [consumeHandoffFile]);

  const handleGroupChange = (g: PdfGroupId) => {
    setGroup(g);
    setActiveTool(GROUP_TOOLS[g][0].id);
  };

  const runPdfEndpoint = async (
    endpoint: string,
    payload: Record<string, unknown>,
    title: string,
    requirePrimary = true,
  ) => {
    if (requirePrimary && !primaryPdf) {
      toast.warning('Chưa có tệp PDF chính', 'Vui lòng tải lên hoặc chọn tệp PDF ở khung phía trên.');
      return;
    }
    setRunning(true);
    try {
      const body =
        requirePrimary && primaryPdf ? { file_path: primaryPdf.filePath, ...payload } : payload;
      const res = await apiPost<PdfActionResponse>(endpoint, body);
      const outName = res.filename || res.output_file || 'result.pdf';
      const sf = addSessionFile({
        filePath: res.output_path || outName,
        filename: outName,
        previewUrl: buildPreviewUrl(outName),
        downloadUrl: res.download_url || buildDownloadUrl(outName),
        sourceLabel: title,
      });
      setOutputSession(sf);
      setLastActionTitle(title);
      setLastDetailText(res.detail || (res.details ? JSON.stringify(res.details) : ''));
      toast.success(`${title} thành công`, outName);
    } catch (err) {
      toast.error(`Lỗi ${title}`, err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const runPdfTool = (
    action: string,
    payload: Record<string, unknown>,
    title: string,
    requirePrimary = true,
  ) => runPdfEndpoint('/api/pdf/tools', { action, ...payload }, title, requirePrimary);

  const handleMultiUpload = async (files: FileList | null, target: 'merge' | 'images') => {
    if (!files || !files.length) return;
    try {
      const res = await uploadFiles(Array.from(files));
      const added: SelectedFileInfo[] = (res.files || []).map((f) => {
        const sf = addSessionFile({
          filePath: f.file_path,
          filename: f.filename,
          size: f.size,
          previewUrl: f.preview_url,
          sourceLabel: target === 'merge' ? 'Ghép PDF' : 'Ảnh sang PDF',
        });
        return sessionFileToSelected(sf);
      });
      if (target === 'merge') {
        setMergeList((prev) => [...prev, ...added]);
      } else {
        setImageList((prev) => [...prev, ...added]);
      }
      toast.success(`Đã thêm ${added.length} tệp`);
    } catch (err) {
      toast.error('Lỗi tải lên', err instanceof Error ? err.message : String(err));
    }
  };

  const sourcePreviewTarget = primaryPdf
    ? {
        filePath: primaryPdf.filePath,
        filename: primaryPdf.filename,
        ext: primaryPdf.ext,
        previewUrl: primaryPdf.previewUrl,
        downloadUrl: primaryPdf.downloadUrl,
      }
    : null;

  const previewTarget = outputSession
    ? {
        filePath: outputSession.filePath,
        filename: outputSession.filename,
        ext: outputSession.ext,
        previewUrl: outputSession.previewUrl,
        downloadUrl: outputSession.downloadUrl,
      }
    : sourcePreviewTarget;

  const topToolbar = (
    <div className="flex flex-col gap-2.5 rounded-2xl border border-slate-200/90 bg-white p-3 shadow-subtle dark:border-slate-800 dark:bg-slate-900">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2 dark:border-slate-800">
        <div className="inline-flex flex-wrap items-center gap-1 rounded-xl bg-slate-100/90 p-1 dark:bg-slate-950">
          {PDF_GROUPS.map((g) => {
            const active = group === g.id;
            return (
              <button
                key={g.id}
                type="button"
                onClick={() => handleGroupChange(g.id)}
                className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition-all ${
                  active
                    ? 'bg-white text-red-700 shadow-subtle dark:bg-slate-800 dark:text-red-300'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
                }`}
              >
                {g.label}
              </button>
            );
          })}
        </div>
      </div>

      <div className="flex flex-wrap items-center gap-1.5">
        {GROUP_TOOLS[group].map((pill) => {
          const isActive = activeTool === pill.id;
          return (
            <button
              key={pill.id}
              type="button"
              onClick={() => setActiveTool(pill.id)}
              className={`inline-flex items-center gap-1.5 rounded-xl border px-3 py-1.5 text-[12.5px] font-medium transition-all ${
                isActive
                  ? 'border-red-600 bg-red-600 text-white shadow-subtle'
                  : 'border-slate-200/80 bg-slate-50/70 text-slate-700 hover:border-red-300 hover:bg-red-50/60 hover:text-red-700 dark:border-slate-800 dark:bg-slate-950/60 dark:text-slate-300 dark:hover:border-red-800'
              }`}
            >
              {pill.icon}
              <span>{pill.label}</span>
            </button>
          );
        })}
      </div>
    </div>
  );

  const leftPanel = (
    <div className="space-y-4">
      <FileDropZone
        label="Tệp PDF làm việc chính"
        hint="Nạp 1 lần để dùng xuyên suốt cho các công cụ bên dưới (tùy chọn với Ghép PDF & Ảnh sang PDF)"
        accept=".pdf"
        selectedFile={primaryPdf}
        onFileSelected={(f) => {
          setPrimaryPdf(f);
          setOutputSession(null);
          setMergeList((prev) => (prev.some((x) => x.filePath === f.filePath) ? prev : [f, ...prev]));
        }}
        onClear={() => setPrimaryPdf(null)}
        sourceLabel="PDF Pro"
      />

      <div className="office-subcard">
        <PdfOrganizePanels
          activeTool={activeTool}
          primaryPdf={primaryPdf}
          running={running}
          mergeList={mergeList}
          setMergeList={setMergeList}
          imageList={imageList}
          setImageList={setImageList}
          onMultiUpload={handleMultiUpload}
          runPdfTool={runPdfTool}
        />

        <PdfSignStampPanels
          activeTool={activeTool}
          primaryPdf={primaryPdf}
          running={running}
          runPdfTool={runPdfTool}
          runPdfEndpoint={runPdfEndpoint}
        />

        <PdfSecurityArchivalPanels
          activeTool={activeTool}
          primaryPdf={primaryPdf}
          running={running}
          setRunning={setRunning}
          runPdfTool={runPdfTool}
          runPdfEndpoint={runPdfEndpoint}
        />
      </div>
    </div>
  );

  const resultPanel = outputSession ? (
    <ResultPreviewCard
      title={lastActionTitle || 'Xử lý PDF hoàn tất'}
      outputFile={outputSession}
      summaryItems={
        lastDetailText
          ? [{ label: 'Chi tiết thực thi', value: lastDetailText.slice(0, 120) }]
          : [{ label: 'Định dạng đầu ra', value: `.${outputSession.ext.toUpperCase()}` }]
      }
      extraActions={
        outputSession.ext.toLowerCase() === 'pdf' ? (
          <Button
            size="sm"
            variant="outline"
            icon={<FileCheck2 className="h-3.5 w-3.5" />}
            onClick={() => setPrimaryPdf(sessionFileToSelected(outputSession))}
          >
            Dùng làm PDF chính tiếp theo
          </Button>
        ) : null
      }
    />
  ) : undefined;

  return (
    <SplitWorkspace
      title="PDF Pro Studio — 20 Nghiệp vụ Toàn diện"
      subtitle="Tổ chức trang, tách MB/Bookmarks, chấm tọa độ mộc động & chữ ký trực quan, giáp lai, AcroForm, che PII, AES-256, PAdES & PDF/A-2b."
      badgeText="PyMuPDF Local 20-in-1"
      accent="pdf"
      topToolbar={topToolbar}
      leftPanel={leftPanel}
      resultPanel={resultPanel}
      previewTarget={previewTarget}
      compareSourceTarget={sourcePreviewTarget}
      rightHeaderExtra={<Badge tone="red">100% Xử lý Local</Badge>}
    />
  );
}
