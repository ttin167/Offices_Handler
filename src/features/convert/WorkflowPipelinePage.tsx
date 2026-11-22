import { useEffect, useState } from 'react';
import { ArrowDown, ArrowUp, Plus, Trash2, Workflow } from 'lucide-react';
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
import { buildDownloadUrl, buildPreviewUrl, runAsyncJob } from '../../services/api';
import type { SessionFile } from '../../types/workspace';

interface PipelineStepItem {
  id: string;
  action: string;
  params: Record<string, string>;
}

const ACTION_OPTIONS: Array<{ value: string; label: string; defaultParams: Record<string, string> }> = [
  {
    value: 'docx_sanitize_vietnamese',
    label: 'Làm sạch Unicode & Nháy thông minh tiếng Việt (DOCX)',
    defaultParams: {},
  },
  {
    value: 'docx_apply_preset',
    label: 'Chuẩn hóa Nghị định 30/2020/NĐ-CP (DOCX)',
    defaultParams: { org_name: 'CƠ QUAN CHỦ QUẢN', dept_name: 'ĐƠN VỊ BAN HÀNH', doc_number: '01/BC-ĐV' },
  },
  {
    value: 'doc_security_sanitize',
    label: 'Khử mã độc Deep CDR & Xóa Metadata nhạy cảm',
    defaultParams: {},
  },
  {
    value: 'doc_redact_pii',
    label: 'Che ẩn PII (CCCD 12 số, SĐT VN, Email)',
    defaultParams: {},
  },
  {
    value: 'convert',
    label: 'Chuyển đổi định dạng (PDF / DOCX / MD / HTML)',
    defaultParams: { target_format: '.pdf' },
  },
  {
    value: 'pdf_watermark',
    label: 'Đóng dấu chìm bản quyền PDF (Watermark)',
    defaultParams: { text: 'TÀI LIỆU NỘI BỘ' },
  },
  {
    value: 'pdf_flatten',
    label: 'Làm phẳng PDF (Chống sửa lớp/Form)',
    defaultParams: {},
  },
  {
    value: 'pdf_to_pdfa',
    label: 'Chuyển đổi lưu trữ dài hạn PDF/A-2b',
    defaultParams: {},
  },
  {
    value: 'xlsx_to_brief',
    label: 'Tổng hợp Excel thành Báo cáo Tóm tắt Word',
    defaultParams: { target_format: 'docx', title: 'Báo cáo Tóm tắt Tự động' },
  },
];

const PIPELINE_PRESETS: Array<{ name: string; steps: Array<{ action: string; params: Record<string, string> }> }> = [
  {
    name: 'Hồ sơ NĐ30 Sạch -> Xuất PDF',
    steps: [
      { action: 'docx_sanitize_vietnamese', params: {} },
      { action: 'docx_apply_preset', params: { org_name: 'ỦY BAN NHÂN DÂN', dept_name: 'VĂN PHÒNG', doc_number: '01/BC-VP' } },
      { action: 'doc_security_sanitize', params: {} },
      { action: 'convert', params: { target_format: '.pdf' } },
    ],
  },
  {
    name: 'Bảo mật Deep CDR -> Lưu trữ PDF/A-2b',
    steps: [
      { action: 'doc_security_sanitize', params: {} },
      { action: 'convert', params: { target_format: '.pdf' } },
      { action: 'pdf_to_pdfa', params: {} },
    ],
  },
  {
    name: 'Excel -> Báo cáo Word NĐ30 An toàn',
    steps: [
      { action: 'xlsx_to_brief', params: { target_format: 'docx', title: 'Báo cáo Tổng hợp Số liệu' } },
      { action: 'docx_apply_preset', params: { org_name: 'PHÒNG TÀI CHÍNH', dept_name: 'BAN PHÂN TÍCH', doc_number: '12/BC-TC' } },
      { action: 'doc_security_sanitize', params: {} },
    ],
  },
];

export function WorkflowPipelinePage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [sourceFile, setSourceFile] = useState<SelectedFileInfo | null>(null);
  const [pipelineName, setPipelineName] = useState(PIPELINE_PRESETS[0].name);
  const [steps, setSteps] = useState<PipelineStepItem[]>(
    PIPELINE_PRESETS[0].steps.map((s, idx) => ({ id: `st-${idx}-${Date.now()}`, action: s.action, params: { ...s.params } }))
  );
  const [newAction, setNewAction] = useState(ACTION_OPTIONS[0].value);

  const [running, setRunning] = useState(false);
  const [progressPct, setProgressPct] = useState(0);
  const [progressMsg, setProgressMsg] = useState('');
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [stepCountDone, setStepCountDone] = useState<number>(0);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (hf && ['docx', 'pdf', 'xlsx', 'md', 'html'].includes(hf.ext.toLowerCase())) {
      setSourceFile(sessionFileToSelected(hf));
    }
  }, [consumeHandoffFile]);

  const applyPreset = (idx: number) => {
    const preset = PIPELINE_PRESETS[idx];
    if (!preset) return;
    setPipelineName(preset.name);
    setSteps(
      preset.steps.map((s, i) => ({
        id: `st-${idx}-${i}-${Date.now()}`,
        action: s.action,
        params: { ...s.params },
      }))
    );
  };

  const handleAddStep = () => {
    const opt = ACTION_OPTIONS.find((o) => o.value === newAction) || ACTION_OPTIONS[0];
    setSteps((prev) => [...prev, { id: `st-${Date.now()}-${Math.random()}`, action: opt.value, params: { ...opt.defaultParams } }]);
  };

  const handleMove = (index: number, delta: -1 | 1) => {
    setSteps((prev) => {
      const target = index + delta;
      if (target < 0 || target >= prev.length) return prev;
      const copy = [...prev];
      const [item] = copy.splice(index, 1);
      copy.splice(target, 0, item);
      return copy;
    });
  };

  const handleUpdateParam = (stepId: string, key: string, value: string) => {
    setSteps((prev) =>
      prev.map((s) => (s.id === stepId ? { ...s, params: { ...s.params, [key]: value } } : s))
    );
  };

  const handleRunPipeline = async () => {
    if (!sourceFile) {
      toast.warning('Chưa chọn tệp đầu vào', 'Vui lòng tải lên tệp cần chạy qua chuỗi Pipeline.');
      return;
    }
    if (steps.length === 0) {
      toast.warning('Pipeline đang trống', 'Vui lòng thêm ít nhất 1 bước xử lý.');
      return;
    }

    setRunning(true);
    setProgressPct(5);
    setProgressMsg('Đang khởi chạy Workflow Pipeline...');
    try {
      const raw = await runAsyncJob(
        'pipeline-run',
        {
          input_path: sourceFile.filePath,
          pipeline_spec: {
            name: pipelineName.trim() || 'Antigravity Workflow Pipeline',
            steps: steps.map((s) => ({ action: s.action, params: s.params })),
          },
        },
        (pct, msg) => {
          setProgressPct(pct);
          if (msg) setProgressMsg(msg);
        }
      );
      const fname = String(raw.filename || 'pipeline_output');
      const sf = addSessionFile({
        filePath: String(raw.output_file || fname),
        filename: fname,
        previewUrl: buildPreviewUrl(fname),
        downloadUrl: String(raw.download_url || buildDownloadUrl(fname)),
        sourceLabel: `Pipeline (${steps.length} bước)`,
      });
      setOutputSession(sf);
      setStepCountDone(steps.length);
      toast.success(`Hoàn tất chuỗi Pipeline ${steps.length} bước`, fname);
    } catch (err) {
      toast.error('Lỗi thực thi Pipeline', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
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
      <FileDropZone
        label="Tài liệu đầu vào cho chuỗi Pipeline (.docx, .pdf, .xlsx, .md, .html)"
        accept=".docx,.pdf,.xlsx,.md,.markdown,.html,.htm"
        selectedFile={sourceFile}
        onFileSelected={(f) => {
          setSourceFile(f);
          setOutputSession(null);
        }}
        onClear={() => setSourceFile(null)}
        sourceLabel="Workflow Pipeline"
      />

      <div>
        <label className="mb-1.5 block text-xs font-medium text-slate-700 dark:text-slate-300">
          Kịch bản mẫu 1-Click
        </label>
        <div className="flex flex-wrap gap-1.5">
          {PIPELINE_PRESETS.map((p, idx) => (
            <button
              key={p.name}
              type="button"
              onClick={() => applyPreset(idx)}
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-indigo-400 hover:bg-indigo-50/70 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
            >
              {p.name}
            </button>
          ))}
        </div>
      </div>

      <div className="space-y-2 rounded-xl border border-slate-200 bg-slate-50/70 p-3 dark:border-slate-800 dark:bg-slate-900/50">
        <div className="flex items-center justify-between">
          <span className="text-xs font-semibold text-slate-800 dark:text-slate-100">
            Danh sách bước thực thi ({steps.length} bước)
          </span>
        </div>

        <div className="space-y-2">
          {steps.map((step, idx) => {
            const meta = ACTION_OPTIONS.find((o) => o.value === step.action);
            return (
              <div
                key={step.id}
                className="space-y-2 rounded-lg border border-slate-200 bg-white p-2.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              >
                <div className="flex items-center justify-between gap-2">
                  <div className="flex min-w-0 items-center gap-2">
                    <span className="flex h-5 w-5 shrink-0 items-center justify-center rounded-full bg-indigo-100 text-[10px] font-bold text-indigo-700 dark:bg-indigo-950 dark:text-indigo-300">
                      {idx + 1}
                    </span>
                    <span className="truncate font-medium text-slate-800 dark:text-slate-100">
                      {meta?.label || step.action}
                    </span>
                  </div>
                  <div className="flex items-center gap-1 shrink-0">
                    <button
                      type="button"
                      disabled={idx === 0}
                      onClick={() => handleMove(idx, -1)}
                      className="rounded p-1 text-slate-400 hover:bg-slate-100 disabled:opacity-30 dark:hover:bg-slate-800"
                      aria-label="Lên"
                    >
                      <ArrowUp className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      disabled={idx === steps.length - 1}
                      onClick={() => handleMove(idx, 1)}
                      className="rounded p-1 text-slate-400 hover:bg-slate-100 disabled:opacity-30 dark:hover:bg-slate-800"
                      aria-label="Xuống"
                    >
                      <ArrowDown className="h-3.5 w-3.5" />
                    </button>
                    <button
                      type="button"
                      onClick={() => setSteps((prev) => prev.filter((s) => s.id !== step.id))}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                      aria-label="Xóa bước"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                </div>

                {(step.action === 'convert' || step.action === 'xlsx_to_brief') ? (
                  <div className="flex items-center gap-2">
                    <span className="text-[11px] text-slate-500">Định dạng đích:</span>
                    <select
                      value={step.params.target_format || '.pdf'}
                      onChange={(e) => handleUpdateParam(step.id, 'target_format', e.target.value)}
                      className="rounded border border-slate-200 bg-white px-2 py-1 text-[11px] dark:border-slate-700 dark:bg-slate-900"
                    >
                      <option value=".pdf">.pdf</option>
                      <option value=".docx">.docx</option>
                      <option value=".md">.md</option>
                      <option value=".html">.html</option>
                    </select>
                  </div>
                ) : null}

                {step.action === 'pdf_watermark' ? (
                  <input
                    type="text"
                    value={step.params.text || ''}
                    onChange={(e) => handleUpdateParam(step.id, 'text', e.target.value)}
                    placeholder="Nội dung Watermark..."
                    className="w-full rounded border border-slate-200 px-2 py-1 text-[11px] dark:border-slate-700 dark:bg-slate-900"
                  />
                ) : null}

                {step.action === 'docx_apply_preset' ? (
                  <div className="grid grid-cols-2 gap-1.5">
                    <input
                      type="text"
                      value={step.params.org_name || ''}
                      onChange={(e) => handleUpdateParam(step.id, 'org_name', e.target.value)}
                      placeholder="Cơ quan chủ quản"
                      className="rounded border border-slate-200 px-2 py-1 text-[11px] dark:border-slate-700 dark:bg-slate-900"
                    />
                    <input
                      type="text"
                      value={step.params.doc_number || ''}
                      onChange={(e) => handleUpdateParam(step.id, 'doc_number', e.target.value)}
                      placeholder="Số ký hiệu văn bản"
                      className="rounded border border-slate-200 px-2 py-1 text-[11px] dark:border-slate-700 dark:bg-slate-900"
                    />
                  </div>
                ) : null}
              </div>
            );
          })}
        </div>

        <div className="flex gap-2 pt-1">
          <select
            value={newAction}
            onChange={(e) => setNewAction(e.target.value)}
            className="flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
          >
            {ACTION_OPTIONS.map((opt) => (
              <option key={opt.value} value={opt.value}>
                {opt.label}
              </option>
            ))}
          </select>
          <Button size="sm" variant="outline" icon={<Plus className="h-3.5 w-3.5" />} onClick={handleAddStep}>
            Thêm bước
          </Button>
        </div>
      </div>

      {running ? (
        <div className="space-y-1.5 rounded-xl border border-indigo-200 bg-indigo-50/70 p-3 text-xs dark:border-indigo-900/50 dark:bg-indigo-950/30">
          <div className="flex items-center justify-between font-medium text-indigo-800 dark:text-indigo-200">
            <span className="truncate">{progressMsg || 'Đang chạy Pipeline...'}</span>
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

      <Button
        variant="primary"
        loading={running}
        disabled={!sourceFile || steps.length === 0}
        icon={<Workflow className="h-4 w-4" />}
        onClick={handleRunPipeline}
        className="w-full bg-indigo-600 hover:bg-indigo-700"
      >
        Chạy Chuỗi Pipeline ({steps.length} bước)
      </Button>
    </div>
  );

  return (
    <SplitWorkspace
      title="Workflow Pipeline Studio — Tự Động Hóa Đa Bước"
      subtitle="Nối nhiều tác vụ xử lý liên hoàn trên một tệp nguồn và tự động dọn dẹp tệp trung gian theo Guard ERR_PIPE_001."
      badgeText="Multi-Step Engine"
      accent="studio"
      leftPanel={leftPanel}
      resultPanel={
        outputSession ? (
          <ResultPreviewCard
            title="Hoàn tất chuỗi Pipeline"
            outputFile={outputSession}
            summaryItems={[
              { label: 'Kịch bản', value: pipelineName },
              { label: 'Số bước đã chạy', value: stepCountDone },
            ]}
          />
        ) : undefined
      }
      previewTarget={previewTarget}
      rightHeaderExtra={<Badge tone="indigo">ERR_PIPE_001 Guard</Badge>}
    />
  );
}
