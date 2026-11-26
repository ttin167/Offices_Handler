import { useEffect, useState } from 'react';
import { ImagePlus, Sparkles } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
  Badge,
  Button,
  CollapsibleSection,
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

type EnhanceMode = 'natural' | 'document' | 'cloud_hybrid';

interface EnhanceResponse {
  success?: boolean;
  filename: string;
  download_url?: string;
  preview_url?: string;
  output_path?: string;
  width?: number;
  height?: number;
  dpi?: number;
  scale?: number;
  mode?: string;
  perspective_applied?: boolean;
  elapsed_sec?: number;
}

const MODE_OPTIONS: Array<{ id: EnhanceMode; title: string; desc: string }> = [
  {
    id: 'natural',
    title: 'Ảnh chụp / Kỷ niệm (Natural)',
    desc: 'Khử nhòe quang học Richardson-Lucy khóa biên & hạt phim mịn — giữ 100% nét mặt gốc, không ghép mặt giả.',
  },
  {
    id: 'document',
    title: 'Giấy tờ Scan / Hóa đơn',
    desc: 'Nắn phẳng 4 góc + chuẩn hóa ánh sáng khử bóng tối giúp chữ rõ nét trước khi OCR hoặc xuất PDF.',
  },
  {
    id: 'cloud_hybrid',
    title: 'Cloud Hybrid (Gemini API)',
    desc: 'Tiền xử lý cắt phẳng cục bộ rồi gửi lên Gemini Image API để phục chế toàn khung (cần GEMINI_API_KEY).',
  },
];

export function ImageEnhancePage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [sourceFile, setSourceFile] = useState<SelectedFileInfo | null>(null);
  const [mode, setMode] = useState<EnhanceMode>('natural');
  const [scale, setScale] = useState<1 | 2 | 4>(2);
  const [autoCropPerspective, setAutoCropPerspective] = useState(true);
  const [deblurStrength, setDeblurStrength] = useState(0.55);
  const [addFilmGrain, setAddFilmGrain] = useState(true);
  const [filterRedStamp, setFilterRedStamp] = useState(false);
  const [outputFormat, setOutputFormat] = useState<'png' | 'jpg'>('png');
  const [cloudApiKey, setCloudApiKey] = useState('');
  const [cloudPrompt, setCloudPrompt] = useState('');

  const [running, setRunning] = useState(false);
  const [progressPct, setProgressPct] = useState(0);
  const [progressMsg, setProgressMsg] = useState('');
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [meta, setMeta] = useState<{
    dims?: string;
    dpi?: number;
    perspective?: boolean;
    elapsed?: number;
  }>({});

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (
      hf &&
      ['png', 'jpg', 'jpeg', 'webp', 'bmp', 'tif', 'tiff', 'pdf'].includes(
        hf.ext.toLowerCase(),
      )
    ) {
      setSourceFile(sessionFileToSelected(hf));
    }
  }, [consumeHandoffFile]);

  const handleRunEnhance = async () => {
    if (!sourceFile) {
      toast.warning(
        'Chưa chọn ảnh hoặc tài liệu',
        'Vui lòng tải lên ảnh chụp (.jpg, .png, .webp) hoặc PDF trang đầu.',
      );
      return;
    }

    setRunning(true);
    setProgressPct(8);
    setProgressMsg('Đang khởi tạo pipeline làm phẳng & khử nhòe...');
    try {
      const payload: Record<string, unknown> = {
        file_path: sourceFile.filePath,
        mode,
        scale,
        auto_crop_perspective: autoCropPerspective,
        deblur_strength: deblurStrength,
        add_film_grain: addFilmGrain,
        filter_red_stamp: filterRedStamp,
        output_format: outputFormat,
      };
      if (mode === 'cloud_hybrid') {
        if (cloudApiKey.trim()) payload.cloud_api_key = cloudApiKey.trim();
        if (cloudPrompt.trim()) payload.cloud_prompt = cloudPrompt.trim();
      }

      const raw = await runAsyncJob('image-enhance', payload, (pct, msg) => {
        setProgressPct(pct);
        if (msg) setProgressMsg(msg);
      });
      const res = raw as unknown as EnhanceResponse;
      const sf = addSessionFile({
        filePath: res.output_path || res.filename,
        filename: res.filename,
        previewUrl: res.preview_url || buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: `Làm nét ${scale}x (${mode})`,
      });
      setOutputSession(sf);
      setMeta({
        dims: res.width && res.height ? `${res.width} × ${res.height} px` : undefined,
        dpi: res.dpi,
        perspective: res.perspective_applied,
        elapsed: res.elapsed_sec,
      });
      toast.success('Đã hoàn tất tăng nét & làm phẳng ảnh', res.filename);
    } catch (err) {
      toast.error(
        'Xử lý ảnh thất bại',
        err instanceof Error ? err.message : String(err),
      );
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

  const compareSourceTarget =
    outputSession && sourceFile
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
        label="Ảnh chụp điện thoại, ảnh cũ hoặc trang PDF scan (.jpg, .png, .webp, .pdf)"
        accept=".png,.jpg,.jpeg,.webp,.bmp,.tif,.tiff,.pdf"
        selectedFile={sourceFile}
        onFileSelected={(f) => {
          setSourceFile(f);
          setOutputSession(null);
        }}
        onClear={() => {
          setSourceFile(null);
          setOutputSession(null);
        }}
        sourceLabel="Làm phẳng & Tăng nét"
      />

      <div className="space-y-2">
        <label className="block text-xs font-semibold text-slate-700 dark:text-slate-300">
          Chế độ xử lý
        </label>
        <div className="space-y-2">
          {MODE_OPTIONS.map((opt) => {
            const active = mode === opt.id;
            return (
              <button
                key={opt.id}
                type="button"
                onClick={() => setMode(opt.id)}
                className={`w-full rounded-xl border p-2.5 text-left transition-all ${
                  active
                    ? 'border-indigo-500 bg-indigo-50/70 shadow-subtle dark:border-indigo-500 dark:bg-indigo-950/40'
                    : 'border-slate-200 bg-white hover:border-slate-300 dark:border-slate-800 dark:bg-slate-900'
                }`}
              >
                <div className="flex items-center justify-between">
                  <span className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                    {opt.title}
                  </span>
                  {opt.id === 'natural' ? (
                    <Badge tone="indigo">Khuyên dùng</Badge>
                  ) : null}
                </div>
                <p className="mt-0.5 text-[11px] leading-relaxed text-slate-500 dark:text-slate-400">
                  {opt.desc}
                </p>
              </button>
            );
          })}
        </div>
      </div>

      <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
        <div>
          <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">
            Hệ số nâng độ phân giải
          </label>
          <select
            value={scale}
            onChange={(e) => setScale(Number(e.target.value) as 1 | 2 | 4)}
            className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
          >
            <option value={1}>1x — Giữ nguyên kích thước (chỉ nắn phẳng &amp; khử nhòe)</option>
            <option value={2}>2x — Phóng nét tiêu chuẩn (nhanh)</option>
            <option value={4}>4x — Độ phân giải cao 300 DPI (in ấn)</option>
          </select>
        </div>

        <div>
          <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">
            Định dạng xuất (300 DPI)
          </label>
          <select
            value={outputFormat}
            onChange={(e) => setOutputFormat(e.target.value as 'png' | 'jpg')}
            className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
          >
            <option value="png">PNG Lossless (không nén mất nét)</option>
            <option value="jpg">JPEG Chất lượng 95% (nhẹ hơn)</option>
          </select>
        </div>
      </div>

      <CollapsibleSection title="Tùy chỉnh phối cảnh & quang học" defaultOpen>
        <div className="space-y-3 text-xs text-slate-700 dark:text-slate-300">
          <label className="flex items-center gap-2">
            <input
              type="checkbox"
              checked={autoCropPerspective}
              onChange={(e) => setAutoCropPerspective(e.target.checked)}
            />
            <span>Tự động tìm 4 góc giấy / ảnh để căn phẳng và cắt viền ngoài</span>
          </label>

          {mode !== 'cloud_hybrid' ? (
            <div>
              <div className="mb-1 flex items-center justify-between">
                <span>Cường độ khử nhòe quang học (Richardson-Lucy)</span>
                <span className="font-mono text-[11px] font-semibold">
                  {Math.round(deblurStrength * 100)}%
                </span>
              </div>
              <input
                type="range"
                min={0}
                max={1}
                step={0.05}
                value={deblurStrength}
                onChange={(e) => setDeblurStrength(Number(e.target.value))}
                className="w-full accent-indigo-600"
              />
            </div>
          ) : null}

          {mode === 'natural' ? (
            <label className="flex items-center gap-2">
              <input
                type="checkbox"
                checked={addFilmGrain}
                onChange={(e) => setAddFilmGrain(e.target.checked)}
              />
              <span>Thêm hạt phim bạc mịn tự nhiên (giảm cảm giác bệt nhựa)</span>
            </label>
          ) : null}

          {mode === 'document' ? (
            <label className="flex items-center gap-2">
              <input
                type="checkbox"
                checked={filterRedStamp}
                onChange={(e) => setFilterRedStamp(e.target.checked)}
              />
              <span>Khử mực dấu mộc đỏ HSV trước khi OCR</span>
            </label>
          ) : null}

          {mode === 'cloud_hybrid' ? (
            <div className="space-y-2 rounded-lg border border-amber-200 bg-amber-50/60 p-2.5 dark:border-amber-900/50 dark:bg-amber-950/20">
              <p className="text-[11px] text-amber-800 dark:text-amber-200">
                Ảnh sẽ được nắn phẳng cục bộ trước, sau đó gửi lên Google Gemini Image API (bỏ trống Key nếu máy chủ đã đặt biến môi trường GEMINI_API_KEY).
              </p>
              <input
                type="password"
                placeholder="GEMINI_API_KEY (tùy chọn ghi đè)"
                value={cloudApiKey}
                onChange={(e) => setCloudApiKey(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              />
              <textarea
                rows={2}
                placeholder="Yêu cầu phục chế tùy chỉnh (để trống dùng prompt bảo toàn nhân dạng mặc định)"
                value={cloudPrompt}
                onChange={(e) => setCloudPrompt(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              />
            </div>
          ) : null}
        </div>
      </CollapsibleSection>

      {running ? (
        <div className="space-y-1.5 rounded-xl border border-indigo-200 bg-indigo-50/70 p-3 text-xs dark:border-indigo-900/50 dark:bg-indigo-950/30">
          <div className="flex items-center justify-between font-medium text-indigo-800 dark:text-indigo-200">
            <span className="truncate">{progressMsg || 'Đang xử lý ảnh...'}</span>
            <span className="font-mono">{Math.round(progressPct)}%</span>
          </div>
          <div className="h-2 w-full overflow-hidden rounded-full bg-indigo-200 dark:bg-indigo-900">
            <div
              className="h-full bg-indigo-600 transition-all duration-300"
              style={{ width: `${Math.min(100, Math.max(8, progressPct))}%` }}
            />
          </div>
        </div>
      ) : null}
    </div>
  );

  const stickyFooter = (
    <Button
      variant="primary"
      loading={running}
      disabled={!sourceFile}
      icon={mode === 'cloud_hybrid' ? <Sparkles className="h-4 w-4" /> : <ImagePlus className="h-4 w-4" />}
      onClick={handleRunEnhance}
      className="w-full bg-indigo-600 hover:bg-indigo-700"
    >
      {mode === 'cloud_hybrid'
        ? 'Tiền xử lý & Phục chế Cloud AI'
        : `Làm phẳng & Tăng nét ${scale}x (300 DPI)`}
    </Button>
  );

  return (
    <SplitWorkspace
      title="Làm Phẳng & Tăng Nét Ảnh Chụp / Scan (4x)"
      subtitle="Tự động bắt 4 góc nắn thẳng phối cảnh, khử nhòe quang học Richardson-Lucy khóa vòng sáng (không ghép mặt giả AI) và xuất ảnh 300 DPI."
      badgeText="Homography + RL Deblur"
      accent="studio"
      leftPanel={leftPanel}
      stickyFooter={stickyFooter}
      resultPanel={
        outputSession ? (
          <ResultPreviewCard
            title="Xử lý & tăng nét ảnh hoàn tất"
            outputFile={outputSession}
            summaryItems={[
              ...(meta.dims ? [{ label: 'Kích thước', value: meta.dims }] : []),
              ...(meta.dpi ? [{ label: 'Mật độ in', value: `${meta.dpi} DPI` }] : []),
              ...(meta.perspective !== undefined
                ? [{ label: 'Nắn phẳng 4 góc', value: meta.perspective ? 'Đã căn thẳng' : 'Giữ nguyên khung' }]
                : []),
              ...(meta.elapsed !== undefined ? [{ label: 'Thời gian', value: `${meta.elapsed.toFixed(2)}s` }] : []),
            ]}
          />
        ) : undefined
      }
      previewTarget={previewTarget}
      compareSourceTarget={compareSourceTarget}
      rightHeaderExtra={
        <Badge tone="indigo">
          {mode === 'cloud_hybrid' ? 'Hybrid Pre-Clean + Cloud' : '100% Offline • Không ghép mặt giả'}
        </Badge>
      }
    />
  );
}
