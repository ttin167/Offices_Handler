import { useEffect, useState } from 'react';
import { Download, FileText, Sigma } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import { Badge, Button, ResultPreviewCard } from '../../components/ui';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import { apiPost, buildDownloadUrl, buildPreviewUrl } from '../../services/api';
import type { SessionFile } from '../../types/workspace';

interface MathToken {
  text: string;
  is_italic?: boolean;
  is_bold?: boolean;
  is_subscript?: boolean;
  is_superscript?: boolean;
  scale_size?: number;
}

interface MathParseResponse {
  success: boolean;
  tokens?: MathToken[];
}

interface MathExportResponse {
  success: boolean;
  filename: string;
  download_url?: string;
  elapsed?: number;
}

const SYMBOL_PALETTE: Array<{ label: string; snippet: string }> = [
  { label: 'Phân số', snippet: '\\frac{a}{b}' },
  { label: 'Căn bậc 2', snippet: '\\sqrt{x}' },
  { label: 'Tổng Sigma', snippet: '\\sum_{i=1}^{n} x_i' },
  { label: 'Tích phân', snippet: '\\int_{a}^{b} f(x)\\,dx' },
  { label: 'Lũy thừa', snippet: '^{2}' },
  { label: 'Chỉ số dưới', snippet: '_{i}' },
  { label: 'Delta Δ', snippet: '\\Delta ' },
  { label: 'Alpha α', snippet: '\\alpha ' },
  { label: 'Beta β', snippet: '\\beta ' },
  { label: 'Pi π', snippet: '\\pi ' },
  { label: '≈', snippet: '\\approx ' },
  { label: '±', snippet: '\\pm ' },
  { label: '≤', snippet: '\\le ' },
  { label: '≥', snippet: '\\ge ' },
  { label: '×', snippet: '\\times ' },
];

const MATH_PRESETS: Array<{ label: string; title: string; latex: string }> = [
  {
    label: 'Động học Vật lý',
    title: 'Phương trình Động học Chất điểm',
    latex: 'Phương trình vận tốc tức thời:\n$$v(t) = v_{0} + a \\cdot t$$\nGia tốc trung bình $a = \\frac{\\Delta v}{\\Delta t} \\approx 9.8\\text{ m/s}^{2}$.',
  },
  {
    label: 'Tài chính / Lãi kép',
    title: 'Công thức Giá trị Tương lai (Compound Interest)',
    latex: 'Giá trị tương lai tích lũy sau $n$ kỳ:\n$$FV = PV \\times \\left(1 + \\frac{r}{m}\\right)^{m \\cdot n}$$\nVới lãi suất danh nghĩa $r$ và số kỳ ghép lãi $m$.',
  },
  {
    label: 'Nghiệm Bậc 2',
    title: 'Công thức Nghiệm Phương trình Bậc Hai',
    latex: 'Cho phương trình $ax^{2} + bx + c = 0$ ($a \\neq 0$):\n$$\\Delta = b^{2} - 4ac$$\nNghiệm thực khi $\\Delta \\ge 0$: $x_{1,2} = \\frac{-b \\pm \\sqrt{\\Delta}}{2a}$.',
  },
];

export function MathStudioPage() {
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [title, setTitle] = useState(MATH_PRESETS[0].title);
  const [latex, setLatex] = useState(MATH_PRESETS[0].latex);
  const [tokens, setTokens] = useState<MathToken[]>([]);
  const [parsing, setParsing] = useState(false);
  const [exporting, setExporting] = useState(false);
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [elapsedSec, setElapsedSec] = useState<number | null>(null);

  useEffect(() => {
    let cancelled = false;
    if (!latex.trim()) {
      setTokens([]);
      return;
    }
    const timer = window.setTimeout(async () => {
      setParsing(true);
      try {
        const res = await apiPost<MathParseResponse>('/api/math/parse', { latex });
        if (!cancelled) setTokens(res.tokens || []);
      } catch {
        if (!cancelled) setTokens([]);
      } finally {
        if (!cancelled) setParsing(false);
      }
    }, 220);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [latex]);

  const handleInsertSnippet = (snippet: string) => {
    setLatex((prev) => `${prev}${prev && !prev.endsWith(' ') && !prev.endsWith('\n') ? ' ' : ''}${snippet}`);
  };

  const handleExport = async () => {
    if (!latex.trim()) {
      toast.warning('Thiếu nội dung công thức', 'Vui lòng nhập hoặc dán công thức LaTeX.');
      return;
    }
    setExporting(true);
    try {
      const res = await apiPost<MathExportResponse>('/api/math/export', {
        title: title.trim() || 'Công Thức Toán Học',
        latex,
      });
      const sf = addSessionFile({
        filePath: res.filename,
        filename: res.filename,
        previewUrl: buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: 'Math OMML -> DOCX',
      });
      setOutputSession(sf);
      setElapsedSec(res.elapsed ?? null);
      toast.success('Đã xuất công thức toán sang Word (.docx)', res.filename);
    } catch (err) {
      toast.error('Lỗi xuất tài liệu công thức', err instanceof Error ? err.message : String(err));
    } finally {
      setExporting(false);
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
    : null;

  const leftPanel = (
    <div className="space-y-4">
      <div>
        <label className="mb-1.5 block text-xs font-medium text-slate-700 dark:text-slate-300">
          Mẫu công thức có sẵn
        </label>
        <div className="flex flex-wrap gap-1.5">
          {MATH_PRESETS.map((p) => (
            <button
              key={p.label}
              type="button"
              onClick={() => {
                setTitle(p.title);
                setLatex(p.latex);
              }}
              className="rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:border-blue-400 hover:bg-blue-50/70 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-200"
            >
              {p.label}
            </button>
          ))}
        </div>
      </div>

      <div>
        <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">
          Tiêu đề tài liệu Word xuất ra
        </label>
        <input
          type="text"
          value={title}
          onChange={(e) => setTitle(e.target.value)}
          placeholder="Nhập tiêu đề tài liệu..."
          className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
        />
      </div>

      <div>
        <label className="mb-1.5 block text-xs font-medium text-slate-700 dark:text-slate-300">
          Chèn nhanh ký hiệu LaTeX
        </label>
        <div className="flex flex-wrap gap-1">
          {SYMBOL_PALETTE.map((sym) => (
            <button
              key={sym.label}
              type="button"
              onClick={() => handleInsertSnippet(sym.snippet)}
              className="rounded border border-slate-200 bg-slate-50 px-2 py-1 text-[11px] font-medium text-slate-700 hover:bg-blue-50 hover:text-blue-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
            >
              {sym.label}
            </button>
          ))}
        </div>
      </div>

      <div>
        <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">
          Nội dung văn bản &amp; LaTeX ($...$ hoặc $$...$$)
        </label>
        <textarea
          rows={7}
          value={latex}
          onChange={(e) => setLatex(e.target.value)}
          placeholder="Nhập văn bản kèm $công thức$..."
          className="w-full rounded-lg border border-slate-200 bg-white p-2.5 font-mono text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
        />
      </div>

      <div className="rounded-xl border border-blue-200 bg-blue-50/50 p-3 dark:border-blue-900/50 dark:bg-blue-950/30">
        <div className="mb-1.5 flex items-center justify-between text-[11px] font-semibold text-blue-800 dark:text-blue-200">
          <span>Xem trước phân giải OpenXML Tokens</span>
          {parsing ? <span className="font-normal text-blue-500">Đang phân tích...</span> : null}
        </div>
        <div className="min-h-[42px] rounded-lg border border-blue-100 bg-white px-3 py-2 font-serif text-sm text-slate-900 dark:border-blue-900/40 dark:bg-slate-950 dark:text-slate-100">
          {tokens.length === 0 ? (
            <span className="text-xs italic text-slate-400">Chưa có token toán học để xem trước.</span>
          ) : (
            tokens.map((tok, i) => {
              const cls = [tok.is_bold ? 'font-bold' : '', tok.is_italic ? 'italic' : ''].filter(Boolean).join(' ');
              if (tok.is_superscript) {
                return (
                  <sup key={i} className={cls}>
                    {tok.text}
                  </sup>
                );
              }
              if (tok.is_subscript) {
                return (
                  <sub key={i} className={cls}>
                    {tok.text}
                  </sub>
                );
              }
              return (
                <span key={i} className={cls}>
                  {tok.text}
                </span>
              );
            })
          )}
        </div>
      </div>

      <Button
        accent="word"
        loading={exporting}
        disabled={!latex.trim()}
        icon={<Sigma className="h-4 w-4" />}
        onClick={handleExport}
        className="w-full"
      >
        Xuất Công thức sang Word (.docx)
      </Button>
    </div>
  );

  return (
    <SplitWorkspace
      title="Biên Tập Công Thức Toán Học (LaTeX → Word)"
      subtitle="Phân giải cú pháp LaTeX inline & block thành token chỉ số trên/dưới chuẩn OMML và xuất trực tiếp ra tệp Microsoft Word (.docx)."
      badgeText="Native OMML"
      accent="word"
      leftPanel={leftPanel}
      resultPanel={
        outputSession ? (
          <ResultPreviewCard
            title="Đã xuất tài liệu Word Công thức Toán"
            outputFile={outputSession}
            summaryItems={[
              { label: 'Số tokens', value: tokens.length },
              ...(elapsedSec !== null ? [{ label: 'Thời gian', value: `${elapsedSec.toFixed(2)}s` }] : []),
            ]}
            extraActions={
              outputSession.downloadUrl ? (
                <a
                  href={outputSession.downloadUrl}
                  download={outputSession.filename}
                  className="inline-flex items-center gap-1 rounded-lg border border-blue-200 bg-blue-50 px-2.5 py-1 text-xs font-medium text-blue-700 hover:bg-blue-100"
                >
                  <Download className="h-3.5 w-3.5" />
                  <span>Tải DOCX</span>
                </a>
              ) : undefined
            }
          />
        ) : undefined
      }
      previewTarget={previewTarget}
      rightHeaderExtra={
        <Badge tone="blue">
          <FileText className="mr-1 inline h-3 w-3" />
          OpenXML Math Engine
        </Badge>
      }
    />
  );
}
