import { useEffect, useState } from 'react';
import { FileDiff } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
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
import { apiPost, buildDownloadUrl, buildPreviewUrl } from '../../services/api';
import type { SessionFile } from '../../types/workspace';

interface DiffTokenChunk {
  op: 'equal' | 'insert' | 'delete';
  text: string;
}

interface SideBySideBlock {
  index: number;
  kind: 'equal' | 'insert' | 'delete' | 'replace';
  left: string;
  right: string;
  chunks?: DiffTokenChunk[];
}

export function WordDiffPage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [docA, setDocA] = useState<SelectedFileInfo | null>(null);
  const [docB, setDocB] = useState<SelectedFileInfo | null>(null);
  const [author, setAuthor] = useState('Phòng Pháp chế / Văn thư');
  const [outputName, setOutputName] = useState('');

  const [running, setRunning] = useState(false);
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [diffSummary, setDiffSummary] = useState<{ insertions?: number; deletions?: number } | null>(null);
  const [diffBlocks, setDiffBlocks] = useState<SideBySideBlock[]>([]);
  const [showChangedOnly, setShowChangedOnly] = useState(false);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (hf && hf.ext.toLowerCase() === 'docx') {
      setDocA(sessionFileToSelected(hf));
    }
  }, [consumeHandoffFile]);

  const handleDiff = async () => {
    if (!docA || !docB) {
      toast.warning('Cần đủ 2 phiên bản', 'Vui lòng chọn cả Bản gốc (v1) và Bản chỉnh sửa (v2).');
      return;
    }
    setRunning(true);
    try {
      const res = await apiPost<{
        filename: string;
        download_url: string;
        output_path?: string;
        insertions?: number;
        deletions?: number;
        insertions_count?: number;
        deletions_count?: number;
        side_by_side?: SideBySideBlock[];
        stats?: { insertions?: number; deletions?: number };
      }>('/api/docx/diff', {
        doc_a: docA.filePath,
        doc_b: docB.filePath,
        author,
        output_name: outputName.trim() || undefined,
      });
      const sf = addSessionFile({
        filePath: res.output_path || res.filename,
        filename: res.filename,
        previewUrl: buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: 'Redline Diff',
      });
      setOutputSession(sf);
      setDiffSummary({
        insertions: res.insertions ?? res.insertions_count ?? res.stats?.insertions,
        deletions: res.deletions ?? res.deletions_count ?? res.stats?.deletions,
      });
      setDiffBlocks(Array.isArray(res.side_by_side) ? res.side_by_side : []);
      toast.success('Đã tạo văn bản so sánh Track Changes', res.filename);
    } catch (err) {
      toast.error('Lỗi so sánh Word', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  return (
    <SplitWorkspace
      title="So sánh & Track Changes Hai Bản Word"
      subtitle="Đối chiếu từng câu, đoạn văn và bảng biểu giữa bản gốc và bản sửa đổi, xuất file Redline mở trực tiếp trên MS Word."
      badgeText="Redline Diff"
      accent="word"
      previewTarget={
        outputSession
          ? {
              filePath: outputSession.filePath,
              filename: outputSession.filename,
              ext: 'docx',
              previewUrl: outputSession.previewUrl,
              downloadUrl: outputSession.downloadUrl,
            }
          : docB || docA
      }
      leftPanel={
        <div className="space-y-4">
          <FileDropZone
            label="1. Phiên bản gốc (v1)"
            accept=".docx"
            selectedFile={docA}
            onFileSelected={(f) => setDocA(f)}
            onClear={() => setDocA(null)}
            sourceLabel="Word v1"
          />
          <FileDropZone
            label="2. Phiên bản chỉnh sửa (v2)"
            accept=".docx"
            selectedFile={docB}
            onFileSelected={(f) => setDocB(f)}
            onClear={() => setDocB(null)}
            sourceLabel="Word v2"
          />

          <CollapsibleSection title="Tùy chọn nâng cao (Tác giả Track Changes)">
            <div className="space-y-2 text-xs">
              <input
                type="text"
                value={author}
                onChange={(e) => setAuthor(e.target.value)}
                placeholder="Tên người rà soát hiển thị trong Word"
                className="w-full rounded border border-slate-200 px-2.5 py-1.5 dark:border-slate-700 dark:bg-slate-800"
              />
              <input
                type="text"
                value={outputName}
                onChange={(e) => setOutputName(e.target.value)}
                placeholder="Tên file kết quả tùy chọn (_redline.docx)"
                className="w-full rounded border border-slate-200 px-2.5 py-1.5 dark:border-slate-700 dark:bg-slate-800"
              />
            </div>
          </CollapsibleSection>

          <Button
            accent="word"
            loading={running}
            disabled={!docA || !docB}
            onClick={handleDiff}
            icon={<FileDiff className="h-4 w-4" />}
            className="w-full"
          >
            Tạo File So Sánh Redline (.docx)
          </Button>
        </div>
      }
      resultPanel={
        outputSession ? (
          <div className="space-y-4">
            <ResultPreviewCard
              title="Hoàn tất so sánh Track Changes"
              outputFile={outputSession}
              summaryItems={[
                { label: 'Chèn mới (w:ins)', value: diffSummary?.insertions ?? 'Có' },
                { label: 'Xóa bỏ (w:del)', value: diffSummary?.deletions ?? 'Có' },
                { label: 'Người duyệt', value: author },
              ]}
            />
            {diffBlocks.length > 0 ? (
              <div className="rounded-xl border border-slate-200 bg-white p-4 shadow-subtle dark:border-slate-800 dark:bg-slate-900">
                <div className="mb-3 flex flex-wrap items-center justify-between gap-2">
                  <div>
                    <h4 className="text-xs font-semibold text-slate-900 dark:text-slate-100">
                      So Sánh Song Song (Side-by-Side Diff Viewer)
                    </h4>
                    <p className="text-[11px] text-slate-500">
                      Hiển thị trực quan phần xóa (đỏ) ở bản gốc v1 và phần thêm (xanh) ở bản sửa đổi v2
                    </p>
                  </div>
                  <label className="inline-flex cursor-pointer items-center gap-1.5 text-[11px] text-slate-600 dark:text-slate-300">
                    <input
                      type="checkbox"
                      checked={showChangedOnly}
                      onChange={(e) => setShowChangedOnly(e.target.checked)}
                      className="rounded border-slate-300 text-indigo-600"
                    />
                    <span>Chỉ hiện đoạn thay đổi</span>
                  </label>
                </div>
                <div className="max-h-80 overflow-y-auto rounded-lg border border-slate-200 text-xs dark:border-slate-800">
                  <div className="grid grid-cols-2 border-b border-slate-200 bg-slate-50 px-3 py-1.5 text-[11px] font-semibold text-slate-600 dark:border-slate-800 dark:bg-slate-800/60 dark:text-slate-300">
                    <span>Bản gốc (v1)</span>
                    <span>Bản sửa đổi (v2)</span>
                  </div>
                  {(showChangedOnly ? diffBlocks.filter((b) => b.kind !== 'equal') : diffBlocks).map((blk) => (
                    <div
                      key={blk.index}
                      className="grid grid-cols-2 divide-x divide-slate-200 border-b border-slate-100 last:border-b-0 dark:divide-slate-800 dark:border-slate-800"
                    >
                      <div
                        className={`p-2.5 leading-relaxed ${
                          blk.kind === 'delete'
                            ? 'bg-rose-50/70 text-rose-900 line-through dark:bg-rose-950/30 dark:text-rose-200'
                            : blk.kind === 'replace'
                              ? 'bg-amber-50/40 dark:bg-amber-950/20'
                              : 'text-slate-600 dark:text-slate-300'
                        }`}
                      >
                        {blk.kind === 'replace' && blk.chunks
                          ? blk.chunks
                              .filter((c) => c.op !== 'insert')
                              .map((c, idx) =>
                                c.op === 'delete' ? (
                                  <span key={idx} className="rounded bg-rose-200/80 px-0.5 line-through dark:bg-rose-900/70">
                                    {c.text}
                                  </span>
                                ) : (
                                  <span key={idx}>{c.text}</span>
                                ),
                              )
                          : blk.left || <span className="italic text-slate-400">—</span>}
                      </div>
                      <div
                        className={`p-2.5 leading-relaxed ${
                          blk.kind === 'insert'
                            ? 'bg-emerald-50/70 text-emerald-900 dark:bg-emerald-950/30 dark:text-emerald-200'
                            : blk.kind === 'replace'
                              ? 'bg-emerald-50/30 dark:bg-emerald-950/15'
                              : 'text-slate-600 dark:text-slate-300'
                        }`}
                      >
                        {blk.kind === 'replace' && blk.chunks
                          ? blk.chunks
                              .filter((c) => c.op !== 'delete')
                              .map((c, idx) =>
                                c.op === 'insert' ? (
                                  <span key={idx} className="rounded bg-emerald-200/80 px-0.5 font-medium dark:bg-emerald-900/70">
                                    {c.text}
                                  </span>
                                ) : (
                                  <span key={idx}>{c.text}</span>
                                ),
                              )
                          : blk.right || <span className="italic text-slate-400">—</span>}
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            ) : null}
          </div>
        ) : undefined
      }
    />
  );
}
