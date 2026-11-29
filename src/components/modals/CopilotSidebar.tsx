import { useCallback, useEffect, useState } from 'react';
import {
  ArrowRight,
  ChevronDown,
  ChevronUp,
  Database,
  FilePlus2,
  Lock,
  Search,
  Send,
  ShieldCheck,
  Sparkles,
  Trash2,
} from 'lucide-react';
import {
  Badge,
  Button,
  Drawer,
  FileDropZone,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import {
  apiPost,
  buildDownloadUrl,
  buildPreviewUrl,
  clearRagDocuments,
  deleteRagDocument,
  getCopilotStatus,
  indexFileForRag,
  listRagDocuments,
  searchRagChunks,
  streamCopilotChat,
} from '../../services/api';
import type { CopilotActionCard, CopilotStatusResponse, RagDocumentItem } from '../../types/api';
import type { ToolId } from '../../types/workspace';

interface ChatMessage {
  id: string;
  role: 'user' | 'assistant';
  content: string;
  provider?: string;
  citations?: Array<{ doc_id?: string; filename?: string; section_title?: string }>;
  actions?: CopilotActionCard[];
}

const VALID_TOOL_IDS: ReadonlySet<string> = new Set<ToolId>([
  'home',
  'template-library',
  'word-polish',
  'word-merge-split',
  'word-mail-merge',
  'word-quick-patch',
  'word-diff',
  'word-math',
  'pdf-pro',
  'excel-power',
  'excel-reporting',
  'excel-tracker',
  'excel-formulas',
  'excel-template',
  'convert-universal',
  'workflow-pipeline',
  'ocr-vietnamese',
  'scan-enhance',
  'qa-security',
  'presentation-studio',
  'diagram-studio',
]);

const ACTION_TOOL_MAP: Record<string, ToolId> = {
  word_polish: 'word-polish',
  docx_polish: 'word-polish',
  word_merge_split: 'word-merge-split',
  mail_merge: 'word-mail-merge',
  math: 'word-math',
  pdf_pro: 'pdf-pro',
  excel_power: 'excel-power',
  excel_tracker: 'excel-tracker',
  excel_formulas: 'excel-formulas',
  excel_template: 'excel-template',
  excel_reporting: 'excel-reporting',
  convert: 'convert-universal',
  email: 'convert-universal',
  pipeline: 'workflow-pipeline',
  open_viewer: 'convert-universal',
  ocr: 'ocr-vietnamese',
  scan_enhance: 'scan-enhance',
  image_enhance: 'scan-enhance',
  qa_audit: 'qa-security',
  pptx: 'presentation-studio',
  diagram: 'diagram-studio',
};

const SUBTAB_TOOL_MAP: Record<string, ToolId> = {
  mailmerge: 'word-mail-merge',
  wordstudio: 'word-polish',
  wordmergesplit: 'word-merge-split',
  pdftools: 'pdf-pro',
  powertools: 'excel-power',
  tracker: 'excel-tracker',
  validator: 'excel-formulas',
  qa: 'qa-security',
  ocr: 'ocr-vietnamese',
  scanenhance: 'scan-enhance',
  convert: 'convert-universal',
  pptx: 'presentation-studio',
};

function resolveActionNavigation(
  card: CopilotActionCard
): { kind: 'modal'; modal: 'print' } | { kind: 'tool'; toolId: ToolId } {
  const payload = (card.payload ?? {}) as Record<string, unknown>;
  const target = typeof payload.target === 'string' ? payload.target : '';
  const modal = typeof payload.modal === 'string' ? payload.modal : '';
  if (card.command_type === 'open_modal' && (modal === 'print' || target === 'modal-print')) {
    return { kind: 'modal', modal: 'print' };
  }

  const rawToolId = typeof payload.tool_id === 'string' ? payload.tool_id : '';
  if (rawToolId && VALID_TOOL_IDS.has(rawToolId)) {
    return { kind: 'tool', toolId: rawToolId as ToolId };
  }

  const rawSubtab = typeof payload.subtab === 'string' ? payload.subtab.toLowerCase() : '';
  if (rawSubtab && rawSubtab in SUBTAB_TOOL_MAP) {
    return { kind: 'tool', toolId: SUBTAB_TOOL_MAP[rawSubtab] };
  }

  if (card.command_type in ACTION_TOOL_MAP) {
    return { kind: 'tool', toolId: ACTION_TOOL_MAP[card.command_type] };
  }

  return { kind: 'tool', toolId: 'home' };
}

export function CopilotSidebar() {
  const { copilotOpen, setCopilotOpen, navigateToTool, openPrintModal } = useWorkspace();
  const { sessionFiles, addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [status, setStatus] = useState<CopilotStatusResponse | null>(null);
  const [provider, setProvider] = useState<'local' | 'hybrid'>('local');
  const [ragFile, setRagFile] = useState<SelectedFileInfo | null>(null);
  const [indexing, setIndexing] = useState(false);
  const [ragDocs, setRagDocs] = useState<RagDocumentItem[]>([]);
  const [showVaultDocs, setShowVaultDocs] = useState(false);

  const [messages, setMessages] = useState<ChatMessage[]>([
    {
      id: 'welcome',
      role: 'assistant',
      content:
        'Xin chào! Tôi là Trợ lý AI Cục bộ (100% Offline RAG FTS5 / Ollama). Hãy nạp một tệp Word, Excel hoặc PDF để tra cứu nội dung và nhận gợi ý thao tác ngay trên máy cá nhân của bạn.',
    },
  ]);
  const [prompt, setPrompt] = useState('');
  const [sending, setSending] = useState(false);

  const loadStatus = useCallback(async () => {
    try {
      const [res, docs] = await Promise.all([
        getCopilotStatus(),
        listRagDocuments().catch(() => [] as RagDocumentItem[]),
      ]);
      setStatus(res);
      setRagDocs(docs.length ? docs : res.rag?.recent_documents || []);
      if (res.copilot?.local_only_enforced !== false) {
        setProvider('local');
      }
    } catch {
      // ignore initial status fetch failures
    }
  }, []);

  useEffect(() => {
    if (copilotOpen) {
      loadStatus();
    }
  }, [copilotOpen, loadStatus]);

  const handleIndexFile = async (f: SelectedFileInfo) => {
    setRagFile(f);
    setIndexing(true);
    try {
      await indexFileForRag(f.filePath);
      toast.success('Đã lập chỉ mục tìm kiếm RAG', f.filename);
      await loadStatus();
    } catch (err) {
      toast.error('Lỗi lập chỉ mục RAG', err instanceof Error ? err.message : String(err));
    } finally {
      setIndexing(false);
    }
  };

  const handleDeleteRagDoc = async (doc: RagDocumentItem) => {
    try {
      await deleteRagDocument(doc.doc_id);
      toast.info('Đã xóa tài liệu khỏi kho RAG', doc.filename);
      await loadStatus();
    } catch (err) {
      toast.error('Không xóa được tài liệu RAG', err instanceof Error ? err.message : String(err));
    }
  };

  const handleClearVault = async () => {
    try {
      await clearRagDocuments();
      toast.info('Đã dọn sạch toàn bộ chỉ mục RAG');
      await loadStatus();
    } catch (err) {
      toast.error('Lỗi dọn sạch kho RAG', err instanceof Error ? err.message : String(err));
    }
  };

  const handleQuickFtsSearch = async () => {
    const q = prompt.trim();
    if (!q) return;
    setSending(true);
    setMessages((prev) => [...prev, { id: `u-${Date.now()}`, role: 'user', content: `[FTS5] ${q}` }]);
    setPrompt('');
    try {
      const chunks = await searchRagChunks(q, 5);
      const summary = chunks.length
        ? chunks
            .map(
              (c, idx) =>
                `${idx + 1}. ${c.filename}${c.section_title ? ` (${c.section_title})` : ''}:\n${c.snippet || c.content.slice(0, 240)}`
            )
            .join('\n\n')
        : 'Không tìm thấy đoạn văn bản nào khớp với từ khóa trong kho RAG FTS5.';
      setMessages((prev) => [
        ...prev,
        {
          id: `s-${Date.now()}`,
          role: 'assistant',
          content: summary,
          provider: 'FTS5 BM25 Search',
          citations: chunks.map((c) => ({
            doc_id: c.doc_id,
            filename: c.filename,
            section_title: c.section_title,
          })),
        },
      ]);
    } catch (err) {
      toast.error('Lỗi tìm kiếm FTS5', err instanceof Error ? err.message : String(err));
    } finally {
      setSending(false);
    }
  };

  const handleSend = async (customText?: string) => {
    const text = (customText ?? prompt).trim();
    if (!text) return;

    const nowTs = Date.now();
    const userMsg: ChatMessage = { id: `u-${nowTs}`, role: 'user', content: text };
    const assistantMsgId = `a-${nowTs + 1}`;
    setMessages((prev) => [
      ...prev,
      userMsg,
      { id: assistantMsgId, role: 'assistant', content: '' },
    ]);
    if (!customText) setPrompt('');
    setSending(true);

    try {
      await streamCopilotChat(
        {
          prompt: text,
          provider: localOnlyEnforced ? 'local' : provider,
          active_file: ragFile?.filePath || sessionFiles[0]?.filePath,
          top_k: 5,
        },
        {
          onMeta: (meta) => {
            setMessages((prev) =>
              prev.map((m) =>
                m.id === assistantMsgId
                  ? {
                      ...m,
                      provider: meta.provider ? `${meta.provider} (${meta.model || ''})` : m.provider,
                      citations: meta.citations,
                      actions: meta.action_cards,
                    }
                  : m
              )
            );
          },
          onDelta: (delta) => {
            setMessages((prev) =>
              prev.map((m) =>
                m.id === assistantMsgId ? { ...m, content: (m.content || '') + delta } : m
              )
            );
          },
          onDone: (done) => {
            setMessages((prev) =>
              prev.map((m) =>
                m.id === assistantMsgId
                  ? {
                      ...m,
                      provider: done.provider ? `${done.provider} (${done.model || ''})` : m.provider,
                    }
                  : m
              )
            );
          },
        }
      );
    } catch (err) {
      toast.error('Lỗi phản hồi Copilot', err instanceof Error ? err.message : String(err));
    } finally {
      setSending(false);
    }
  };

  const localOnlyEnforced = status?.copilot?.local_only_enforced !== false;

  const handleActionClick = async (card: CopilotActionCard) => {
    const payload = (card.payload ?? {}) as Record<string, unknown>;
    if (card.command_type === 'execute_tool' && typeof payload.endpoint === 'string') {
      const candidate = ragFile || sessionFiles[0] || null;
      if (!candidate) {
        toast.warning('Cần có tệp đang mở', 'Hãy nạp hoặc mở một tệp trước khi chạy Action Card trực tiếp.');
        return;
      }
      setSending(true);
      try {
        const res = await apiPost<Record<string, unknown>>(payload.endpoint, {
          file_path: candidate.filePath,
        });
        const outFile = (res.filename as string | undefined) || candidate.filename;
        const outPath = (res.output_path as string | undefined) || candidate.filePath;
        addSessionFile({
          filePath: outPath,
          filename: outFile,
          previewUrl: buildPreviewUrl(outFile),
          downloadUrl: (res.download_url as string | undefined) || buildDownloadUrl(outFile),
          sourceLabel: card.title,
        });
        toast.success(`Đã thực thi: ${card.title}`, outFile);
      } catch (err) {
        toast.error('Lỗi thực thi Action Card', err instanceof Error ? err.message : String(err));
      } finally {
        setSending(false);
      }
      return;
    }

    const target = resolveActionNavigation(card);
    setCopilotOpen(false);
    if (target.kind === 'modal' && target.modal === 'print') {
      const candidate = ragFile || sessionFiles[0] || null;
      openPrintModal(
        candidate ? { filePath: candidate.filePath, filename: candidate.filename } : null
      );
      toast.info(`Đã mở Trạm In: ${card.title}`);
      return;
    }
    if (target.kind === 'tool') {
      navigateToTool(target.toolId);
      toast.info(`Đã chuyển tới: ${card.title}`);
    }
  };

  return (
    <Drawer
      open={copilotOpen}
      onClose={() => setCopilotOpen(false)}
      title="Trợ lý AI & FTS5 RAG Cục Bộ"
      subtitle="Phân tích hồ sơ ngay trên máy cá nhân (Zero External Leakage)"
    >
      <div className="flex h-full flex-col gap-3">
        <div className="flex flex-wrap items-center justify-between gap-2 rounded-xl border border-emerald-200 bg-emerald-50/70 px-3 py-2 text-xs dark:border-emerald-900/50 dark:bg-emerald-950/30">
          <div className="flex items-center gap-1.5 font-semibold text-emerald-800 dark:text-emerald-200">
            <Lock className="h-3.5 w-3.5" />
            <span>{localOnlyEnforced ? 'Đã khóa Chế độ 100% Local' : 'Local RAG Sẵn sàng'}</span>
          </div>
          <div className="flex items-center gap-2 text-[11px] text-emerald-700 dark:text-emerald-400">
            <Database className="h-3.5 w-3.5" />
            <span>
              {status?.rag?.total_documents ?? 0} tài liệu · {status?.rag?.total_chunks ?? 0} đoạn
            </span>
            <button
              type="button"
              onClick={() => setShowVaultDocs((v) => !v)}
              className="inline-flex items-center gap-0.5 rounded border border-emerald-300 bg-white/80 px-1.5 py-0.5 text-[10px] font-medium text-emerald-800 hover:bg-white dark:border-emerald-800 dark:bg-slate-900 dark:text-emerald-200"
              title="Quản lý tài liệu trong kho FTS5 RAG"
            >
              <span>Kho RAG</span>
              {showVaultDocs ? <ChevronUp className="h-3 w-3" /> : <ChevronDown className="h-3 w-3" />}
            </button>
          </div>
        </div>

        {showVaultDocs ? (
          <div className="rounded-xl border border-slate-200 bg-slate-50/80 p-2.5 text-xs dark:border-slate-800 dark:bg-slate-900/60">
            <div className="mb-2 flex items-center justify-between">
              <span className="font-semibold text-slate-700 dark:text-slate-200">
                Tài liệu đã lập chỉ mục ({ragDocs.length})
              </span>
              {ragDocs.length > 0 ? (
                <button
                  type="button"
                  onClick={handleClearVault}
                  className="text-[11px] font-medium text-red-600 hover:underline dark:text-red-400"
                >
                  Xóa hết
                </button>
              ) : null}
            </div>
            {ragDocs.length === 0 ? (
              <p className="text-[11px] text-slate-500">Chưa có tài liệu nào trong kho FTS5.</p>
            ) : (
              <div className="max-h-36 space-y-1 overflow-y-auto">
                {ragDocs.map((doc) => (
                  <div
                    key={doc.doc_id}
                    className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] dark:border-slate-800 dark:bg-slate-950"
                  >
                    <div className="min-w-0">
                      <div className="truncate font-medium text-slate-800 dark:text-slate-100">{doc.filename}</div>
                      <div className="text-[10px] text-slate-400">{doc.chunk_count ?? 0} đoạn FTS5</div>
                    </div>
                    <button
                      type="button"
                      onClick={() => handleDeleteRagDoc(doc)}
                      aria-label={`Xóa ${doc.filename}`}
                      className="rounded p-1 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                    >
                      <Trash2 className="h-3.5 w-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            )}
          </div>
        ) : null}

        {!localOnlyEnforced ? (
          <div className="flex items-center justify-between text-xs text-slate-600 dark:text-slate-400">
            <span>Nguồn mô hình AI:</span>
            <div className="flex gap-1.5">
              <button
                type="button"
                onClick={() => setProvider('local')}
                className={`rounded-md px-2 py-1 text-[11px] font-medium ${
                  provider === 'local' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800'
                }`}
              >
                Local RAG
              </button>
              <button
                type="button"
                onClick={() => setProvider('hybrid')}
                className={`rounded-md px-2 py-1 text-[11px] font-medium ${
                  provider === 'hybrid' ? 'bg-indigo-600 text-white' : 'bg-slate-100 dark:bg-slate-800'
                }`}
              >
                Hybrid
              </button>
            </div>
          </div>
        ) : (
          <div className="flex items-center gap-1.5 text-[11px] text-slate-500 dark:text-slate-400">
            <ShieldCheck className="h-3.5 w-3.5 text-emerald-600" />
            <span>AI Đám mây đã tắt mặc định để bảo vệ dữ liệu văn phòng.</span>
          </div>
        )}

        <FileDropZone
          label="Nạp tài liệu vào Kho tri thức RAG cục bộ"
          accept=".pdf,.docx,.xlsx,.md,.txt"
          selectedFile={ragFile}
          onFileSelected={handleIndexFile}
          onClear={() => setRagFile(null)}
          sourceLabel="RAG Index"
          hint={indexing ? 'Đang lập chỉ mục FTS5...' : 'Hoặc chọn nhanh file từ Kho phiên làm việc'}
        />

        {sessionFiles.length > 0 && !ragFile ? (
          <div className="flex flex-wrap items-center gap-1.5">
            <span className="text-[11px] text-slate-500">Nạp nhanh:</span>
            {sessionFiles.slice(0, 3).map((sf) => (
              <button
                key={sf.id}
                type="button"
                onClick={() => handleIndexFile(sessionFileToSelected(sf))}
                className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[11px] text-slate-700 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
              >
                <FilePlus2 className="h-3 w-3 text-indigo-500" />
                <span className="max-w-[130px] truncate">{sf.filename}</span>
              </button>
            ))}
          </div>
        ) : null}

        <div className="flex-1 space-y-2.5 overflow-y-auto rounded-xl border border-slate-200 bg-slate-50/70 p-3 dark:border-slate-800 dark:bg-slate-950/60">
          {messages.map((m) => (
            <div
              key={m.id}
              className={`rounded-xl px-3 py-2 text-xs leading-relaxed ${
                m.role === 'user'
                  ? 'ml-6 bg-indigo-600 text-white'
                  : 'mr-4 border border-slate-200 bg-white text-slate-800 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-200'
              }`}
            >
              <div className="whitespace-pre-wrap">{m.content}</div>
              {m.provider ? (
                <div className="mt-1.5 text-[10px] text-slate-400">Engine: {m.provider}</div>
              ) : null}
              {m.citations && m.citations.length > 0 ? (
                <div className="mt-1.5 flex flex-wrap gap-1">
                  {m.citations.slice(0, 3).map((c, ci) => (
                    <Badge key={ci} tone="slate">
                      {c.filename} {c.section_title ? `• ${c.section_title}` : ''}
                    </Badge>
                  ))}
                </div>
              ) : null}
              {m.actions && m.actions.length > 0 ? (
                <div className="mt-2 space-y-1">
                  {m.actions.map((card) => (
                    <button
                      key={card.action_id}
                      type="button"
                      onClick={() => handleActionClick(card)}
                      className="flex w-full items-center justify-between rounded-lg border border-indigo-200 bg-indigo-50/70 px-2.5 py-1.5 text-left text-[11px] font-medium text-indigo-800 hover:bg-indigo-100 dark:border-indigo-900/60 dark:bg-indigo-950/40 dark:text-indigo-200"
                    >
                      <span>{card.title}</span>
                      <ArrowRight className="h-3 w-3 shrink-0" />
                    </button>
                  ))}
                </div>
              ) : null}
            </div>
          ))}
        </div>

        <div className="space-y-2">
          <div className="flex flex-wrap gap-1">
            {[
              'Tóm tắt nội dung chính',
              'Liệt kê số liệu & điều khoản quan trọng',
              'Đề xuất bước xử lý tiếp theo',
            ].map((q) => (
              <button
                key={q}
                type="button"
                onClick={() => handleSend(q)}
                className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2 py-1 text-[10px] text-slate-600 hover:bg-slate-50 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-300"
              >
                <Sparkles className="h-2.5 w-2.5 text-indigo-500" />
                <span>{q}</span>
              </button>
            ))}
          </div>

          <div className="flex gap-2">
            <input
              type="text"
              value={prompt}
              onChange={(e) => setPrompt(e.target.value)}
              onKeyDown={(e) => {
                if (e.key === 'Enter' && !e.shiftKey) {
                  e.preventDefault();
                  handleSend();
                }
              }}
              placeholder="Đặt câu hỏi về tài liệu đã nạp..."
              className="flex-1 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-900 dark:border-slate-700 dark:bg-slate-950 dark:text-slate-100"
            />
            <Button
              variant="outline"
              disabled={!prompt.trim() || sending}
              icon={<Search className="h-3.5 w-3.5" />}
              onClick={handleQuickFtsSearch}
              title="Tìm trực tiếp trong kho FTS5 (BM25)"
            >
              FTS5
            </Button>
            <Button
              variant="primary"
              loading={sending}
              disabled={!prompt.trim()}
              icon={<Send className="h-3.5 w-3.5" />}
              onClick={() => handleSend()}
              className="bg-indigo-600 hover:bg-indigo-700"
            >
              Gửi
            </Button>
          </div>
        </div>
      </div>
    </Drawer>
  );
}
