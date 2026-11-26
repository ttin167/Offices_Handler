import React, { useEffect, useState } from 'react';
import {
  ArrowRight,
  BookOpen,
  Clock,
  Download,
  FileCheck2,
  FileSpreadsheet,
  FileText,
  FolderKanban,
  GitBranch,
  Mail,
  Play,
  Presentation,
  RefreshCw,
  ScanText,
  ShieldAlert,
  ShieldCheck,
  Sparkles,
  Stamp,
} from 'lucide-react';
import { FileDropZone, type SelectedFileInfo } from '../../components/ui/FileDropZone';
import { Badge } from '../../components/ui/Badge';
import { ACCENT_CLASSES, suggestToolsForExtension } from '../../config/navigation';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import {
  apiGet,
  apiPost,
  buildDownloadUrl,
  buildPreviewUrl,
  getHistory,
} from '../../services/api';
import type { HistoryItem } from '../../types/api';
import type { ToolId } from '../../types/workspace';

interface QuickCardDef {
  toolId: ToolId;
  title: string;
  desc: string;
  tag: string;
  accent: 'word' | 'pdf' | 'excel' | 'studio' | 'slide';
  icon: React.ReactNode;
}

interface SavedTemplateSummary {
  id: string;
  name: string;
  category: string;
  doc_type: string;
  filename: string;
  recommended_tool?: ToolId;
}

const ROLE_SHORTCUTS: Array<{
  toolId: ToolId;
  role: string;
  title: string;
  desc: string;
  accent: 'word' | 'excel' | 'pdf' | 'studio';
  icon: React.ReactNode;
}> = [
  {
    toolId: 'word-polish',
    role: 'Văn thư – Hành chính',
    title: 'Chuẩn hóa NĐ 30/2020 & Chốt sạch',
    desc: 'Căn lề, ẩn số trang 1, chèn khối Nơi nhận/Ký tên & xóa sạch Track Changes.',
    accent: 'word',
    icon: <Sparkles className="h-4 w-4 text-blue-600 dark:text-blue-400" />,
  },
  {
    toolId: 'excel-power',
    role: 'Kế toán – Nhân sự',
    title: 'Excel Power Suite (12 Công cụ)',
    desc: 'Tự đọc tên cột thật: Unmerge ERP, Đối soát Key, Đọc tiền VNĐ, XLOOKUP & Chốt sổ.',
    accent: 'excel',
    icon: <FileSpreadsheet className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />,
  },
  {
    toolId: 'pdf-pro',
    role: 'Hồ sơ – Đấu thầu',
    title: 'PDF Pro Studio (20 Nghiệp vụ)',
    desc: 'Tách theo MB/Bookmark, chấm tọa độ mộc động trực quan, PAdES & PDF/A-2b.',
    accent: 'pdf',
    icon: <Stamp className="h-4 w-4 text-red-600 dark:text-red-400" />,
  },
  {
    toolId: 'qa-security',
    role: 'Kiểm soát Đối ngoại',
    title: '1-Click Clean Before Send',
    desc: 'Gỡ bình luận, metadata tác giả, VBA/OLE nguy hại & che PII trước khi gửi đối tác.',
    accent: 'studio',
    icon: <ShieldAlert className="h-4 w-4 text-indigo-600 dark:text-indigo-400" />,
  },
];

const FEATURED_CARDS: QuickCardDef[] = [
  {
    toolId: 'template-library',
    title: 'Thư viện Mẫu cá nhân',
    desc: 'Lưu trữ cục bộ mẫu hợp đồng, công văn NĐ30, bảng tính & slide để tái sử dụng 1-click.',
    tag: 'Mẫu Local',
    accent: 'studio',
    icon: <FolderKanban className="h-5 w-5 text-indigo-600 dark:text-indigo-400" />,
  },
  {
    toolId: 'word-mail-merge',
    title: 'Trộn thư & Đọc tiền VN_WORDS',
    desc: 'Xuất hàng loạt hợp đồng/quyết định từ Excel kèm bộ lọc {{SoTien:vn_words}}.',
    tag: 'Word Studio',
    accent: 'word',
    icon: <Mail className="h-5 w-5 text-blue-600 dark:text-blue-400" />,
  },
  {
    toolId: 'word-diff',
    title: 'So sánh Hợp đồng Redline Diff',
    desc: 'Đối chiếu 2 bản Word và đánh dấu từng đoạn thêm/xóa chuẩn Track Changes.',
    tag: 'Word Studio',
    accent: 'word',
    icon: <FileText className="h-5 w-5 text-blue-600 dark:text-blue-400" />,
  },
  {
    toolId: 'excel-tracker',
    title: 'Sổ Theo dõi Công việc (CRUD)',
    desc: 'Thêm, sửa, xóa đầu việc trực tiếp và đồng bộ tiến độ ngày ra workbook chuẩn.',
    tag: 'Excel Suite',
    accent: 'excel',
    icon: <FileCheck2 className="h-5 w-5 text-emerald-600 dark:text-emerald-400" />,
  },
  {
    toolId: 'excel-formulas',
    title: 'Cẩm nang 57 Công thức Excel',
    desc: 'Tra cứu hàm theo ngữ cảnh thực chiến, copy nhanh công thức & tải file Demo.',
    tag: 'Excel Suite',
    accent: 'excel',
    icon: <BookOpen className="h-5 w-5 text-emerald-600 dark:text-emerald-400" />,
  },
  {
    toolId: 'convert-universal',
    title: 'Chuyển đổi Đa định dạng (Lossless)',
    desc: 'Chuyển đổi 2 chiều PDF ↔ Word ↔ MD ↔ PPTX ↔ HTML ↔ Excel/CSV/JSON.',
    tag: 'Chuyển đổi',
    accent: 'studio',
    icon: <RefreshCw className="h-5 w-5 text-indigo-600 dark:text-indigo-400" />,
  },
  {
    toolId: 'ocr-vietnamese',
    title: 'OCR Tiếng Việt & PDF 2 Lớp',
    desc: 'Xuất Searchable PDF bôi đen/tìm kiếm Ctrl+F được, lọc mộc đỏ HSV & nắn nghiêng.',
    tag: 'OCR 2 Lớp',
    accent: 'studio',
    icon: <ScanText className="h-5 w-5 text-indigo-600 dark:text-indigo-400" />,
  },
  {
    toolId: 'presentation-studio',
    title: 'PowerPoint 16:9 & Hậu kỳ',
    desc: 'Tổng hợp slide 16:9, điền mẫu {{KEY}}, nén ảnh nhúng, gộp/tách & xuất Notes.',
    tag: 'Slide 16:9',
    accent: 'slide',
    icon: <Presentation className="h-5 w-5 text-orange-600 dark:text-orange-400" />,
  },
  {
    toolId: 'diagram-studio',
    title: 'Xưởng Sơ đồ Kỹ thuật 300 DPI',
    desc: 'Vẽ Mermaid, PlantUML, Draw.io XML, Canvas tương tác & quét mã nguồn tự động.',
    tag: 'Diagram',
    accent: 'studio',
    icon: <GitBranch className="h-5 w-5 text-indigo-600 dark:text-indigo-400" />,
  },
];

export function HomeLauncherPage() {
  const { navigateToTool, setHistoryOpen } = useWorkspace();
  const { sessionFiles, addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [droppedFile, setDroppedFile] = useState<SelectedFileInfo | null>(null);
  const [recentTemplates, setRecentTemplates] = useState<SavedTemplateSummary[]>([]);
  const [recentHistory, setRecentHistory] = useState<HistoryItem[]>([]);

  useEffect(() => {
    let active = true;
    apiGet<{ templates?: SavedTemplateSummary[] }>('/api/templates')
      .then((res) => {
        if (active) setRecentTemplates((res.templates || []).slice(0, 4));
      })
      .catch(() => {
        // non-blocking
      });

    getHistory()
      .then((items) => {
        if (active) setRecentHistory(items.slice(0, 4));
      })
      .catch(() => {
        // non-blocking
      });

    return () => {
      active = false;
    };
  }, []);

  const recommended = droppedFile ? suggestToolsForExtension(droppedFile.ext) : [];

  const openWithDroppedFile = (toolId: ToolId) => {
    if (!droppedFile) {
      navigateToTool(toolId);
      return;
    }
    const matching = sessionFiles.find((sf) => sf.filePath === droppedFile.filePath) || {
      id: `sf_launch_${Date.now()}`,
      filename: droppedFile.filename,
      filePath: droppedFile.filePath,
      ext: droppedFile.ext,
      size: droppedFile.size,
      previewUrl: droppedFile.previewUrl,
      downloadUrl: droppedFile.downloadUrl,
      sourceLabel: 'Launcher',
      addedAt: Date.now(),
    };
    navigateToTool(toolId, matching);
  };

  const handleQuickUseTemplate = async (tpl: SavedTemplateSummary) => {
    try {
      const res = await apiPost<{
        filename: string;
        file_path: string;
        preview_url?: string;
        download_url?: string;
        recommended_tool?: ToolId;
      }>(`/api/templates/${encodeURIComponent(tpl.id)}/use`, {});

      const sf = addSessionFile({
        filePath: res.file_path,
        filename: res.filename,
        previewUrl: res.preview_url || buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: `Mẫu: ${tpl.name}`,
      });
      toast.success(`Đã mở bản sao mẫu "${tpl.name}"`);
      navigateToTool(res.recommended_tool || tpl.recommended_tool || 'word-quick-patch', sf);
    } catch (err) {
      toast.error('Không thể mở mẫu', err instanceof Error ? err.message : String(err));
    }
  };

  return (
    <div className="mx-auto max-w-6xl space-y-6">
      {/* Section 1: Smart File Drop Hero */}
      <div className="rounded-2xl border border-slate-200/90 bg-white p-5 sm:p-6 shadow-panel dark:border-slate-800 dark:bg-slate-900">
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-12 lg:items-center">
          <div className="space-y-3 lg:col-span-6">
            <div className="inline-flex items-center gap-1.5 rounded-full border border-emerald-200 bg-emerald-50 px-2.5 py-1 text-[11px] font-semibold text-emerald-700 dark:border-emerald-900 dark:bg-emerald-950/50 dark:text-emerald-300">
              <ShieldCheck className="h-3.5 w-3.5" />
              <span>100% Thuần Local (127.0.0.1) — Không gửi dữ liệu ra đám mây</span>
            </div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900 dark:text-white">
              Bàn Làm Việc Tin Học Văn Phòng Thông Minh
            </h1>
            <p className="text-[13.5px] leading-relaxed text-slate-600 dark:text-slate-300">
              Thả bất kỳ tệp <span className="font-semibold text-blue-600">Word</span>,{' '}
              <span className="font-semibold text-emerald-600">Excel</span>,{' '}
              <span className="font-semibold text-red-600">PDF</span>,{' '}
              <span className="font-semibold text-orange-600">PowerPoint</span> hoặc{' '}
              <span className="font-semibold text-indigo-600">Ảnh scan</span> vào ô bên cạnh để nhận gợi ý luồng xử lý tức thì, hoặc chọn theo vai trò bên dưới.
            </p>
          </div>

          <div className="lg:col-span-6">
            <FileDropZone
              label="Khởi chạy thông minh theo định dạng tệp"
              selectedFile={droppedFile}
              onFileSelected={(f) => setDroppedFile(f)}
              onClear={() => setDroppedFile(null)}
              sourceLabel="Trang chủ"
              hint="Hỗ trợ DOCX, XLSX/XLS, PDF, PPTX, HTML, CSV, JSON, PNG/JPG, MD"
            />
          </div>
        </div>

        {droppedFile && recommended.length > 0 ? (
          <div className="mt-4 border-t border-slate-100 pt-4 dark:border-slate-800">
            <div className="mb-2 text-xs font-semibold text-slate-700 dark:text-slate-200">
              Quy trình phù hợp cho <span className="font-mono text-indigo-600">{droppedFile.filename}</span>:
            </div>
            <div className="flex flex-wrap gap-2">
              {recommended.map((tool) => (
                <button
                  key={tool.id}
                  type="button"
                  onClick={() => openWithDroppedFile(tool.id)}
                  className="inline-flex items-center gap-1.5 rounded-xl border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-semibold text-slate-800 transition-colors hover:border-indigo-400 hover:bg-indigo-50 hover:text-indigo-700 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
                >
                  <span>{tool.label}</span>
                  <ArrowRight className="h-3.5 w-3.5" />
                </button>
              ))}
            </div>
          </div>
        ) : null}
      </div>

      {/* Section 2: Role-Based Quick Workflows */}
      <div className="space-y-2.5">
        <div className="flex items-center justify-between">
          <h2 className="text-[13.5px] font-semibold text-slate-800 dark:text-slate-200">
            Lối tắt Tác vụ Thực chiến theo Vai trò
          </h2>
          <span className="text-xs text-slate-400">Nhấn Ctrl+K để tìm kiếm toàn cục</span>
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
          {ROLE_SHORTCUTS.map((item) => {
            const accent = ACCENT_CLASSES[item.accent];
            return (
              <button
                key={item.toolId}
                type="button"
                onClick={() => navigateToTool(item.toolId)}
                className={`group flex flex-col justify-between rounded-2xl border border-slate-200/90 border-t-[3px] bg-white p-4 text-left shadow-subtle transition-all hover:-translate-y-0.5 hover:shadow-panel dark:border-slate-800 dark:bg-slate-900 ${accent.border}`}
              >
                <div className="space-y-2">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[11px] font-semibold uppercase tracking-wide text-slate-400 dark:text-slate-500">
                      {item.role}
                    </span>
                    <span className={`flex h-7 w-7 items-center justify-center rounded-lg ${accent.bgSoft}`}>
                      {item.icon}
                    </span>
                  </div>
                  <h3 className="text-[13.5px] font-semibold text-slate-900 group-hover:text-indigo-600 dark:text-slate-100 dark:group-hover:text-indigo-400">
                    {item.title}
                  </h3>
                  <p className="text-xs leading-relaxed text-slate-500 dark:text-slate-400">{item.desc}</p>
                </div>
                <div className="mt-3 inline-flex items-center gap-1 text-[11.5px] font-semibold text-indigo-600 dark:text-indigo-400">
                  <span>Mở bàn làm việc</span>
                  <ArrowRight className="h-3 w-3 transition-transform group-hover:translate-x-0.5" />
                </div>
              </button>
            );
          })}
        </div>
      </div>

      {/* Section 3: Saved Templates & Recent History (Live SQLite) */}
      <div className="grid grid-cols-1 gap-4 lg:grid-cols-2">
        <div className="rounded-2xl border border-slate-200/90 bg-white p-4 shadow-subtle dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3 flex items-center justify-between">
            <div className="flex items-center gap-2">
              <FolderKanban className="h-4 w-4 text-indigo-600 dark:text-indigo-400" />
              <h3 className="text-[13px] font-semibold text-slate-900 dark:text-slate-100">
                Mẫu Văn phòng Đã lưu
              </h3>
            </div>
            <button
              type="button"
              onClick={() => navigateToTool('template-library')}
              className="text-xs font-medium text-indigo-600 hover:underline dark:text-indigo-400"
            >
              Quản lý Thư viện →
            </button>
          </div>

          {recentTemplates.length === 0 ? (
            <div className="rounded-xl border border-dashed border-slate-200 px-3 py-5 text-center text-xs text-slate-400 dark:border-slate-800">
              Chưa có mẫu lưu. Lưu hợp đồng, công văn NĐ30 hoặc file Excel mẫu tại{' '}
              <button
                type="button"
                onClick={() => navigateToTool('template-library')}
                className="font-semibold text-indigo-600 hover:underline dark:text-indigo-400"
              >
                Thư viện Mẫu cá nhân
              </button>{' '}
              để tái sử dụng 1-click.
            </div>
          ) : (
            <ul className="space-y-1.5">
              {recentTemplates.map((tpl) => (
                <li
                  key={tpl.id}
                  className="flex items-center justify-between gap-2 rounded-xl border border-slate-100 bg-slate-50/70 px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-950/60"
                >
                  <div className="min-w-0">
                    <div className="truncate font-semibold text-slate-800 dark:text-slate-100">{tpl.name}</div>
                    <div className="truncate text-[11px] text-slate-400">
                      .{tpl.doc_type.toUpperCase()} · {tpl.filename}
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => void handleQuickUseTemplate(tpl)}
                    className="inline-flex shrink-0 items-center gap-1 rounded-lg bg-indigo-600 px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-indigo-700"
                  >
                    <Play className="h-3 w-3" />
                    <span>Dùng ngay</span>
                  </button>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="rounded-2xl border border-slate-200/90 bg-white p-4 shadow-subtle dark:border-slate-800 dark:bg-slate-900">
          <div className="mb-3 flex items-center justify-between">
            <div className="flex items-center gap-2">
              <Clock className="h-4 w-4 text-emerald-600 dark:text-emerald-400" />
              <h3 className="text-[13px] font-semibold text-slate-900 dark:text-slate-100">
                Tệp Xử lý Gần đây
              </h3>
            </div>
            <button
              type="button"
              onClick={() => setHistoryOpen(true)}
              className="text-xs font-medium text-emerald-600 hover:underline dark:text-emerald-400"
            >
              Xem toàn bộ →
            </button>
          </div>

          {recentHistory.length === 0 ? (
            <div className="rounded-xl border border-dashed border-slate-200 px-3 py-5 text-center text-xs text-slate-400 dark:border-slate-800">
              Lịch sử xử lý tệp trong phiên sẽ xuất hiện tự động tại đây để tải lại nhanh chóng.
            </div>
          ) : (
            <ul className="space-y-1.5">
              {recentHistory.map((h) => {
                const name = h.output_name || h.filename || `Tệp #${h.id}`;
                return (
                  <li
                    key={h.id}
                    className="flex items-center justify-between gap-2 rounded-xl border border-slate-100 bg-slate-50/70 px-3 py-2 text-xs dark:border-slate-800 dark:bg-slate-950/60"
                  >
                    <div className="min-w-0">
                      <div className="truncate font-semibold text-slate-800 dark:text-slate-100">{name}</div>
                      <div className="truncate text-[11px] text-slate-400">
                        {h.action || h.tool || 'Hoàn tất'} · {h.created_at || h.timestamp || ''}
                      </div>
                    </div>
                    <a
                      href={buildDownloadUrl(name)}
                      download={name}
                      className="inline-flex shrink-0 items-center gap-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100 dark:border-slate-700 dark:bg-slate-800 dark:text-slate-200"
                    >
                      <Download className="h-3 w-3" />
                      <span>Tải</span>
                    </a>
                  </li>
                );
              })}
            </ul>
          )}
        </div>
      </div>

      {/* Section 4: Specialized Modules Grid */}
      <div className="space-y-2.5">
        <h2 className="text-[13.5px] font-semibold text-slate-800 dark:text-slate-200">
          Danh Mục Mô-đun Chuyên Sâu Khác
        </h2>

        <div className="grid grid-cols-1 gap-3.5 sm:grid-cols-2 lg:grid-cols-3">
          {FEATURED_CARDS.map((card) => {
            const accentStyle = ACCENT_CLASSES[card.accent];
            return (
              <button
                key={card.toolId}
                type="button"
                onClick={() => navigateToTool(card.toolId)}
                className="group flex flex-col justify-between rounded-2xl border border-slate-200/90 bg-white p-4 text-left shadow-subtle transition-all hover:-translate-y-0.5 hover:border-slate-300 hover:shadow-panel dark:border-slate-800 dark:bg-slate-900 dark:hover:border-slate-700"
              >
                <div className="space-y-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <div className={`flex h-9 w-9 items-center justify-center rounded-xl ${accentStyle.bgSoft}`}>
                      {card.icon}
                    </div>
                    <Badge
                      tone={
                        card.accent === 'word'
                          ? 'blue'
                          : card.accent === 'excel'
                            ? 'green'
                            : card.accent === 'pdf'
                              ? 'red'
                              : card.accent === 'slide'
                                ? 'orange'
                                : 'indigo'
                      }
                    >
                      {card.tag}
                    </Badge>
                  </div>
                  <div>
                    <h3 className="text-[13.5px] font-semibold text-slate-900 group-hover:text-indigo-600 dark:text-slate-100 dark:group-hover:text-indigo-400">
                      {card.title}
                    </h3>
                    <p className="mt-1 text-xs leading-relaxed text-slate-500 dark:text-slate-400">
                      {card.desc}
                    </p>
                  </div>
                </div>
                <div className="mt-3 flex items-center gap-1 text-[11px] font-medium text-slate-400 group-hover:text-indigo-600 dark:group-hover:text-indigo-400">
                  <span>Mở công cụ</span>
                  <ArrowRight className="h-3 w-3 transition-transform group-hover:translate-x-0.5" />
                </div>
              </button>
            );
          })}
        </div>
      </div>
    </div>
  );
}
