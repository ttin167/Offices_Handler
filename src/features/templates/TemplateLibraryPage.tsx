import { useCallback, useEffect, useState } from 'react';
import { BookmarkPlus, FolderKanban, Play, RefreshCw, Search, Trash2 } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
  Badge,
  Button,
  EmptyState,
  FileDropZone,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../../components/ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import { apiDelete, apiGet, apiPost, buildDownloadUrl, buildPreviewUrl } from '../../services/api';
import type { ToolId } from '../../types/workspace';

interface TemplateItem {
  id: string;
  name: string;
  category: string;
  doc_type: string;
  description: string;
  tags: string;
  filename: string;
  stored_path: string;
  exists: boolean;
  file_size: number;
  usage_count: number;
  created_at: string;
  recommended_tool: ToolId;
}

const CATEGORIES = [
  { id: 'all', label: 'Tất cả danh mục' },
  { id: 'hop_dong', label: 'Hợp đồng & Pháp lý' },
  { id: 'cong_van', label: 'Công văn NĐ30' },
  { id: 'ke_toan', label: 'Kế toán & Bảng tính' },
  { id: 'nhan_su', label: 'Hành chính – Nhân sự' },
  { id: 'trinh_chieu', label: 'Slide Thuyết trình' },
  { id: 'chung', label: 'Mẫu dùng chung' },
];

function formatBytes(bytes: number): string {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function TemplateLibraryPage() {
  const { consumeHandoffFile, navigateToTool } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [templates, setTemplates] = useState<TemplateItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [filterCat, setFilterCat] = useState('all');
  const [filterType, setFilterType] = useState('all');
  const [searchText, setSearchText] = useState('');

  // Save form
  const [uploadFile, setUploadFile] = useState<SelectedFileInfo | null>(null);
  const [tplName, setTplName] = useState('');
  const [tplCategory, setTplCategory] = useState('cong_van');
  const [tplDesc, setTplDesc] = useState('');
  const [tplTags, setTplTags] = useState('');
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (hf) {
      setUploadFile(sessionFileToSelected(hf));
      setTplName(hf.filename.replace(/\.[^.]+$/, ''));
    }
  }, [consumeHandoffFile]);

  const loadTemplates = useCallback(async () => {
    setLoading(true);
    try {
      const params = new URLSearchParams();
      if (filterCat !== 'all') params.set('category', filterCat);
      if (filterType !== 'all') params.set('doc_type', filterType);
      if (searchText.trim()) params.set('q', searchText.trim());
      const q = params.toString() ? `?${params.toString()}` : '';
      const res = await apiGet<{ success?: boolean; templates?: TemplateItem[] }>(`/api/templates${q}`);
      setTemplates(res.templates || []);
    } catch (err) {
      toast.error('Không tải được Thư viện Mẫu', err instanceof Error ? err.message : String(err));
    } finally {
      setLoading(false);
    }
  }, [filterCat, filterType, searchText, toast]);

  useEffect(() => {
    void loadTemplates();
  }, [loadTemplates]);

  const handleSaveTemplate = async () => {
    if (!uploadFile) {
      toast.warning('Chưa chọn tệp mẫu', 'Vui lòng tải lên tệp Word, Excel, PowerPoint hoặc PDF để lưu.');
      return;
    }
    setSaving(true);
    try {
      await apiPost('/api/templates/save', {
        file_path: uploadFile.filePath,
        name: tplName.trim() || uploadFile.filename.replace(/\.[^.]+$/, ''),
        category: tplCategory,
        description: tplDesc.trim(),
        tags: tplTags.trim(),
      });
      toast.success('Đã lưu vào Thư viện Mẫu cá nhân', tplName.trim() || uploadFile.filename);
      setUploadFile(null);
      setTplName('');
      setTplDesc('');
      setTplTags('');
      await loadTemplates();
    } catch (err) {
      toast.error('Lỗi lưu mẫu', err instanceof Error ? err.message : String(err));
    } finally {
      setSaving(false);
    }
  };

  const handleUseTemplate = async (item: TemplateItem, targetTool?: ToolId) => {
    try {
      const res = await apiPost<{
        filename: string;
        file_path: string;
        preview_url?: string;
        download_url?: string;
        recommended_tool?: ToolId;
      }>(`/api/templates/${encodeURIComponent(item.id)}/use`, {});

      const sf = addSessionFile({
        filePath: res.file_path,
        filename: res.filename,
        previewUrl: res.preview_url || buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: `Mẫu: ${item.name}`,
      });
      toast.success(`Đã mở bản sao mẫu "${item.name}"`);
      navigateToTool(targetTool || res.recommended_tool || item.recommended_tool || 'word-quick-patch', sf);
    } catch (err) {
      toast.error('Không thể khởi tạo từ mẫu', err instanceof Error ? err.message : String(err));
    }
  };

  const handleDeleteTemplate = async (item: TemplateItem) => {
    try {
      await apiDelete(`/api/templates/${encodeURIComponent(item.id)}`);
      toast.success(`Đã xóa mẫu "${item.name}"`);
      await loadTemplates();
    } catch (err) {
      toast.error('Lỗi xóa mẫu', err instanceof Error ? err.message : String(err));
    }
  };

  const leftPanel = (
    <div className="space-y-4">
      <FileDropZone
        label="Tải tệp mẫu mới (.docx, .xlsx, .xlsm, .pptx, .pdf, .md)"
        accept=".docx,.xlsx,.xlsm,.pptx,.pdf,.md"
        selectedFile={uploadFile}
        onFileSelected={(f) => {
          setUploadFile(f);
          if (!tplName.trim()) setTplName(f.filename.replace(/\.[^.]+$/, ''));
        }}
        onClear={() => setUploadFile(null)}
        sourceLabel="Thư viện Mẫu"
      />

      <div className="space-y-3 rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 dark:border-slate-800 dark:bg-slate-900/50">
        <div>
          <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">Tên mẫu văn bản</label>
          <input
            type="text"
            value={tplName}
            onChange={(e) => setTplName(e.target.value)}
            placeholder="VD: Mẫu Hợp đồng Lao động 2026 ({{HoTen}})"
            className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
          />
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">Phân loại</label>
            <select
              value={tplCategory}
              onChange={(e) => setTplCategory(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
            >
              {CATEGORIES.filter((c) => c.id !== 'all').map((c) => (
                <option key={c.id} value={c.id}>
                  {c.label}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">Thẻ từ khóa (Tags)</label>
            <input
              type="text"
              value={tplTags}
              onChange={(e) => setTplTags(e.target.value)}
              placeholder="VD: nd30, luong, hopdong"
              className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
            />
          </div>
        </div>

        <div>
          <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">Mô tả ngắn</label>
          <textarea
            rows={2}
            value={tplDesc}
            onChange={(e) => setTplDesc(e.target.value)}
            placeholder="Ghi chú các biến {{KEY}} chính hoặc mục đích sử dụng..."
            className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
          />
        </div>

        <Button
          variant="primary"
          loading={saving}
          disabled={!uploadFile}
          icon={<BookmarkPlus className="h-4 w-4" />}
          onClick={handleSaveTemplate}
          className="w-full bg-indigo-600 hover:bg-indigo-700"
        >
          Lưu vào Thư viện Mẫu cục bộ
        </Button>
      </div>
    </div>
  );

  const rightPanel = (
    <div className="space-y-3">
      <div className="flex flex-wrap items-center gap-2 rounded-xl border border-slate-200 bg-white p-3 dark:border-slate-800 dark:bg-slate-900">
        <div className="relative flex-1 min-w-[160px]">
          <Search className="pointer-events-none absolute left-2.5 top-2.5 h-3.5 w-3.5 text-slate-400" />
          <input
            type="text"
            value={searchText}
            onChange={(e) => setSearchText(e.target.value)}
            placeholder="Tìm mẫu theo tên, tag..."
            className="w-full rounded-lg border border-slate-200 bg-slate-50 py-1.5 pl-8 pr-2.5 text-xs dark:border-slate-700 dark:bg-slate-950"
          />
        </div>
        <select
          value={filterCat}
          onChange={(e) => setFilterCat(e.target.value)}
          className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
        >
          {CATEGORIES.map((c) => (
            <option key={c.id} value={c.id}>
              {c.label}
            </option>
          ))}
        </select>
        <select
          value={filterType}
          onChange={(e) => setFilterType(e.target.value)}
          className="rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
        >
          <option value="all">Mọi định dạng</option>
          <option value="docx">Word (.docx)</option>
          <option value="xlsx">Excel (.xlsx)</option>
          <option value="pptx">PowerPoint (.pptx)</option>
          <option value="pdf">PDF (.pdf)</option>
        </select>
        <Button size="sm" variant="outline" loading={loading} icon={<RefreshCw className="h-3.5 w-3.5" />} onClick={loadTemplates}>
          Làm mới
        </Button>
      </div>

      {templates.length === 0 ? (
        <EmptyState
          title="Chưa có mẫu nào trong thư viện cục bộ"
          description="Tải lên mẫu hợp đồng, công văn NĐ30, bảng tính hoặc slide ở cột trái để tái sử dụng chỉ bằng 1 click."
        />
      ) : (
        <div className="grid grid-cols-1 gap-2.5">
          {templates.map((item) => (
            <div
              key={item.id}
              className="flex flex-col justify-between gap-2 rounded-xl border border-slate-200 bg-white p-3.5 transition hover:border-indigo-300 dark:border-slate-800 dark:bg-slate-900 sm:flex-row sm:items-center"
            >
              <div className="min-w-0 space-y-1">
                <div className="flex flex-wrap items-center gap-1.5">
                  <FolderKanban className="h-4 w-4 text-indigo-600 shrink-0" />
                  <span className="truncate text-xs font-semibold text-slate-900 dark:text-slate-100">
                    {item.name}
                  </span>
                  <Badge tone="blue">.{item.doc_type.toUpperCase()}</Badge>
                  <Badge tone="slate">{formatBytes(item.file_size)}</Badge>
                  <span className="text-[10px] text-slate-400">Dùng {item.usage_count} lần</span>
                </div>
                {item.description ? (
                  <p className="text-[11px] text-slate-600 dark:text-slate-400">{item.description}</p>
                ) : null}
                <div className="text-[10px] text-slate-400">
                  Tệp gốc: {item.filename} {item.tags ? `· #${item.tags}` : ''}
                </div>
              </div>
              <div className="flex shrink-0 items-center gap-1.5">
                <Button
                  size="sm"
                  variant="primary"
                  icon={<Play className="h-3 w-3" />}
                  onClick={() => void handleUseTemplate(item)}
                  className="bg-indigo-600 hover:bg-indigo-700"
                >
                  Dùng ngay
                </Button>
                {item.doc_type === 'docx' ? (
                  <Button size="sm" variant="outline" onClick={() => void handleUseTemplate(item, 'word-mail-merge')}>
                    Trộn thư
                  </Button>
                ) : null}
                <button
                  type="button"
                  onClick={() => void handleDeleteTemplate(item)}
                  className="rounded-lg p-1.5 text-slate-400 hover:bg-red-50 hover:text-red-600 dark:hover:bg-red-950/40"
                  title="Xóa mẫu"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );

  return (
    <SplitWorkspace
      title="Thư Viện Mẫu Văn Bản Cá Nhân"
      subtitle="Lưu trữ cục bộ các mẫu Hợp đồng, Công văn NĐ30, Bảng tính Excel và Slide mẫu để gọi lại tức thì không cần tải lên lặp lại."
      badgeText="Local SQLite Store"
      accent="studio"
      leftPanel={leftPanel}
      resultPanel={rightPanel}
      rightHeaderExtra={<Badge tone="green">100% Offline Local</Badge>}
    />
  );
}
