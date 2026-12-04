import React, { useState } from 'react';
import { ArrowDown, ArrowUp, Plus, Trash2 } from 'lucide-react';
import { Button, CollapsibleSection, type SelectedFileInfo } from '../../../components/ui';
import { PdfPageOrganizerGrid } from '../PdfPageOrganizerGrid';
import type { PdfToolKey } from './types';

export function PdfOrganizePanels({
  activeTool,
  primaryPdf,
  running,
  mergeList,
  setMergeList,
  imageList,
  setImageList,
  onMultiUpload,
  runPdfTool,
}: {
  activeTool: PdfToolKey;
  primaryPdf: SelectedFileInfo | null;
  running: boolean;
  mergeList: SelectedFileInfo[];
  setMergeList: React.Dispatch<React.SetStateAction<SelectedFileInfo[]>>;
  imageList: SelectedFileInfo[];
  setImageList: React.Dispatch<React.SetStateAction<SelectedFileInfo[]>>;
  onMultiUpload: (files: FileList | null, target: 'merge' | 'images') => Promise<void>;
  runPdfTool: (
    action: string,
    payload: Record<string, unknown>,
    title: string,
    requirePrimary?: boolean,
  ) => Promise<void>;
}) {
  const [splitMode, setSplitMode] = useState<'ranges' | 'size_mb' | 'bookmarks'>('ranges');
  const [splitRanges, setSplitRanges] = useState('');
  const [splitMaxMb, setSplitMaxMb] = useState('2.0');
  const [splitBookmarkLevel, setSplitBookmarkLevel] = useState(1);

  const [imgPageSize, setImgPageSize] = useState('A4');
  const [imgOrientation, setImgOrientation] = useState('auto');
  const [expDpi, setExpDpi] = useState(300);
  const [expFmt, setExpFmt] = useState('png');

  const [normOrientation, setNormOrientation] = useState('auto');
  const [batesPrefix, setBatesPrefix] = useState('');
  const [batesPattern, setBatesPattern] = useState('{prefix} | Trang {page:02d}/{total:02d}');
  const [batesPosition, setBatesPosition] = useState('bottom-right');

  const [cleanAngle, setCleanAngle] = useState(0);
  const [removeBlanks, setRemoveBlanks] = useState(true);

  const moveListItem = (
    setter: React.Dispatch<React.SetStateAction<SelectedFileInfo[]>>,
    idx: number,
    dir: -1 | 1,
  ) => {
    setter((prev) => {
      const target = idx + dir;
      if (target < 0 || target >= prev.length) return prev;
      const next = [...prev];
      const [item] = next.splice(idx, 1);
      next.splice(target, 0, item);
      return next;
    });
  };

  const renderMultiQueue = (
    items: SelectedFileInfo[],
    setter: React.Dispatch<React.SetStateAction<SelectedFileInfo[]>>,
    accept: string,
    target: 'merge' | 'images',
    emptyText: string,
  ) => (
    <div className="space-y-2">
      <div className="flex items-center justify-between">
        <span className="text-xs font-medium text-slate-600 dark:text-slate-400">
          Danh sách tệp ({items.length})
        </span>
        <label className="inline-flex cursor-pointer items-center gap-1.5 rounded-lg border border-red-200 bg-red-50 px-2.5 py-1.5 text-xs font-medium text-red-700 hover:bg-red-100 dark:border-red-900/60 dark:bg-red-950/40 dark:text-red-300">
          <Plus className="h-3.5 w-3.5" />
          <span>Thêm nhiều tệp</span>
          <input
            type="file"
            multiple
            accept={accept}
            className="hidden"
            onChange={(e) => {
              void onMultiUpload(e.target.files, target);
              e.currentTarget.value = '';
            }}
          />
        </label>
      </div>
      {items.length === 0 ? (
        <div className="rounded-lg border border-dashed border-slate-200 px-3 py-5 text-center text-xs text-slate-500 dark:border-slate-800 dark:text-slate-400">
          {emptyText}
        </div>
      ) : (
        <ul className="max-h-48 space-y-1.5 overflow-y-auto pr-1">
          {items.map((f, idx) => (
            <li
              key={`${f.filePath}-${idx}`}
              className="flex items-center justify-between gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-800 dark:bg-slate-950"
            >
              <span className="truncate font-medium text-slate-800 dark:text-slate-200">
                {idx + 1}. {f.filename}
              </span>
              <div className="flex shrink-0 items-center gap-1">
                <button
                  type="button"
                  disabled={idx === 0}
                  onClick={() => moveListItem(setter, idx, -1)}
                  className="rounded p-1 text-slate-500 hover:bg-slate-100 disabled:opacity-30 dark:hover:bg-slate-800"
                >
                  <ArrowUp className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  disabled={idx === items.length - 1}
                  onClick={() => moveListItem(setter, idx, 1)}
                  className="rounded p-1 text-slate-500 hover:bg-slate-100 disabled:opacity-30 dark:hover:bg-slate-800"
                >
                  <ArrowDown className="h-3.5 w-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => setter((prev) => prev.filter((_, i) => i !== idx))}
                  className="rounded p-1 text-red-500 hover:bg-red-50 dark:hover:bg-red-950/40"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                </button>
              </div>
            </li>
          ))}
        </ul>
      )}
    </div>
  );

  switch (activeTool) {
    case 'reorganize':
      return (
        <PdfPageOrganizerGrid
          pdfFile={primaryPdf}
          loadingAction={running}
          onApplyReorganize={(pagesPlan) =>
            void runPdfTool('reorganize', { pages_plan: pagesPlan }, 'Tổ chức & sắp xếp trang PDF')
          }
        />
      );

    case 'merge':
      return (
        <div className="space-y-3">
          {renderMultiQueue(
            mergeList,
            setMergeList,
            '.pdf',
            'merge',
            'Chọn ít nhất 2 tệp PDF để nối thành một văn bản thống nhất.',
          )}
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={mergeList.length < 2}
            onClick={() =>
              void runPdfTool(
                'merge',
                { inputs: mergeList.map((m) => m.filePath) },
                'Ghép nối nhiều PDF',
                false,
              )
            }
            className="w-full"
          >
            Ghép {mergeList.length} tệp PDF thành 1 file
          </Button>
        </div>
      );

    case 'split':
      return (
        <div className="space-y-3">
          <div>
            <label className="office-label">Chế độ tách PDF</label>
            <select
              value={splitMode}
              onChange={(e) => setSplitMode(e.target.value as 'ranges' | 'size_mb' | 'bookmarks')}
              className="office-select"
            >
              <option value="ranges">Theo khoảng trang thủ công (VD: 1-3, 4-8)</option>
              <option value="size_mb">Theo giới hạn dung lượng MB (Nộp thuế / Ngân hàng)</option>
              <option value="bookmarks">Theo Mục lục / Bookmarks chương mục</option>
            </select>
          </div>
          {splitMode === 'ranges' ? (
            <div>
              <label className="office-label">Khoảng trang tách (tùy chọn)</label>
              <input
                type="text"
                value={splitRanges}
                onChange={(e) => setSplitRanges(e.target.value)}
                placeholder="Để trống để tách từng trang, hoặc nhập: 1-3, 4-8"
                className="office-input"
              />
            </div>
          ) : splitMode === 'size_mb' ? (
            <div>
              <label className="office-label">Dung lượng tối đa mỗi phần (MB)</label>
              <input
                type="number"
                step="0.5"
                min="0.1"
                value={splitMaxMb}
                onChange={(e) => setSplitMaxMb(e.target.value)}
                className="office-input"
              />
            </div>
          ) : (
            <div>
              <label className="office-label">Cấp độ Bookmark để cắt chương</label>
              <select
                value={splitBookmarkLevel}
                onChange={(e) => setSplitBookmarkLevel(Number(e.target.value))}
                className="office-select"
              >
                <option value={1}>Cấp 1 (Chương lớn)</option>
                <option value={2}>Cấp 1–2 (Chương &amp; Mục con)</option>
              </select>
            </div>
          )}
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() => {
              if (splitMode === 'size_mb') {
                void runPdfTool(
                  'split-size',
                  { max_mb: Number(splitMaxMb) || 2.0 },
                  `Tách PDF theo giới hạn ${splitMaxMb}MB (.ZIP)`,
                );
              } else if (splitMode === 'bookmarks') {
                void runPdfTool(
                  'split-bookmarks',
                  { level: splitBookmarkLevel },
                  'Tách PDF theo Mục lục Bookmarks (.ZIP)',
                );
              } else {
                void runPdfTool('split', { ranges: splitRanges.trim() || null }, 'Tách trang PDF (.ZIP)');
              }
            }}
            className="w-full"
          >
            Tách PDF và đóng gói ZIP
          </Button>
        </div>
      );

    case 'images_to_pdf':
      return (
        <div className="space-y-3">
          {renderMultiQueue(
            imageList,
            setImageList,
            '.png,.jpg,.jpeg,.webp',
            'images',
            'Thêm các ảnh chụp chứng từ (.png, .jpg, .webp) để gộp thành PDF chuẩn in ấn.',
          )}
          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="office-label">Khổ giấy</label>
              <select
                value={imgPageSize}
                onChange={(e) => setImgPageSize(e.target.value)}
                className="office-select"
              >
                <option value="A4">Chuẩn A4</option>
                <option value="Letter">Letter (US)</option>
                <option value="fit_image">Vừa khít kích thước ảnh</option>
              </select>
            </div>
            <div>
              <label className="office-label">Hướng trang</label>
              <select
                value={imgOrientation}
                onChange={(e) => setImgOrientation(e.target.value)}
                className="office-select"
              >
                <option value="auto">Tự động theo tỉ lệ ảnh</option>
                <option value="portrait">Dọc (Portrait)</option>
                <option value="landscape">Ngang (Landscape)</option>
              </select>
            </div>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={imageList.length === 0}
            onClick={() =>
              void runPdfTool(
                'images_to_pdf',
                {
                  images: imageList.map((i) => i.filePath),
                  page_size: imgPageSize,
                  orientation: imgOrientation,
                },
                'Gộp ảnh thành PDF',
                false,
              )
            }
            className="w-full"
          >
            Chuyển {imageList.length} ảnh thành PDF
          </Button>
        </div>
      );

    case 'export_images_zip':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="office-label">Độ phân giải</label>
              <select
                value={expDpi}
                onChange={(e) => setExpDpi(Number(e.target.value))}
                className="office-select"
              >
                <option value={150}>150 DPI (Nhẹ)</option>
                <option value={300}>300 DPI (Sắc nét chuẩn in)</option>
                <option value={600}>600 DPI (Siêu nét)</option>
              </select>
            </div>
            <div>
              <label className="office-label">Định dạng ảnh</label>
              <select value={expFmt} onChange={(e) => setExpFmt(e.target.value)} className="office-select">
                <option value="png">PNG (Không mất nét chữ)</option>
                <option value="jpg">JPG (Dung lượng nhỏ)</option>
              </select>
            </div>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfTool('export_images_zip', { dpi: expDpi, format: expFmt }, 'Xuất PDF ra bộ ảnh ZIP')
            }
            className="w-full"
          >
            Xuất từng trang PDF ra ZIP
          </Button>
        </div>
      );

    case 'extract_tables':
      return (
        <div className="space-y-3">
          <p className="text-[12.5px] leading-relaxed text-slate-600 dark:text-slate-300">
            Tự động nhận diện toàn bộ bảng biểu trong PDF và xuất ra các sheet Excel (.xlsx) giữ nguyên số 0 đầu (@) và cấu trúc hàng/cột.
          </p>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() => void runPdfTool('extract_tables', {}, 'Bóc tách bảng PDF sang Excel')}
            className="w-full"
          >
            Bóc toàn bộ bảng sang Excel
          </Button>
        </div>
      );

    case 'compress':
      return (
        <div className="space-y-3">
          <p className="text-[12.5px] leading-relaxed text-slate-600 dark:text-slate-300">
            Dọn rác đối tượng thừa, nén luồng hình ảnh và giảm dung lượng PDF phục vụ gửi email hoặc nộp hồ sơ cổng dịch vụ công.
          </p>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() => void runPdfTool('compress', {}, 'Nén tối ưu dung lượng PDF')}
            className="w-full"
          >
            Nén PDF ngay
          </Button>
        </div>
      );

    case 'normalize_a4':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <label className="office-label">Hướng giấy A4</label>
              <select
                value={normOrientation}
                onChange={(e) => setNormOrientation(e.target.value)}
                className="office-select"
              >
                <option value="auto">Tự động (Theo trang)</option>
                <option value="portrait">Đồng bộ Dọc (A4 Portrait)</option>
                <option value="landscape">Đồng bộ Ngang (A4 Landscape)</option>
              </select>
            </div>
            <div>
              <label className="office-label">Tiền tố đánh số Bates (tùy chọn)</label>
              <input
                type="text"
                value={batesPrefix}
                onChange={(e) => setBatesPrefix(e.target.value)}
                placeholder="Ví dụ: HS-2026"
                className="office-input"
              />
            </div>
          </div>
          <CollapsibleSection title="Tùy chọn nâng cao (Mẫu Bates & Vị trí)">
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
              <input
                type="text"
                value={batesPattern}
                onChange={(e) => setBatesPattern(e.target.value)}
                placeholder="{prefix} | Trang {page:02d}/{total:02d}"
                className="office-input"
              />
              <select
                value={batesPosition}
                onChange={(e) => setBatesPosition(e.target.value)}
                className="office-select"
              >
                <option value="bottom-right">Góc dưới phải</option>
                <option value="bottom-center">Chính giữa dưới</option>
                <option value="bottom-left">Góc dưới trái</option>
                <option value="top-right">Góc trên phải</option>
              </select>
            </div>
          </CollapsibleSection>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfTool(
                'normalize_a4',
                {
                  orientation: normOrientation,
                  bates_prefix: batesPrefix.trim() || null,
                  bates_pattern: batesPattern,
                  position: batesPosition,
                },
                'Chuẩn hóa A4 & Đánh số Bates',
              )
            }
            className="w-full"
          >
            Chuẩn hóa A4 &amp; Đánh số trang
          </Button>
        </div>
      );

    case 'clean':
      return (
        <div className="space-y-3">
          <label className="flex items-center gap-2 text-[12.5px] font-medium text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={removeBlanks}
              onChange={(e) => setRemoveBlanks(e.target.checked)}
              className="rounded border-slate-300 text-red-600 focus:ring-red-500"
            />
            <span>Tự động phát hiện và loại bỏ trang scan trắng</span>
          </label>
          <div>
            <label className="office-label">Xoay đồng loạt toàn bộ tài liệu</label>
            <select
              value={cleanAngle}
              onChange={(e) => setCleanAngle(Number(e.target.value))}
              className="office-select"
            >
              <option value={0}>Giữ nguyên hướng (0°)</option>
              <option value={90}>Xoay phải 90°</option>
              <option value={180}>Đảo ngược 180°</option>
              <option value={270}>Xoay trái 90° (270°)</option>
            </select>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfTool('clean', { angle: cleanAngle, remove_blanks: removeBlanks }, 'Làm sạch & xoay PDF')
            }
            className="w-full"
          >
            Thực hiện làm sạch PDF
          </Button>
        </div>
      );

    default:
      return null;
  }
}
