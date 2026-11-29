import type { DomainAccent, DomainGroupId, ToolId, ToolNavItem } from '../types/workspace';

export interface DomainGroup {
  id: DomainGroupId;
  label: string;
  shortLabel: string;
  accent: DomainAccent;
}

export const DOMAIN_GROUPS: DomainGroup[] = [
  { id: 'home', label: 'Khởi đầu & Mẫu lưu', shortLabel: 'Trang chủ', accent: 'neutral' },
  { id: 'word', label: 'Word Studio (NĐ30)', shortLabel: 'Word', accent: 'word' },
  { id: 'excel', label: 'Excel Power (12 Công cụ)', shortLabel: 'Excel', accent: 'excel' },
  { id: 'pdf', label: 'PDF Pro (20 Công cụ)', shortLabel: 'PDF', accent: 'pdf' },
  { id: 'visual', label: 'Trình chiếu & Sơ đồ', shortLabel: 'Slide', accent: 'slide' },
  { id: 'convert', label: 'Chuyển đổi, OCR & QA', shortLabel: 'Đổi & QA', accent: 'studio' },
];

export const TOOL_CATALOG: ToolNavItem[] = [
  {
    id: 'home',
    label: 'Trang chủ Launcher',
    shortDesc: 'Thả tệp thông minh, lối tắt theo vai trò & truy cập nhanh tệp/mẫu gần đây',
    domain: 'home',
    accent: 'neutral',
    keywords: ['home', 'launcher', 'trang chu', 'bat dau'],
    supportedExts: ['docx', 'pdf', 'xlsx', 'xls', 'xlsm', 'xlsb', 'pptx', 'md', 'html', 'csv', 'json', 'eml', 'msg', 'png', 'jpg'],
  },
  {
    id: 'template-library',
    label: 'Thư viện Mẫu cá nhân',
    shortDesc: 'Lưu cục bộ mẫu hợp đồng, công văn NĐ30, bảng tính Excel & slide để dùng 1-click',
    domain: 'home',
    accent: 'studio',
    keywords: ['template', 'thu vien', 'mau', 'hop dong', 'cong van', 'library', 'save'],
    supportedExts: ['docx', 'xlsx', 'xlsm', 'pptx', 'pdf', 'md'],
  },
  {
    id: 'word-polish',
    label: 'Chuẩn hóa Nghị định 30',
    shortDesc: 'Căn lề NĐ 30/2020, ẩn trang 1, khối Nơi nhận/Ký tên & chốt sạch Track Changes',
    domain: 'word',
    accent: 'word',
    keywords: ['word', 'nd30', 'nghi dinh 30', 'polish', 'chuan hoa', 'page x/y', 'clean revisions'],
    supportedExts: ['docx'],
  },
  {
    id: 'word-merge-split',
    label: 'Gộp, Tách & Đóng dấu Word',
    shortDesc: 'Gộp nhiều DOCX giữ ảnh, tách chương ra ZIP, chèn Watermark & Header/Footer',
    domain: 'word',
    accent: 'word',
    keywords: ['word', 'merge', 'split', 'gop', 'tach', 'watermark', 'header', 'footer'],
    supportedExts: ['docx'],
  },
  {
    id: 'word-mail-merge',
    label: 'Trộn thư & Ánh xạ Trường',
    shortDesc: 'Trộn hợp đồng hàng loạt từ Excel/CSV/JSON kèm bộ lọc đọc tiền {{SoTien:vn_words}}',
    domain: 'word',
    accent: 'word',
    keywords: ['mail merge', 'tron thu', 'vn_words', 'doc tien', 'anh xa', 'hop dong'],
    supportedExts: ['docx', 'xlsx', 'csv', 'json'],
  },
  {
    id: 'word-quick-patch',
    label: 'Điền mẫu nhanh ({{KEY}})',
    shortDesc: 'Quét tự động biến {{KEY}} và bảng lặp trong template Word để điền tốc độ cao',
    domain: 'word',
    accent: 'word',
    keywords: ['patch', 'dien mau', 'token', 'bieu mau', 'word'],
    supportedExts: ['docx'],
  },
  {
    id: 'word-diff',
    label: 'So sánh & Track Changes',
    shortDesc: 'Đối chiếu 2 phiên bản hợp đồng/văn bản Word, xuất Track Changes đỏ xanh',
    domain: 'word',
    accent: 'word',
    keywords: ['diff', 'redline', 'so sanh', 'track changes', 'word'],
    supportedExts: ['docx'],
  },
  {
    id: 'word-math',
    label: 'Biên tập Công thức Toán',
    shortDesc: 'Bảng ký hiệu Toán/Vật lý, xem trước LaTeX OMML trực tiếp và xuất ra Word (.docx)',
    domain: 'word',
    accent: 'word',
    keywords: ['math', 'latex', 'toan hoc', 'omml', 'cong thuc', 'word'],
    supportedExts: ['docx'],
  },
  {
    id: 'pdf-pro',
    label: 'PDF Pro (20 Công cụ)',
    shortDesc: 'Ghép/tách trang-MB-Bookmark, đặt mộc/chữ ký trực quan, PAdES, AES-256 & PDF/A-2b',
    domain: 'pdf',
    accent: 'pdf',
    keywords: ['pdf', 'ky ten', 'giap lai', 'nen', 'ghep', 'tach', 'redact', 'aes', 'pdfa', 'acroform', 'verify', 'moc dong', 'bookmark'],
    supportedExts: ['pdf', 'png', 'jpg', 'jpeg', 'xlsx'],
  },
  {
    id: 'excel-power',
    label: 'Excel Power Suite (12 Công cụ)',
    shortDesc: 'Làm sạch, Unmerge, Unpivot, Đối soát Key, Đọc tiền VNĐ, Pivot, XLOOKUP & Chốt bảng',
    domain: 'excel',
    accent: 'excel',
    keywords: ['excel', 'power', 'clean', 'trim', 'tach ten', 'pivot', 'xlookup', 'diff', 'unmerge', 'unpivot', 'reconcile', 'doi soat', 'vn_words', 'xlsx', 'xlsb'],
    supportedExts: ['xlsx', 'xls', 'xlsm', 'xlsb'],
  },
  {
    id: 'excel-reporting',
    label: 'Báo cáo & Hợp nhất Excel',
    shortDesc: 'Tổng hợp nhiều workbook và xuất bảng tính thành báo cáo Word/PDF tóm tắt',
    domain: 'excel',
    accent: 'excel',
    keywords: ['excel', 'brief', 'bao cao', 'consolidate', 'hop nhat', 'xlsx', 'xlsb'],
    supportedExts: ['xlsx', 'xls', 'xlsm', 'xlsb'],
  },
  {
    id: 'excel-tracker',
    label: 'Sổ Theo dõi Công việc',
    shortDesc: 'Thêm, sửa, xóa đầu việc và đồng bộ tiến độ ngày trên workbook chuẩn',
    domain: 'excel',
    accent: 'excel',
    keywords: ['tracker', 'so cong viec', 'tien do', 'task', 'project_tracking'],
    supportedExts: ['xlsx'],
  },
  {
    id: 'excel-formulas',
    label: 'Cẩm nang 57 Công thức',
    shortDesc: 'Tra cứu 57 hàm thực chiến (XLOOKUP, SUMIFS...), copy 1-click & tải file Demo',
    domain: 'excel',
    accent: 'excel',
    keywords: ['formula', 'cong thuc', '57', 'xlookup', 'sumifs', 'vlookup', 'playbook'],
    supportedExts: ['xlsx'],
  },
  {
    id: 'excel-template',
    label: 'Mẫu Excel, AST & Khổ in',
    shortDesc: 'Điền dữ liệu giữ 100% template, kiểm định 12 cổng, tính AST & khóa khổ in A4',
    domain: 'excel',
    accent: 'excel',
    keywords: ['template', 'mutate', 'validate', 'ast', 'eval', 'print setup', '12 gates'],
    supportedExts: ['xlsx', 'xlsm'],
  },
  {
    id: 'convert-universal',
    label: 'Chuyển đổi Đa định dạng',
    shortDesc: 'Chuyển đổi 2 chiều PDF ↔ Word ↔ MD ↔ PPTX ↔ HTML ↔ Excel/CSV/JSON & Email (.EML/.MSG)',
    domain: 'convert',
    accent: 'studio',
    keywords: ['convert', 'chuyen doi', 'pdf to word', 'docx to pdf', 'markdown', 'csv', 'json', 'html', 'eml', 'msg', 'email', 'xlsb'],
    supportedExts: ['pdf', 'docx', 'md', 'pptx', 'xlsx', 'xls', 'xlsm', 'xlsb', 'html', 'csv', 'json', 'eml', 'msg'],
  },
  {
    id: 'ocr-vietnamese',
    label: 'OCR Tiếng Việt & PDF 2 Lớp',
    shortDesc: 'Nhận dạng tiếng Việt, xuất Searchable PDF bôi đen được, lọc mộc đỏ HSV & nắn nghiêng',
    domain: 'convert',
    accent: 'studio',
    keywords: ['ocr', 'scan', 'moc do', 'tieng viet', 'tesseract', 'deskew', 'searchable pdf'],
    supportedExts: ['pdf', 'png', 'jpg', 'jpeg', 'tif', 'tiff'],
  },
  {
    id: 'scan-enhance',
    label: 'Làm phẳng & Tăng nét Ảnh (4x)',
    shortDesc: 'Bắt 4 góc nắn phẳng, khử nhòe quang học Richardson-Lucy (không ghép mặt giả) & xuất 300 DPI',
    domain: 'convert',
    accent: 'studio',
    keywords: ['image', 'photo', 'enhance', 'upscale', '4x', 'deblur', 'lam net', 'nang do phan giai', 'phang anh', 'richardson lucy', 'scan'],
    supportedExts: ['png', 'jpg', 'jpeg', 'webp', 'bmp', 'tif', 'tiff', 'pdf'],
  },
  {
    id: 'qa-security',
    label: 'QA, CDR & Clean Before Send',
    shortDesc: 'Chốt sạch 1-Click trước khi gửi, kiểm định 13 cổng OpenXML, Deep CDR & che PII',
    domain: 'convert',
    accent: 'studio',
    keywords: ['qa', 'audit', 'security', 'bao mat', 'cdr', 'macro', 'pii', 'cccd', 'clean before send'],
    supportedExts: ['docx', 'xlsx', 'xlsm', 'docm', 'pdf', 'pptx', 'csv', 'zip'],
  },
  {
    id: 'workflow-pipeline',
    label: 'Chuỗi Tác vụ Tự động (Pipeline)',
    shortDesc: 'Ghép 16 bước xử lý nối tiếp & chạy lô hàng loạt xuất gói .ZIP tự động',
    domain: 'convert',
    accent: 'studio',
    keywords: ['pipeline', 'workflow', 'tu dong', 'chuoi tac vu', 'cdr', 'pdfa', 'batch'],
    supportedExts: ['docx', 'pdf', 'xlsx', 'pptx', 'md', 'html'],
  },
  {
    id: 'presentation-studio',
    label: 'PowerPoint 16:9 & Hậu kỳ',
    shortDesc: 'Tổng hợp slide 16:9, điền {{KEY}}/Trộn slide, nén ảnh, gộp/tách & xuất Speaker Notes',
    domain: 'visual',
    accent: 'slide',
    keywords: ['pptx', 'slide', 'powerpoint', 'trinh chieu', '16:9', 'deck', 'patch', 'compress'],
    supportedExts: ['docx', 'pdf', 'md', 'pptx', 'json'],
  },
  {
    id: 'diagram-studio',
    label: 'Xưởng Sơ đồ Kỹ thuật',
    shortDesc: 'Vẽ Mermaid, PlantUML, Draw.io XML, Canvas tương tác & quét mã Python/SQL ra 300 DPI',
    domain: 'visual',
    accent: 'studio',
    keywords: ['diagram', 'so do', 'mermaid', 'plantuml', 'drawio', 'erd', 'flowchart', 'py', 'sql'],
    supportedExts: ['json', 'mmd', 'puml', 'drawio', 'py', 'sql'],
  },
];

export function getToolMeta(id: ToolId): ToolNavItem {
  return TOOL_CATALOG.find((item) => item.id === id) || TOOL_CATALOG[0];
}

export function suggestToolsForExtension(ext: string): ToolNavItem[] {
  const clean = ext.toLowerCase().replace('.', '');
  if (!clean) return [];
  return TOOL_CATALOG.filter((t) => t.id !== 'home' && t.supportedExts.includes(clean));
}

export const ACCENT_CLASSES: Record<
  DomainAccent,
  { badge: string; text: string; bgSoft: string; border: string; button: string }
> = {
  neutral: {
    badge: 'bg-slate-100 text-slate-700 dark:bg-slate-800 dark:text-slate-300',
    text: 'text-slate-700 dark:text-slate-200',
    bgSoft: 'bg-slate-100/80 dark:bg-slate-800/70',
    border: 'border-slate-300 dark:border-slate-700',
    button: 'bg-slate-900 hover:bg-slate-800 text-white dark:bg-slate-100 dark:text-slate-900',
  },
  word: {
    badge: 'bg-blue-50 text-blue-700 border-blue-200 dark:bg-blue-950/60 dark:text-blue-300 dark:border-blue-800',
    text: 'text-blue-600 dark:text-blue-400',
    bgSoft: 'bg-blue-50 dark:bg-blue-950/40',
    border: 'border-blue-500/80 dark:border-blue-500/70',
    button: 'bg-blue-600 hover:bg-blue-700 text-white',
  },
  excel: {
    badge: 'bg-emerald-50 text-emerald-700 border-emerald-200 dark:bg-emerald-950/60 dark:text-emerald-300 dark:border-emerald-800',
    text: 'text-emerald-600 dark:text-emerald-400',
    bgSoft: 'bg-emerald-50 dark:bg-emerald-950/40',
    border: 'border-emerald-500/80 dark:border-emerald-500/70',
    button: 'bg-emerald-600 hover:bg-emerald-700 text-white',
  },
  pdf: {
    badge: 'bg-red-50 text-red-700 border-red-200 dark:bg-red-950/60 dark:text-red-300 dark:border-red-800',
    text: 'text-red-600 dark:text-red-400',
    bgSoft: 'bg-red-50 dark:bg-red-950/40',
    border: 'border-red-500/80 dark:border-red-500/70',
    button: 'bg-red-600 hover:bg-red-700 text-white',
  },
  slide: {
    badge: 'bg-orange-50 text-orange-700 border-orange-200 dark:bg-orange-950/60 dark:text-orange-300 dark:border-orange-800',
    text: 'text-orange-600 dark:text-orange-400',
    bgSoft: 'bg-orange-50 dark:bg-orange-950/40',
    border: 'border-orange-500/80 dark:border-orange-500/70',
    button: 'bg-orange-600 hover:bg-orange-700 text-white',
  },
  studio: {
    badge: 'bg-indigo-50 text-indigo-700 border-indigo-200 dark:bg-indigo-950/60 dark:text-indigo-300 dark:border-indigo-800',
    text: 'text-indigo-600 dark:text-indigo-400',
    bgSoft: 'bg-indigo-50 dark:bg-indigo-950/40',
    border: 'border-indigo-500/80 dark:border-indigo-500/70',
    button: 'bg-indigo-600 hover:bg-indigo-700 text-white',
  },
};
