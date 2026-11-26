import React from 'react';
import {
  Archive,
  BadgeCheck,
  Eraser,
  EyeOff,
  FileArchive,
  FileKey2,
  FileSpreadsheet,
  FormInput,
  Image as ImageIcon,
  Layers,
  Minimize2,
  PenTool,
  Plus,
  Scissors,
  Shield,
  SlidersHorizontal,
  Sparkles,
  Stamp,
} from 'lucide-react';

export type PdfGroupId = 'organize' | 'sign_forms' | 'security_archival';

export type PdfToolKey =
  | 'reorganize'
  | 'merge'
  | 'split'
  | 'images_to_pdf'
  | 'export_images_zip'
  | 'extract_tables'
  | 'compress'
  | 'normalize_a4'
  | 'clean'
  | 'sign'
  | 'giap_lai'
  | 'dynamic_stamp'
  | 'watermark'
  | 'forms'
  | 'redact'
  | 'protect'
  | 'flatten'
  | 'crypto_sign'
  | 'verify_sign'
  | 'pdfa';

export interface ToolPill {
  id: PdfToolKey;
  label: string;
  icon: React.ReactNode;
}

export interface AcroFieldInfo {
  field_name: string;
  field_type?: string;
  field_value?: string | boolean | null;
}

export const PDF_GROUPS: Array<{ id: PdfGroupId; label: string }> = [
  { id: 'organize', label: '1. Tổ chức & Chuyển đổi (9)' },
  { id: 'sign_forms', label: '2. Ký tên, Con dấu & Biểu mẫu (5)' },
  { id: 'security_archival', label: '3. Bảo mật, PAdES & Lưu trữ (6)' },
];

export const GROUP_TOOLS: Record<PdfGroupId, ToolPill[]> = {
  organize: [
    { id: 'reorganize', label: 'Tổ chức trang', icon: <Layers className="h-3.5 w-3.5" /> },
    { id: 'merge', label: 'Ghép PDF', icon: <Plus className="h-3.5 w-3.5" /> },
    { id: 'split', label: 'Tách PDF (.ZIP)', icon: <Scissors className="h-3.5 w-3.5" /> },
    { id: 'images_to_pdf', label: 'Ảnh sang PDF', icon: <ImageIcon className="h-3.5 w-3.5" /> },
    { id: 'export_images_zip', label: 'PDF ra Ảnh ZIP', icon: <FileArchive className="h-3.5 w-3.5" /> },
    { id: 'extract_tables', label: 'Bóc bảng Excel', icon: <FileSpreadsheet className="h-3.5 w-3.5" /> },
    { id: 'compress', label: 'Nén dung lượng', icon: <Minimize2 className="h-3.5 w-3.5" /> },
    { id: 'normalize_a4', label: 'Chuẩn A4 & Bates', icon: <SlidersHorizontal className="h-3.5 w-3.5" /> },
    { id: 'clean', label: 'Lọc trang trắng', icon: <Eraser className="h-3.5 w-3.5" /> },
  ],
  sign_forms: [
    { id: 'sign', label: 'Ký tên & Con dấu', icon: <PenTool className="h-3.5 w-3.5" /> },
    { id: 'dynamic_stamp', label: 'Mộc nghiệp vụ động', icon: <BadgeCheck className="h-3.5 w-3.5" /> },
    { id: 'giap_lai', label: 'Đóng dấu Giáp lai', icon: <Stamp className="h-3.5 w-3.5" /> },
    { id: 'watermark', label: 'Đóng Watermark', icon: <Sparkles className="h-3.5 w-3.5" /> },
    { id: 'forms', label: 'Điền AcroForm', icon: <FormInput className="h-3.5 w-3.5" /> },
  ],
  security_archival: [
    { id: 'redact', label: 'Che đen PII', icon: <EyeOff className="h-3.5 w-3.5" /> },
    { id: 'protect', label: 'Mật khẩu AES-256', icon: <FileKey2 className="h-3.5 w-3.5" /> },
    { id: 'flatten', label: 'Làm phẳng & Xóa Meta', icon: <Shield className="h-3.5 w-3.5" /> },
    { id: 'crypto_sign', label: 'Ký số PAdES', icon: <BadgeCheck className="h-3.5 w-3.5" /> },
    { id: 'verify_sign', label: 'Kiểm chứng chữ ký', icon: <Shield className="h-3.5 w-3.5" /> },
    { id: 'pdfa', label: 'Chuẩn hóa PDF/A', icon: <Archive className="h-3.5 w-3.5" /> },
  ],
};
