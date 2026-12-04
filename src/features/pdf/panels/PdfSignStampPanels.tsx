import { useState } from 'react';
import {
  Button,
  CollapsibleSection,
  FileDropZone,
  type SelectedFileInfo,
} from '../../../components/ui';
import { useToast } from '../../../context/ToastContext';
import { apiPost } from '../../../services/api';
import { PdfSignaturePad, type SignaturePayload } from '../PdfSignaturePad';
import { PdfVisualPlacementPicker } from '../PdfVisualPlacementPicker';
import type { AcroFieldInfo, PdfToolKey } from './types';

const STAMP_LABELS: Record<string, string> = {
  DA_THANH_TOAN: 'ĐÃ THANH TOÁN',
  BAN_SAO_Y: 'SAO Y BẢN CHÍNH',
  DA_KIEM_TRA: 'ĐÃ KIỂM TRA',
  DA_DUYET: 'ĐÃ PHÊ DUYỆT',
  MAT: 'TÀI LIỆU MẬT',
  KHAN: 'HỎA TỐC / KHẨN',
  NHAP: 'BẢN NHÁP / DRAFT',
};

export function PdfSignStampPanels({
  activeTool,
  primaryPdf,
  running,
  runPdfTool,
  runPdfEndpoint,
}: {
  activeTool: PdfToolKey;
  primaryPdf: SelectedFileInfo | null;
  running: boolean;
  runPdfTool: (
    action: string,
    payload: Record<string, unknown>,
    title: string,
    requirePrimary?: boolean,
  ) => Promise<void>;
  runPdfEndpoint: (
    endpoint: string,
    payload: Record<string, unknown>,
    title: string,
    requirePrimary?: boolean,
  ) => Promise<void>;
}) {
  const toast = useToast();

  // Giáp lai & Watermark
  const [giapLaiStamp, setGiapLaiStamp] = useState<SelectedFileInfo | null>(null);
  const [giapLaiSide, setGiapLaiSide] = useState('right');
  const [giapLaiDiameter, setGiapLaiDiameter] = useState(120);
  const [giapLaiOverlapPct, setGiapLaiOverlapPct] = useState(8);

  const [watermarkText, setWatermarkText] = useState('TÀI LIỆU NỘI BỘ');
  const [watermarkAngle, setWatermarkAngle] = useState(45);
  const [watermarkOpacity, setWatermarkOpacity] = useState(0.25);

  // Dynamic Business Stamp with Visual Picker
  const [dynPreset, setDynPreset] = useState('DA_THANH_TOAN');
  const [dynCustomText, setDynCustomText] = useState('');
  const [dynSubtitle, setDynSubtitle] = useState('');
  const [dynIncludeDate, setDynIncludeDate] = useState(true);
  const [dynPosition, setDynPosition] = useState('top_right');
  const [dynXPct, setDynXPct] = useState<number>(0.78);
  const [dynYPct, setDynYPct] = useState<number>(0.12);
  const [dynColor, setDynColor] = useState('red');
  const [dynPages, setDynPages] = useState('all');

  // AcroForms
  const [formFields, setFormFields] = useState<AcroFieldInfo[]>([]);
  const [formValues, setFormValues] = useState<Record<string, string | boolean>>({});
  const [formFlatten, setFormFlatten] = useState(true);
  const [scanningForm, setScanningForm] = useState(false);

  const handleInspectForms = async () => {
    if (!primaryPdf) {
      toast.warning('Vui lòng nạp tệp PDF trước khi quét biểu mẫu');
      return;
    }
    setScanningForm(true);
    try {
      const res = await apiPost<{
        success: boolean;
        total_fields?: number;
        fields?: AcroFieldInfo[];
        error?: string;
      }>('/api/pdf/inspect-form', { file_path: primaryPdf.filePath });
      const list = res.fields || [];
      setFormFields(list);
      const initialVals: Record<string, string | boolean> = {};
      for (const f of list) {
        if (f.field_type === 'CheckBox') {
          initialVals[f.field_name] = Boolean(f.field_value);
        } else {
          initialVals[f.field_name] =
            f.field_value !== null && f.field_value !== undefined ? String(f.field_value) : '';
        }
      }
      setFormValues(initialVals);
      if (list.length === 0) {
        toast.info('Không tìm thấy trường AcroForm tương tác trong tệp PDF này');
      } else {
        toast.success(`Đã quét được ${list.length} trường AcroForm`);
      }
    } catch (err) {
      toast.error('Lỗi quét AcroForm', err instanceof Error ? err.message : String(err));
    } finally {
      setScanningForm(false);
    }
  };

  switch (activeTool) {
    case 'sign':
      return (
        <PdfSignaturePad
          pdfFile={primaryPdf}
          disabled={!primaryPdf}
          loading={running}
          onApplySign={(sig: SignaturePayload) =>
            void runPdfTool('sign', { signatures: [sig] }, 'Ký tên & Đóng dấu điện tử')
          }
        />
      );

    case 'dynamic_stamp':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <label className="office-label">Mẫu mộc nghiệp vụ</label>
              <select
                value={dynPreset}
                onChange={(e) => setDynPreset(e.target.value)}
                className="office-select"
              >
                <option value="DA_THANH_TOAN">ĐÃ THANH TOÁN</option>
                <option value="BAN_SAO_Y">SAO Y BẢN CHÍNH</option>
                <option value="DA_KIEM_TRA">ĐÃ KIỂM TRA</option>
                <option value="DA_DUYET">ĐÃ PHÊ DUYỆT</option>
                <option value="MAT">TÀI LIỆU MẬT</option>
                <option value="KHAN">HỎA TỐC / KHẨN</option>
                <option value="NHAP">BẢN NHÁP / DRAFT</option>
              </select>
            </div>
            <div>
              <label className="office-label">Màu sắc mộc vector</label>
              <select
                value={dynColor}
                onChange={(e) => setDynColor(e.target.value)}
                className="office-select"
              >
                <option value="red">Đỏ hành chính</option>
                <option value="blue">Xanh dương</option>
                <option value="green">Xanh phê duyệt</option>
                <option value="slate">Xám nháp</option>
              </select>
            </div>
          </div>

          <PdfVisualPlacementPicker
            pdfFile={primaryPdf}
            xPct={dynXPct}
            yPct={dynYPct}
            onChangeCoords={(x, y, presetHint) => {
              setDynXPct(x);
              setDynYPct(y);
              if (presetHint) setDynPosition(presetHint);
            }}
            badgeLabel={dynCustomText.trim() || STAMP_LABELS[dynPreset] || 'ĐÃ THANH TOÁN'}
            colorTone={dynColor}
            angleDeg={-12}
            widthPct={30}
          />

          <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
            <input
              type="text"
              value={dynCustomText}
              onChange={(e) => setDynCustomText(e.target.value)}
              placeholder="Nội dung mộc tùy chỉnh (để trống dùng mẫu)"
              className="office-input"
            />
            <input
              type="text"
              value={dynSubtitle}
              onChange={(e) => setDynSubtitle(e.target.value)}
              placeholder="Dòng phụ (VD: Người duyệt: Nguyễn Văn A)"
              className="office-input"
            />
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
            <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
              <input
                type="checkbox"
                checked={dynIncludeDate}
                onChange={(e) => setDynIncludeDate(e.target.checked)}
                className="rounded border-slate-300"
              />
              <span>Tự chèn ngày hiện tại (dd/mm/yyyy)</span>
            </label>
            <input
              type="text"
              value={dynPages}
              onChange={(e) => setDynPages(e.target.value)}
              placeholder="Trang (all, 1, last)"
              className="office-input w-40"
            />
          </div>

          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfEndpoint(
                '/api/pdf/dynamic-stamp',
                {
                  preset: dynPreset,
                  custom_text: dynCustomText.trim() || undefined,
                  subtitle: dynSubtitle.trim() || undefined,
                  include_date: dynIncludeDate,
                  position: dynPosition,
                  x_pct: dynXPct,
                  y_pct: dynYPct,
                  color: dynColor,
                  pages: dynPages.trim() || 'all',
                },
                'Đóng mộc nghiệp vụ động PDF',
              )
            }
            className="w-full"
          >
            Đóng mộc nghiệp vụ vào vị trí đã chấm
          </Button>
        </div>
      );

    case 'giap_lai':
      return (
        <div className="space-y-3">
          <FileDropZone
            label="Ảnh con dấu tròn nền trong suốt (.png)"
            accept=".png,.jpg,.jpeg,.webp"
            selectedFile={giapLaiStamp}
            onFileSelected={setGiapLaiStamp}
            onClear={() => setGiapLaiStamp(null)}
            sourceLabel="Dấu Giáp lai"
          />
          <div>
            <label className="office-label">Mép đóng dấu giáp lai</label>
            <select
              value={giapLaiSide}
              onChange={(e) => setGiapLaiSide(e.target.value)}
              className="office-select"
            >
              <option value="right">Mép phải tài liệu</option>
              <option value="left">Mép trái tài liệu</option>
            </select>
          </div>
          <CollapsibleSection title="Tùy chọn nâng cao (Đường kính dấu & Độ chườm)">
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label className="mb-1 block text-[11px] text-slate-500">Đường kính (pt)</label>
                <input
                  type="number"
                  min={60}
                  max={220}
                  value={giapLaiDiameter}
                  onChange={(e) => setGiapLaiDiameter(Number(e.target.value))}
                  className="office-input"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] text-slate-500">Chườm mép (%)</label>
                <input
                  type="number"
                  min={2}
                  max={25}
                  value={giapLaiOverlapPct}
                  onChange={(e) => setGiapLaiOverlapPct(Number(e.target.value))}
                  className="office-input"
                />
              </div>
            </div>
          </CollapsibleSection>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf || !giapLaiStamp}
            onClick={() =>
              void runPdfTool(
                'giap_lai',
                {
                  stamp_image_path: giapLaiStamp?.filePath,
                  side: giapLaiSide,
                  stamp_diameter: giapLaiDiameter,
                  overlap_pct: giapLaiOverlapPct,
                },
                'Đóng dấu Giáp lai đa trang',
              )
            }
            className="w-full"
          >
            Cắt &amp; Đóng dấu giáp lai lên tất cả các trang
          </Button>
        </div>
      );

    case 'watermark':
      return (
        <div className="space-y-3">
          <div>
            <label className="office-label">Nội dung Watermark chéo trang</label>
            <input
              type="text"
              value={watermarkText}
              onChange={(e) => setWatermarkText(e.target.value)}
              placeholder="CONFIDENTIAL / BẢN SAO Y BẢN CHÍNH"
              className="office-input"
            />
          </div>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <label className="office-label">Góc xoay</label>
              <select
                value={watermarkAngle}
                onChange={(e) => setWatermarkAngle(Number(e.target.value))}
                className="office-select"
              >
                <option value={45}>Chéo lên (45°)</option>
                <option value={-45}>Chéo xuống (-45°)</option>
                <option value={0}>Ngang giữa trang (0°)</option>
              </select>
            </div>
            <div>
              <label className="office-label">Độ mờ chữ</label>
              <select
                value={watermarkOpacity}
                onChange={(e) => setWatermarkOpacity(Number(e.target.value))}
                className="office-select"
              >
                <option value={0.15}>Nhẹ (15%)</option>
                <option value={0.25}>Tiêu chuẩn (25%)</option>
                <option value={0.4}>Đậm rõ (40%)</option>
              </select>
            </div>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfTool(
                'watermark',
                {
                  watermark_text: watermarkText.trim() || 'CONFIDENTIAL',
                  angle: watermarkAngle,
                  opacity: watermarkOpacity,
                },
                'Đóng Watermark PDF',
              )
            }
            className="w-full"
          >
            Đóng Watermark lên mọi trang
          </Button>
        </div>
      );

    case 'forms':
      return (
        <div className="space-y-3">
          <Button
            variant="outline"
            loading={scanningForm}
            disabled={!primaryPdf}
            onClick={handleInspectForms}
            className="w-full"
          >
            Quét các trường AcroForm có trong PDF
          </Button>
          {formFields.length > 0 ? (
            <div className="max-h-60 space-y-2 overflow-y-auto rounded-lg border border-slate-200 bg-white p-2.5 dark:border-slate-800 dark:bg-slate-900">
              {formFields.map((field) => (
                <div key={field.field_name} className="space-y-1">
                  <label className="block text-[11.5px] font-semibold text-slate-700 dark:text-slate-300">
                    {field.field_name}{' '}
                    <span className="font-normal text-slate-400">({field.field_type || 'Text'})</span>
                  </label>
                  {field.field_type === 'CheckBox' ? (
                    <label className="inline-flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
                      <input
                        type="checkbox"
                        checked={Boolean(formValues[field.field_name])}
                        onChange={(e) =>
                          setFormValues((prev) => ({ ...prev, [field.field_name]: e.target.checked }))
                        }
                        className="rounded border-slate-300 text-red-600"
                      />
                      <span>Đánh dấu chọn</span>
                    </label>
                  ) : (
                    <input
                      type="text"
                      value={String(formValues[field.field_name] ?? '')}
                      onChange={(e) =>
                        setFormValues((prev) => ({ ...prev, [field.field_name]: e.target.value }))
                      }
                      className="office-input"
                    />
                  )}
                </div>
              ))}
            </div>
          ) : null}
          <label className="flex items-center gap-2 text-[12.5px] font-medium text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={formFlatten}
              onChange={(e) => setFormFlatten(e.target.checked)}
              className="rounded border-slate-300 text-red-600"
            />
            <span>Khóa cố định (Flatten) sau khi điền tránh bị sửa đổi</span>
          </label>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf || formFields.length === 0}
            onClick={() =>
              void runPdfTool(
                'fill-form',
                { form_data: formValues, flatten: formFlatten },
                'Điền biểu mẫu AcroForm',
              )
            }
            className="w-full"
          >
            Điền dữ liệu vào PDF
          </Button>
        </div>
      );

    default:
      return null;
  }
}
