import { useState } from 'react';
import {
  Badge,
  Button,
  CollapsibleSection,
  FileDropZone,
  type SelectedFileInfo,
} from '../../../components/ui';
import { useToast } from '../../../context/ToastContext';
import { apiPost } from '../../../services/api';
import type { PdfToolKey } from './types';

export function PdfSecurityArchivalPanels({
  activeTool,
  primaryPdf,
  running,
  setRunning,
  runPdfTool,
  runPdfEndpoint,
}: {
  activeTool: PdfToolKey;
  primaryPdf: SelectedFileInfo | null;
  running: boolean;
  setRunning: (v: boolean) => void;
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

  const [redactPatterns, setRedactPatterns] = useState<string[]>(['cccd', 'phone', 'email']);
  const [redactTerms, setRedactTerms] = useState('');

  const [userPwd, setUserPwd] = useState('');
  const [ownerPwd, setOwnerPwd] = useState('');
  const [allowPrint, setAllowPrint] = useState(true);
  const [allowCopy, setAllowCopy] = useState(false);
  const [allowModify, setAllowModify] = useState(false);

  const [flatVector, setFlatVector] = useState(true);
  const [flatStrict, setFlatStrict] = useState(false);
  const [flatMeta, setFlatMeta] = useState(true);

  const [csignName, setCsignName] = useState('Antigravity Authority');
  const [csignLocation, setCsignLocation] = useState('Việt Nam');
  const [csignReason, setCsignReason] = useState('Phê duyệt & Xác thực tài liệu');
  const [pfxFile, setPfxFile] = useState<SelectedFileInfo | null>(null);
  const [pfxPassword, setPfxPassword] = useState('');

  const [verifyResult, setVerifyResult] = useState<Record<string, unknown> | null>(null);

  const [pdfaPart, setPdfaPart] = useState(2);
  const [pdfaConf, setPdfaConf] = useState('B');

  const toggleRedactPattern = (key: string) => {
    setRedactPatterns((prev) =>
      prev.includes(key) ? prev.filter((x) => x !== key) : [...prev, key],
    );
  };

  switch (activeTool) {
    case 'redact':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
            {[
              { key: 'cccd', label: 'Số CCCD / CMND (12 số)' },
              { key: 'phone', label: 'Số điện thoại VN' },
              { key: 'email', label: 'Địa chỉ Email' },
              { key: 'bank_card', label: 'Thẻ ngân hàng / STK' },
              { key: 'salary', label: 'Mức lương / Số tiền' },
            ].map((opt) => (
              <label
                key={opt.key}
                className="flex items-center gap-2 rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-[12.5px] text-slate-700 dark:border-slate-800 dark:bg-slate-900 dark:text-slate-300"
              >
                <input
                  type="checkbox"
                  checked={redactPatterns.includes(opt.key)}
                  onChange={() => toggleRedactPattern(opt.key)}
                  className="rounded border-slate-300 text-red-600"
                />
                <span>{opt.label}</span>
              </label>
            ))}
          </div>
          <div>
            <label className="office-label">Từ khóa bổ sung (phân tách bằng dấu phẩy)</label>
            <input
              type="text"
              value={redactTerms}
              onChange={(e) => setRedactTerms(e.target.value)}
              placeholder="Ví dụ: Nguyễn Văn A, Mật khẩu, Số tài khoản..."
              className="office-input"
            />
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf || (redactPatterns.length === 0 && !redactTerms.trim())}
            onClick={() =>
              void runPdfTool(
                'redact',
                {
                  patterns: redactPatterns,
                  custom_terms: redactTerms
                    .split(',')
                    .map((s) => s.trim())
                    .filter(Boolean),
                },
                'Che đen vĩnh viễn PII (True Redaction)',
              )
            }
            className="w-full"
          >
            Xóa byte dữ liệu &amp; Bôi đen vĩnh viễn
          </Button>
        </div>
      );

    case 'protect':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <label className="office-label">Mật khẩu mở tệp</label>
              <input
                type="password"
                value={userPwd}
                onChange={(e) => setUserPwd(e.target.value)}
                placeholder="Yêu cầu nhập để đọc..."
                className="office-input"
              />
            </div>
            <div>
              <label className="office-label">Mật khẩu chủ sở hữu</label>
              <input
                type="password"
                value={ownerPwd}
                onChange={(e) => setOwnerPwd(e.target.value)}
                placeholder="Khóa quyền in/copy..."
                className="office-input"
              />
            </div>
          </div>
          <div className="flex flex-wrap gap-3 text-[12.5px] text-slate-700 dark:text-slate-300">
            <label className="flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={allowPrint}
                onChange={(e) => setAllowPrint(e.target.checked)}
              />
              <span>Cho phép in</span>
            </label>
            <label className="flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={allowCopy}
                onChange={(e) => setAllowCopy(e.target.checked)}
              />
              <span>Cho phép sao chép chữ</span>
            </label>
            <label className="flex items-center gap-1.5">
              <input
                type="checkbox"
                checked={allowModify}
                onChange={(e) => setAllowModify(e.target.checked)}
              />
              <span>Cho phép chỉnh sửa</span>
            </label>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf || (!userPwd && !ownerPwd)}
            onClick={() =>
              void runPdfTool(
                'protect',
                {
                  user_pwd: userPwd,
                  owner_pwd: ownerPwd,
                  allow_print: allowPrint,
                  allow_copy: allowCopy,
                  allow_modify: allowModify,
                },
                'Mã hóa AES-256 PDF',
              )
            }
            className="w-full"
          >
            Khóa mật khẩu AES-256
          </Button>
        </div>
      );

    case 'flatten':
      return (
        <div className="space-y-3">
          <div className="space-y-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <label className="flex items-center gap-2">
              <input
                type="checkbox"
                checked={flatVector}
                onChange={(e) => setFlatVector(e.target.checked)}
              />
              <span>Làm phẳng chữ ký, ghi chú &amp; form vector (Flatten Vector)</span>
            </label>
            <label className="flex items-center gap-2">
              <input
                type="checkbox"
                checked={flatMeta}
                onChange={(e) => setFlatMeta(e.target.checked)}
              />
              <span>Xóa sạch XMP Metadata, tác giả &amp; lịch sử phần mềm</span>
            </label>
            <label className="flex items-center gap-2 text-amber-700 dark:text-amber-300">
              <input
                type="checkbox"
                checked={flatStrict}
                onChange={(e) => setFlatStrict(e.target.checked)}
              />
              <span>Chế độ Strict Raster (Chuyển toàn trang thành ảnh chống copy 100%)</span>
            </label>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfTool(
                'flatten',
                { flatten_vector: flatVector, strict_raster: flatStrict, sanitize_metadata: flatMeta },
                'Làm phẳng & Xóa dấu vết PDF',
              )
            }
            className="w-full"
          >
            Làm phẳng &amp; Làm sạch PDF
          </Button>
        </div>
      );

    case 'crypto_sign':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
            <div>
              <label className="office-label">Tên chủ thể ký</label>
              <input
                type="text"
                value={csignName}
                onChange={(e) => setCsignName(e.target.value)}
                className="office-input"
              />
            </div>
            <div>
              <label className="office-label">Địa điểm ký</label>
              <input
                type="text"
                value={csignLocation}
                onChange={(e) => setCsignLocation(e.target.value)}
                className="office-input"
              />
            </div>
          </div>
          <div>
            <label className="office-label">Lý do ký số</label>
            <input
              type="text"
              value={csignReason}
              onChange={(e) => setCsignReason(e.target.value)}
              className="office-input"
            />
          </div>
          <CollapsibleSection title="Chứng thư số cá nhân (.pfx / .p12) - Không bắt buộc">
            <div className="space-y-2">
              <FileDropZone
                label="Tải chứng thư số (.pfx, .p12)"
                accept=".pfx,.p12"
                selectedFile={pfxFile}
                onFileSelected={setPfxFile}
                onClear={() => setPfxFile(null)}
                sourceLabel="Chứng thư PFX"
              />
              {pfxFile ? (
                <input
                  type="password"
                  value={pfxPassword}
                  onChange={(e) => setPfxPassword(e.target.value)}
                  placeholder="Mật khẩu mở file .pfx..."
                  className="office-input"
                />
              ) : null}
            </div>
          </CollapsibleSection>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfEndpoint(
                '/api/pdf/crypto-sign',
                {
                  signer_name: csignName.trim() || 'Antigravity Authority',
                  location: csignLocation.trim() || 'Việt Nam',
                  reason: csignReason.trim() || 'Xác thực văn bản',
                  pfx_path: pfxFile?.filePath || null,
                  pfx_password: pfxPassword || null,
                },
                'Ký số mật mã PKCS#7 / PAdES',
              )
            }
            className="w-full"
          >
            Ký số niêm phong PAdES
          </Button>
        </div>
      );

    case 'verify_sign':
      return (
        <div className="space-y-3">
          <p className="text-[12.5px] leading-relaxed text-slate-600 dark:text-slate-300">
            Kiểm tra cấu trúc từ điển chữ ký mật mã PKCS#7 / PAdES (<code>/Type /Sig</code>), tính toàn vẹn ByteRange và mã băm SHA-256 của tài liệu PDF.
          </p>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={async () => {
              if (!primaryPdf) return;
              setRunning(true);
              setVerifyResult(null);
              try {
                const res = await apiPost<Record<string, unknown>>('/api/pdf/verify-sign', {
                  file_path: primaryPdf.filePath,
                });
                setVerifyResult(res);
                toast.success(
                  res.is_signed ? 'Đã kiểm tra chữ ký số PDF' : 'Tệp PDF chưa có chữ ký mật mã',
                );
              } catch (err) {
                toast.error(
                  'Lỗi kiểm chứng chữ ký số',
                  err instanceof Error ? err.message : String(err),
                );
              } finally {
                setRunning(false);
              }
            }}
            className="w-full"
          >
            Kiểm chứng chữ ký số PDF
          </Button>
          {verifyResult ? (
            <div className="space-y-1.5 rounded-xl border border-slate-200 bg-white p-3 text-xs dark:border-slate-700 dark:bg-slate-900">
              <div className="flex items-center justify-between">
                <span className="font-semibold">Trạng thái niêm phong:</span>
                <Badge
                  tone={verifyResult.is_signed && verifyResult.integrity_ok !== false ? 'green' : 'amber'}
                >
                  {verifyResult.is_signed ? 'ĐÃ KÝ SỐ (/Type /Sig)' : 'CHƯA KÝ SỐ'}
                </Badge>
              </div>
              {verifyResult.signer_name ? (
                <div>
                  Người ký: <strong>{String(verifyResult.signer_name)}</strong>
                </div>
              ) : null}
              {verifyResult.reason ? <div>Lý do: {String(verifyResult.reason)}</div> : null}
              {verifyResult.subfilter ? (
                <div>
                  Chuẩn ký: <code className="font-mono text-[11px]">{String(verifyResult.subfilter)}</code>
                </div>
              ) : null}
              {verifyResult.sha256 ? (
                <div className="truncate font-mono text-[10px] text-slate-500">
                  SHA-256: {String(verifyResult.sha256)}
                </div>
              ) : null}
            </div>
          ) : null}
        </div>
      );

    case 'pdfa':
      return (
        <div className="space-y-3">
          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="office-label">Tiêu chuẩn ISO</label>
              <select
                value={pdfaPart}
                onChange={(e) => setPdfaPart(Number(e.target.value))}
                className="office-select"
              >
                <option value={2}>PDF/A-2 (Khuyến nghị)</option>
                <option value={1}>PDF/A-1 (Lưu trữ cổ điển)</option>
                <option value={3}>PDF/A-3 (Cho phép nhúng tệp đính kèm)</option>
              </select>
            </div>
            <div>
              <label className="office-label">Mức tuân thủ</label>
              <select
                value={pdfaConf}
                onChange={(e) => setPdfaConf(e.target.value)}
                className="office-select"
              >
                <option value="B">Level B (Basic Visual Preservation)</option>
                <option value="A">Level A (Accessible Structure)</option>
              </select>
            </div>
          </div>
          <Button
            variant="primary"
            accent="pdf"
            loading={running}
            disabled={!primaryPdf}
            onClick={() =>
              void runPdfEndpoint(
                '/api/pdf/pdfa',
                { part: pdfaPart, conformance: pdfaConf },
                `Chuẩn hóa lưu trữ ISO PDF/A-${pdfaPart}${pdfaConf.toLowerCase()}`,
              )
            }
            className="w-full"
          >
            Chuyển đổi chuẩn lưu trữ PDF/A
          </Button>
        </div>
      );

    default:
      return null;
  }
}
