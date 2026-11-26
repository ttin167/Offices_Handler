import { useEffect, useState } from 'react';
import { CheckCircle2, ShieldAlert, ShieldCheck, Sparkles } from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
  Badge,
  Button,
  CollapsibleSection,
  EmptyState,
  FileDropZone,
  ResultPreviewCard,
  Tabs,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../../components/ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import { apiPost, buildDownloadUrl, buildPreviewUrl } from '../../services/api';
import type { SessionFile } from '../../types/workspace';

interface QaIssue {
  code?: string;
  severity?: string;
  category?: string;
  message?: string;
  description?: string;
  location?: string;
}

interface QaAuditResponse {
  success: boolean;
  target_file: string;
  format: string;
  elapsed: number;
  total_issues: number;
  critical_count: number;
  warning_count: number;
  passed: boolean;
  issues: QaIssue[];
  repaired: boolean;
  repair_actions: string[];
  repaired_file?: string;
  download_url?: string;
}

interface SecurityFinding {
  id: string;
  title: string;
  severity: string;
  invariant_code: string;
  attack_class: string;
  location: string;
  evidence: string;
  fix_proposal: string;
}

interface SecurityReportResponse {
  success: boolean;
  report?: {
    target: string;
    is_clean: boolean;
    critical_count: number;
    warning_count: number;
    info_count: number;
    findings: {
      confirmed: SecurityFinding[];
      needs_validation: SecurityFinding[];
      rejected: SecurityFinding[];
    };
  };
}

interface SanitizeResponse {
  success: boolean;
  sanitized_file: string;
  download_url: string;
  actions_taken?: string[];
}

export function QaSecurityPage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [mode, setMode] = useState<'qa' | 'security' | 'clean_send'>('qa');
  const [targetFile, setTargetFile] = useState<SelectedFileInfo | null>(null);

  // Clean Before Send flags
  const [cbsRedactPii, setCbsRedactPii] = useState(false);
  const [cbsPasteValues, setCbsPasteValues] = useState(false);
  const [cbsStripNotes, setCbsStripNotes] = useState(true);
  const [cbsCompressPptx, setCbsCompressPptx] = useState(false);
  const [cbsPdfa, setCbsPdfa] = useState(false);
  const [cbsActions, setCbsActions] = useState<string[]>([]);

  // QA flags
  const [qaRepair, setQaRepair] = useState(true);
  const [qaIncludeSec, setQaIncludeSec] = useState(true);
  const [qaRedactPii, setQaRedactPii] = useState(false);

  // Sanitize flags
  const [secDeepCdr, setSecDeepCdr] = useState(true);
  const [secDefuse, setSecDefuse] = useState(true);
  const [secStripMeta, setSecStripMeta] = useState(true);
  const [secUnhide, setSecUnhide] = useState(true);
  const [secRedactPii, setSecRedactPii] = useState(false);

  const [running, setRunning] = useState(false);
  const [qaResult, setQaResult] = useState<QaAuditResponse | null>(null);
  const [secReport, setSecReport] = useState<SecurityReportResponse['report'] | null>(null);
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (hf) {
      setTargetFile(sessionFileToSelected(hf));
    }
  }, [consumeHandoffFile]);

  const handleRunQa = async () => {
    if (!targetFile) {
      toast.warning('Chưa chọn tệp tài liệu');
      return;
    }
    setRunning(true);
    setSecReport(null);
    setOutputSession(null);
    try {
      const res = await apiPost<QaAuditResponse>('/api/qa/audit', {
        file_path: targetFile.filePath,
        repair: qaRepair,
        security: qaIncludeSec,
        deep_cdr: true,
        redact_pii: qaRedactPii,
      });
      setQaResult(res);
      if (res.repaired && res.repaired_file) {
        const sf = addSessionFile({
          filePath: res.repaired_file,
          filename: res.repaired_file,
          previewUrl: buildPreviewUrl(res.repaired_file),
          downloadUrl: res.download_url || buildDownloadUrl(res.repaired_file),
          sourceLabel: 'QA Tự sửa OpenXML',
        });
        setOutputSession(sf);
      }
      toast.success(
        res.passed ? 'Kiểm định QA Đạt chuẩn' : `Tìm thấy ${res.total_issues} cảnh báo OpenXML`,
        res.repaired ? 'Đã xuất bản đã sửa lỗi' : undefined,
      );
    } catch (err) {
      toast.error('Lỗi kiểm định QA', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleScanSecurity = async () => {
    if (!targetFile) {
      toast.warning('Chưa chọn tệp tài liệu');
      return;
    }
    setRunning(true);
    setQaResult(null);
    setOutputSession(null);
    try {
      const res = await apiPost<SecurityReportResponse>('/api/security/scan', {
        file_path: targetFile.filePath,
      });
      setSecReport(res.report || null);
      if (res.report?.is_clean) {
        toast.success('Tệp an toàn — Không phát hiện mối nguy hại');
      } else {
        toast.warning(
          `Phát hiện ${res.report?.critical_count ?? 0} lỗ hổng nghiêm trọng & ${res.report?.warning_count ?? 0} cảnh báo`,
        );
      }
    } catch (err) {
      toast.error('Lỗi quét bảo mật', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleSanitizeSecurity = async () => {
    if (!targetFile) {
      toast.warning('Chưa chọn tệp tài liệu');
      return;
    }
    setRunning(true);
    setQaResult(null);
    try {
      const res = await apiPost<SanitizeResponse>('/api/security/sanitize', {
        file_path: targetFile.filePath,
        deep_cdr: secDeepCdr,
        defuse_formulas: secDefuse,
        strip_metadata: secStripMeta,
        unhide_sheets: secUnhide,
        redact_pii: secRedactPii,
      });
      const sf = addSessionFile({
        filePath: res.sanitized_file,
        filename: res.sanitized_file,
        previewUrl: buildPreviewUrl(res.sanitized_file),
        downloadUrl: res.download_url || buildDownloadUrl(res.sanitized_file),
        sourceLabel: 'Deep CDR Tẩy rửa sạch',
      });
      setOutputSession(sf);
      toast.success('Đã tẩy rửa sạch tài liệu (Deep CDR)', res.sanitized_file);
    } catch (err) {
      toast.error('Lỗi tẩy rửa bảo mật', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleCleanBeforeSend = async () => {
    if (!targetFile) {
      toast.warning('Chưa chọn tệp tài liệu');
      return;
    }
    setRunning(true);
    setQaResult(null);
    setSecReport(null);
    setCbsActions([]);
    try {
      const res = await apiPost<SanitizeResponse & { filename?: string }>('/api/security/clean-before-send', {
        file_path: targetFile.filePath,
        redact_pii: cbsRedactPii,
        paste_excel_values: cbsPasteValues,
        strip_pptx_notes: cbsStripNotes,
        compress_pptx: cbsCompressPptx,
        convert_pdfa: cbsPdfa,
      });
      const outName = res.filename || res.sanitized_file;
      const sf = addSessionFile({
        filePath: outName,
        filename: outName,
        previewUrl: buildPreviewUrl(outName),
        downloadUrl: res.download_url || buildDownloadUrl(outName),
        sourceLabel: 'Clean Before Send',
      });
      setOutputSession(sf);
      setCbsActions(res.actions_taken || []);
      toast.success('Đã chốt sạch tài liệu trước khi gửi ngoài', outName);
    } catch (err) {
      toast.error('Lỗi Clean Before Send', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const leftPanel = (
    <div className="space-y-4">
      <FileDropZone
        label="Tài liệu cần kiểm định hoặc rà soát bảo mật (.docx, .xlsx, .pptx, .pdf, .csv)"
        accept=".docx,.docm,.xlsx,.xlsm,.pptx,.pptm,.pdf,.csv,.drawio,.svg"
        selectedFile={targetFile}
        onFileSelected={(f) => {
          setTargetFile(f);
          setQaResult(null);
          setSecReport(null);
          setCbsActions([]);
          setOutputSession(null);
        }}
        onClear={() => setTargetFile(null)}
        sourceLabel="QA & Bảo mật"
      />

      <Tabs
        activeId={mode}
        onChange={(id) => setMode(id as 'qa' | 'security' | 'clean_send')}
        className="w-full"
        options={[
          { id: 'qa', label: 'Kiểm định 13 Cổng QA', icon: <CheckCircle2 className="h-3.5 w-3.5" /> },
          { id: 'security', label: 'Quét Macro & Deep CDR', icon: <ShieldCheck className="h-3.5 w-3.5" /> },
          { id: 'clean_send', label: 'Clean Before Send', icon: <Sparkles className="h-3.5 w-3.5" /> },
        ]}
      />

      {mode === 'qa' ? (
        <div className="space-y-3 rounded-xl border border-slate-200 bg-slate-50/60 p-3.5 dark:border-slate-800 dark:bg-slate-950/50">
          <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
            <input type="checkbox" checked={qaRepair} onChange={(e) => setQaRepair(e.target.checked)} />
            <span>Tự động sửa lỗi OpenXML (tràn bảng Word, ngắt trang, ID số) & tạo bản sạch</span>
          </label>
          <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
            <input type="checkbox" checked={qaIncludeSec} onChange={(e) => setQaIncludeSec(e.target.checked)} />
            <span>Kèm rà soát bảo mật Gate 13 (Macro / Formula Injection / OLE)</span>
          </label>
          <CollapsibleSection title="Tùy chọn nâng cao">
            <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
              <input type="checkbox" checked={qaRedactPii} onChange={(e) => setQaRedactPii(e.target.checked)} />
              <span>Ẩn thông tin nhạy cảm PII (CCCD, SĐT, Email) khi sửa lỗi</span>
            </label>
          </CollapsibleSection>
          <Button
            variant="primary"
            loading={running}
            disabled={!targetFile}
            icon={<CheckCircle2 className="h-4 w-4" />}
            onClick={handleRunQa}
            className="w-full bg-indigo-600 hover:bg-indigo-700"
          >
            Chạy Kiểm định 13 Cổng QA
          </Button>
        </div>
      ) : mode === 'clean_send' ? (
        <div className="space-y-3 rounded-xl border border-indigo-200 bg-indigo-50/40 p-3.5 text-xs dark:border-indigo-900/60 dark:bg-indigo-950/20">
          <p className="text-slate-700 dark:text-slate-300">
            Tự động chốt sạch tài liệu theo đúng định dạng trước khi gửi đối tác: <strong>Word</strong> (Accept Track Changes + Xóa Comments + Deep CDR), <strong>Excel</strong> (Xóa Comments + Unhide + Deep CDR), <strong>PDF</strong> (Flatten + Scrub Metadata), <strong>PPTX</strong> (Xóa Metadata &amp; Notes).
          </p>
          <div className="space-y-2 text-slate-700 dark:text-slate-300">
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={cbsRedactPii} onChange={(e) => setCbsRedactPii(e.target.checked)} />
              <span>Ẩn thông tin nhạy cảm PII (CCCD, SĐT, STK, Email)</span>
            </label>
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={cbsPasteValues} onChange={(e) => setCbsPasteValues(e.target.checked)} />
              <span>Excel: Chuyển toàn bộ công thức thành Giá trị tĩnh (Paste Values)</span>
            </label>
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={cbsStripNotes} onChange={(e) => setCbsStripNotes(e.target.checked)} />
              <span>PowerPoint: Xóa sạch ghi chú diễn giả (Speaker Notes)</span>
            </label>
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={cbsCompressPptx} onChange={(e) => setCbsCompressPptx(e.target.checked)} />
              <span>PowerPoint: Nén ảnh nhúng giảm dung lượng gửi email</span>
            </label>
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={cbsPdfa} onChange={(e) => setCbsPdfa(e.target.checked)} />
              <span>PDF: Nâng cấp lưu trữ dài hạn ISO PDF/A-2b</span>
            </label>
          </div>
          <Button
            variant="primary"
            loading={running}
            disabled={!targetFile}
            icon={<Sparkles className="h-4 w-4" />}
            onClick={handleCleanBeforeSend}
            className="w-full bg-indigo-600 hover:bg-indigo-700"
          >
            Chốt sạch 1-Click trước khi gửi (Clean Before Send)
          </Button>
          {cbsActions.length > 0 ? (
            <ul className="space-y-1 rounded-lg border border-emerald-200 bg-white p-2.5 text-[11px] text-emerald-800 dark:border-emerald-900/50 dark:bg-slate-900 dark:text-emerald-300">
              {cbsActions.map((act, idx) => (
                <li key={idx}>• {act}</li>
              ))}
            </ul>
          ) : null}
        </div>
      ) : (
        <div className="space-y-3 rounded-xl border border-slate-200 bg-slate-50/60 p-3.5 dark:border-slate-800 dark:bg-slate-950/50">
          <div className="space-y-2 text-xs text-slate-700 dark:text-slate-300">
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={secDeepCdr} onChange={(e) => setSecDeepCdr(e.target.checked)} />
              <span>Deep CDR: Gỡ bỏ hoàn toàn VBA Macro (vbaProject.bin) & OLE nhúng (.exe/.ps1)</span>
            </label>
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={secDefuse} onChange={(e) => setSecDefuse(e.target.checked)} />
              <span>Vô hiệu hóa DDE & Công thức CSV/Excel nguy hiểm</span>
            </label>
            <label className="flex items-center gap-2">
              <input type="checkbox" checked={secStripMeta} onChange={(e) => setSecStripMeta(e.target.checked)} />
              <span>Xóa Metadata ẩn (tên tác giả, máy nội bộ, revision history)</span>
            </label>
          </div>
          <CollapsibleSection title="Tùy chọn nâng cao">
            <div className="space-y-2 text-xs text-slate-700 dark:text-slate-300">
              <label className="flex items-center gap-2">
                <input type="checkbox" checked={secUnhide} onChange={(e) => setSecUnhide(e.target.checked)} />
                <span>Phát hiện và hiển thị các sheet Excel bị giấu kỹ (`veryHidden`)</span>
              </label>
              <label className="flex items-center gap-2">
                <input type="checkbox" checked={secRedactPii} onChange={(e) => setSecRedactPii(e.target.checked)} />
                <span>Che dấu thông tin cá nhân PII (CCCD, SĐT VN)</span>
              </label>
            </div>
          </CollapsibleSection>
          <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
            <Button
              variant="outline"
              loading={running}
              disabled={!targetFile}
              icon={<ShieldAlert className="h-4 w-4" />}
              onClick={handleScanSecurity}
            >
              Chỉ quét rủi ro
            </Button>
            <Button
              variant="primary"
              loading={running}
              disabled={!targetFile}
              icon={<Sparkles className="h-4 w-4" />}
              onClick={handleSanitizeSecurity}
              className="bg-indigo-600 hover:bg-indigo-700"
            >
              Tẩy rửa Sạch (Deep CDR)
            </Button>
          </div>
        </div>
      )}
    </div>
  );

  const rightPanel = (
    <div className="space-y-4">
      {outputSession ? (
        <ResultPreviewCard
          title="Đã xuất bản tài liệu Sạch & An toàn"
          outputFile={outputSession}
          summaryItems={
            qaResult?.repair_actions?.length
              ? [{ label: 'Hành động đã sửa', value: `${qaResult.repair_actions.length} mục` }]
              : [{ label: 'Trạng thái', value: 'Sẵn sàng lưu hành' }]
          }
        />
      ) : null}

      {qaResult ? (
        <div className="space-y-3 rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">
              Báo cáo Kiểm định QA ({qaResult.target_file})
            </h4>
            <Badge tone={qaResult.passed ? 'green' : 'red'}>
              {qaResult.passed ? 'ĐẠT CHUẨN OPENXML' : `${qaResult.critical_count} Lỗi nghiêm trọng`}
            </Badge>
          </div>
          <div className="grid grid-cols-3 gap-2 text-center text-xs">
            <div className="rounded-lg bg-slate-50 p-2 dark:bg-slate-950">
              <div className="text-[11px] text-slate-500">Nghiêm trọng</div>
              <div className="font-bold text-red-600">{qaResult.critical_count}</div>
            </div>
            <div className="rounded-lg bg-slate-50 p-2 dark:bg-slate-950">
              <div className="text-[11px] text-slate-500">Cảnh báo</div>
              <div className="font-bold text-amber-600">{qaResult.warning_count}</div>
            </div>
            <div className="rounded-lg bg-slate-50 p-2 dark:bg-slate-950">
              <div className="text-[11px] text-slate-500">Thời gian</div>
              <div className="font-bold text-slate-800 dark:text-slate-200">{qaResult.elapsed}s</div>
            </div>
          </div>
          {qaResult.issues.length > 0 ? (
            <ul className="max-h-72 space-y-1.5 overflow-y-auto text-xs">
              {qaResult.issues.map((issue, i) => (
                <li
                  key={i}
                  className="rounded-lg border border-slate-100 bg-slate-50/70 px-3 py-2 dark:border-slate-800 dark:bg-slate-950/60"
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold text-slate-800 dark:text-slate-200">
                      {issue.code || issue.category || 'ISSUE'}
                    </span>
                    <Badge tone={issue.severity?.toUpperCase() === 'CRITICAL' ? 'red' : 'amber'}>
                      {issue.severity || 'INFO'}
                    </Badge>
                  </div>
                  <p className="mt-1 text-slate-600 dark:text-slate-400">{issue.message || issue.description}</p>
                </li>
              ))}
            </ul>
          ) : (
            <p className="text-xs text-emerald-700 dark:text-emerald-400">
              Không phát hiện sai lệch cấu trúc OpenXML nào.
            </p>
          )}
        </div>
      ) : null}

      {secReport ? (
        <div className="space-y-3 rounded-xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900">
          <div className="flex items-center justify-between">
            <h4 className="text-sm font-semibold text-slate-900 dark:text-slate-100">Kết quả Quét An Toàn Bảo Mật</h4>
            <Badge tone={secReport.is_clean ? 'green' : 'red'}>
              {secReport.is_clean ? 'AN TOÀN' : `${secReport.critical_count} RỦI RO`}
            </Badge>
          </div>
          {secReport.findings.confirmed.length === 0 && secReport.findings.needs_validation.length === 0 ? (
            <p className="text-xs text-emerald-700 dark:text-emerald-400">
              Tệp không chứa Macro VBA nguy hiểm, đối tượng OLE hay liên kết độc hại.
            </p>
          ) : (
            <ul className="max-h-72 space-y-2 overflow-y-auto text-xs">
              {[...secReport.findings.confirmed, ...secReport.findings.needs_validation].map((f) => (
                <li
                  key={f.id}
                  className="rounded-lg border border-red-200 bg-red-50/40 p-2.5 dark:border-red-900/50 dark:bg-red-950/20"
                >
                  <div className="flex items-center justify-between">
                    <span className="font-semibold text-red-900 dark:text-red-200">
                      [{f.invariant_code}] {f.title}
                    </span>
                    <Badge tone="red">{f.severity}</Badge>
                  </div>
                  <div className="mt-1 text-[11px] text-slate-600 dark:text-slate-400">
                    Vị trí: <code>{f.location}</code> — Khuyến nghị: {f.fix_proposal}
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>
      ) : null}

      {!qaResult && !secReport && !outputSession ? (
        <EmptyState
          icon={<ShieldCheck className="h-6 w-6" />}
          title="Sẵn sàng kiểm định chất lượng & bảo mật"
          description="Nạp tệp bất kỳ bên trái để chạy Kiểm định 13 cổng QA hoặc Quét/Tẩy rửa mã độc Deep CDR hoàn toàn Offline."
        />
      ) : null}
    </div>
  );

  const sourcePreview = targetFile
    ? {
        filePath: targetFile.filePath,
        filename: targetFile.filename,
        ext: targetFile.ext,
        previewUrl: targetFile.previewUrl,
        downloadUrl: targetFile.downloadUrl,
      }
    : null;

  const activePreview = outputSession
    ? {
        filePath: outputSession.filePath,
        filename: outputSession.filename,
        ext: outputSession.ext,
        previewUrl: outputSession.previewUrl,
        downloadUrl: outputSession.downloadUrl,
      }
    : sourcePreview;

  return (
    <SplitWorkspace
      title="QA 13 Cổng, Deep CDR & Clean Before Send"
      subtitle="Chốt sạch 1-Click trước khi gửi đối tác, rà soát OpenXML 13 cổng và gỡ Macro VBA/OLE độc hại hoàn toàn Offline."
      badgeText="Security & QA"
      accent="studio"
      leftPanel={leftPanel}
      resultPanel={rightPanel}
      previewTarget={activePreview || undefined}
      compareSourceTarget={sourcePreview}
      rightHeaderExtra={<Badge tone="indigo">ERR_SEC_001–007</Badge>}
    />
  );
}
