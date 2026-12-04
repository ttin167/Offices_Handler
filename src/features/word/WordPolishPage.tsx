import { useEffect, useState } from 'react';
import { Sparkles } from 'lucide-react';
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
import { apiGet, apiPost, buildDownloadUrl, buildPreviewUrl } from '../../services/api';
import type { SessionFile } from '../../types/workspace';

interface PolishResponse {
  success: boolean;
  filename: string;
  download_url: string;
  output_path?: string;
  stats?: Record<string, unknown>;
  writing_style_report?: {
    style_name?: string;
    edits_count?: number;
    suitability_score?: number;
  };
}

interface QuickStyleResponse {
  success: boolean;
  style_name?: string;
  suitability_score?: number;
  refined_text?: string;
  changes_count?: number;
  findings?: Array<{ matched_text: string; suggestion: string; message: string }>;
  recommendations?: string[];
  analysis_after?: { suitability_score?: number };
}

export function WordPolishPage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [inputFile, setInputFile] = useState<SelectedFileInfo | null>(null);
  const [preset, setPreset] = useState('nd30');
  const [writingStyle, setWritingStyle] = useState('');
  const [writingStyleMode, setWritingStyleMode] = useState<'safe' | 'strict'>('safe');
  const [addPageNumbers, setAddPageNumbers] = useState(true);
  const [sanitizeTypography, setSanitizeTypography] = useState(true);
  const [fixTables, setFixTables] = useState(true);
  const [normalizeCaptions, setNormalizeCaptions] = useState(false);
  const [normalizeExistingRuns, setNormalizeExistingRuns] = useState(true);

  const [sampleText, setSampleText] = useState('');
  const [sampleStyle, setSampleStyle] = useState('hanh_chinh');
  const [sampleResult, setSampleResult] = useState<QuickStyleResponse | null>(null);
  const [sampleLoading, setSampleLoading] = useState(false);
  const [useAiRewrite, setUseAiRewrite] = useState(false);
  const [phraseTemplates, setPhraseTemplates] = useState<
    Record<string, Record<string, { title?: string; opening?: string; basis?: string; transition?: string; closing?: string }>>
  >({});
  const [selectedDocType, setSelectedDocType] = useState('');

  const [includeAdminHeader, setIncludeAdminHeader] = useState(false);
  const [agencyParent, setAgencyParent] = useState('UBND TỈNH / CƠ QUAN CHỦ QUẢN');
  const [agencyName, setAgencyName] = useState('VĂN PHÒNG / PHÒNG HÀNH CHÍNH');
  const [documentNo, setDocumentNo] = useState('Số: 01/CV-VP');
  const [locationDate, setLocationDate] = useState('Hà Nội, ngày 14 tháng 11 năm 2026');

  // v5.1.0 NĐ30 Footer, Hide Page 1 & Clean Revisions
  const [hideFirstPageNumber, setHideFirstPageNumber] = useState(true);
  const [cleanRevisionsComments, setCleanRevisionsComments] = useState(false);
  const [includeAdminFooter, setIncludeAdminFooter] = useState(false);
  const [footerRecipients, setFooterRecipients] = useState('Như trên;\nLưu: VT, HC.');
  const [footerAuthority, setFooterAuthority] = useState('KT. GIÁM ĐỐC');
  const [footerTitle, setFooterTitle] = useState('PHÓ GIÁM ĐỐC');
  const [footerSignerName, setFooterSignerName] = useState('');

  const [running, setRunning] = useState(false);
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [lastStyleReport, setLastStyleReport] = useState<PolishResponse['writing_style_report'] | null>(null);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (hf && hf.ext.toLowerCase() === 'docx') {
      setInputFile(sessionFileToSelected(hf));
    }
  }, [consumeHandoffFile]);

  useEffect(() => {
    let active = true;
    apiGet<{
      success?: boolean;
      phrase_templates?: Record<
        string,
        Record<string, { title?: string; opening?: string; basis?: string; transition?: string; closing?: string }>
      >;
    }>('/api/docx/writing-styles')
      .then((res) => {
        if (!active || !res.phrase_templates) return;
        setPhraseTemplates(res.phrase_templates);
      })
      .catch(() => {
        // Non-fatal offline fallback
      });
    return () => {
      active = false;
    };
  }, []);

  const handleRun = async () => {
    if (!inputFile) {
      toast.warning('Chưa chọn tệp Word', 'Vui lòng tải lên tệp .docx để chuẩn hóa.');
      return;
    }
    setRunning(true);
    try {
      const payload: Record<string, unknown> = {
        file_path: inputFile.filePath,
        preset,
        add_page_numbers: addPageNumbers,
        sanitize_typography: sanitizeTypography,
        fix_tables: fixTables,
        normalize_captions: normalizeCaptions,
        normalize_existing_runs: normalizeExistingRuns,
        hide_first_page_number: hideFirstPageNumber,
        clean_revisions_comments: cleanRevisionsComments,
      };
      if (writingStyle) {
        payload.writing_style = writingStyle;
        payload.writing_style_mode = writingStyleMode;
      }
      if (includeAdminHeader) {
        payload.admin_header = {
          agency_parent: agencyParent,
          agency_name: agencyName,
          document_no: documentNo,
          location_date: locationDate,
        };
      }
      if (includeAdminFooter) {
        payload.admin_footer = {
          recipients: footerRecipients,
          signer_authority: footerAuthority,
          signer_title: footerTitle,
          signer_name: footerSignerName,
        };
      }
      const res = await apiPost<PolishResponse>('/api/docx/polish', payload);
      setLastStyleReport(res.writing_style_report ?? null);
      const outPath = res.output_path || res.filename;
      const sf = addSessionFile({
        filePath: outPath,
        filename: res.filename,
        previewUrl: buildPreviewUrl(res.filename),
        downloadUrl: res.download_url || buildDownloadUrl(res.filename),
        sourceLabel: 'Chuẩn hóa Word',
      });
      setOutputSession(sf);
      toast.success('Chuẩn hóa Word hoàn tất', res.filename);
    } catch (err) {
      toast.error('Lỗi chuẩn hóa Word', err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleQuickStyle = async (action: 'analyze' | 'refine') => {
    if (!sampleText.trim()) {
      toast.warning('Chưa có văn bản', 'Vui lòng dán đoạn văn bản cần kiểm tra hoặc chuẩn hóa hành văn.');
      return;
    }
    setSampleLoading(true);
    try {
      const endpoint =
        action === 'analyze'
          ? '/api/docx/writing-style/analyze'
          : '/api/docx/writing-style/refine';
      const res = await apiPost<QuickStyleResponse>(endpoint, {
        text: sampleText,
        style_id: sampleStyle,
        mode: writingStyleMode,
        ...(action === 'refine' ? { use_ai: useAiRewrite } : {}),
      });
      setSampleResult(res);
      if (action === 'refine' && res.refined_text) {
        setSampleText(res.refined_text);
      }
    } catch (err) {
      toast.error('Lỗi xử lý văn phong', err instanceof Error ? err.message : String(err));
    } finally {
      setSampleLoading(false);
    }
  };

  const sourcePreviewTarget = inputFile
    ? {
        filePath: inputFile.filePath,
        filename: inputFile.filename,
        ext: 'docx',
        previewUrl: inputFile.previewUrl,
        downloadUrl: inputFile.downloadUrl,
      }
    : null;

  const previewTarget = outputSession
    ? {
        filePath: outputSession.filePath,
        filename: outputSession.filename,
        ext: 'docx',
        previewUrl: outputSession.previewUrl,
        downloadUrl: outputSession.downloadUrl,
      }
    : sourcePreviewTarget;

  return (
    <SplitWorkspace
      title="Chuẩn hóa Word theo Nghị định 30/2020"
      subtitle="Tự động căn lề chuẩn văn bản hành chính, ẩn số trang 1, chèn khối Nơi nhận/Ký tên & chốt sạch Track Changes."
      badgeText="Word Studio"
      accent="word"
      previewTarget={previewTarget}
      compareSourceTarget={sourcePreviewTarget}
      stickyFooter={
        <Button
          accent="word"
          loading={running}
          disabled={!inputFile}
          onClick={handleRun}
          icon={<Sparkles className="h-4 w-4" />}
          className="w-full"
        >
          Chuẩn hóa Văn bản Ngay
        </Button>
      }
      leftPanel={
        <div className="space-y-4">
          <FileDropZone
            label="1. Tài liệu Word nguồn (.docx)"
            accept=".docx"
            selectedFile={inputFile}
            onFileSelected={(f) => {
              setInputFile(f);
              setOutputSession(null);
            }}
            onClear={() => {
              setInputFile(null);
              setOutputSession(null);
            }}
            sourceLabel="Word Polish"
            hint="Chấp nhận tệp .docx"
          />

          <div className="space-y-1.5">
            <label className="text-xs font-medium text-slate-700 dark:text-slate-300">
              2. Bộ quy chuẩn trình bày
            </label>
            <select
              value={preset}
              onChange={(e) => setPreset(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
            >
              <option value="nd30">Nghị định 30/2020/NĐ-CP (Times New Roman 13pt, A4, số trang giữa trên)</option>
              <option value="modern_tech">Modern Tech (Calibri 11pt, A4, số trang dưới phải)</option>
              <option value="corporate_report">Báo cáo Doanh nghiệp (Calibri 11pt, lề cân đối A4)</option>
              <option value="executive_classic">Executive Classic (Times New Roman 12pt, bảng Navy, A4)</option>
              <option value="academic_thesis">Luận văn Học thuật (Times New Roman 13pt, giãn dòng 1.5, lề 35mm)</option>
            </select>
          </div>

          <div className="space-y-1.5">
            <label className="text-xs font-medium text-slate-700 dark:text-slate-300">
              3. Chuẩn hóa văn phong / hành văn (Tùy chọn)
            </label>
            <div className="grid grid-cols-1 gap-2 sm:grid-cols-3">
              <select
                value={writingStyle}
                onChange={(e) => setWritingStyle(e.target.value)}
                className="sm:col-span-2 rounded-lg border border-slate-200 bg-white px-3 py-2 text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
              >
                <option value="">Giữ nguyên câu chữ (Mặc định)</option>
                <option value="hanh_chinh">Hành chính Công vụ (NĐ 30/2020)</option>
                <option value="hoc_thuat">Học thuật &amp; Nghiên cứu</option>
                <option value="doanh_nghiep">Doanh nghiệp &amp; Điều hành (BLUF)</option>
                <option value="phap_ly">Pháp lý &amp; Hợp đồng</option>
                <option value="ky_thuat">Đặc tả Kỹ thuật (SRS / Docs)</option>
              </select>
              <select
                value={writingStyleMode}
                disabled={!writingStyle}
                onChange={(e) => setWritingStyleMode(e.target.value as 'safe' | 'strict')}
                className="rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs text-slate-800 disabled:opacity-50 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
              >
                <option value="safe">An toàn (Safe)</option>
                <option value="strict">Chặt chẽ (Strict)</option>
              </select>
            </div>
          </div>

          <div className="grid grid-cols-2 gap-2 pt-1 text-xs">
            <label className="flex items-center gap-2 rounded-lg border border-slate-200 px-3 py-2 dark:border-slate-800">
              <input
                type="checkbox"
                checked={addPageNumbers}
                onChange={(e) => setAddPageNumbers(e.target.checked)}
              />
              <span>Đánh số Trang X / Y</span>
            </label>
            <label className="flex items-center gap-2 rounded-lg border border-slate-200 px-3 py-2 dark:border-slate-800">
              <input
                type="checkbox"
                checked={hideFirstPageNumber}
                disabled={!addPageNumbers}
                onChange={(e) => setHideFirstPageNumber(e.target.checked)}
              />
              <span>Ẩn số trang ở Trang 1 (NĐ30)</span>
            </label>
            <label className="flex items-center gap-2 rounded-lg border border-slate-200 px-3 py-2 dark:border-slate-800">
              <input
                type="checkbox"
                checked={fixTables}
                onChange={(e) => setFixTables(e.target.checked)}
              />
              <span>Sửa bảng &amp; lặp Header</span>
            </label>
            <label className="flex items-center gap-2 rounded-lg border border-slate-200 px-3 py-2 dark:border-slate-800">
              <input
                type="checkbox"
                checked={cleanRevisionsComments}
                onChange={(e) => setCleanRevisionsComments(e.target.checked)}
              />
              <span>Accept Track Changes &amp; Xóa Comments</span>
            </label>
          </div>

          <CollapsibleSection title="Tùy chọn nâng cao (Chính tả & Quốc hiệu)">
            <div className="space-y-3 text-xs">
              <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                <label className="flex items-center gap-2">
                  <input
                    type="checkbox"
                    checked={sanitizeTypography}
                    onChange={(e) => setSanitizeTypography(e.target.checked)}
                  />
                  <span>Chuẩn hóa Unicode tiếng Việt</span>
                </label>
                <label className="flex items-center gap-2">
                  <input
                    type="checkbox"
                    checked={normalizeCaptions}
                    onChange={(e) => setNormalizeCaptions(e.target.checked)}
                  />
                  <span>Chuẩn hóa chú thích Hình/Bảng</span>
                </label>
                <label className="flex items-center gap-2 sm:col-span-2">
                  <input
                    type="checkbox"
                    checked={normalizeExistingRuns}
                    onChange={(e) => setNormalizeExistingRuns(e.target.checked)}
                  />
                  <span>Đồng bộ toàn bộ chữ thường về phông bộ chuẩn (giữ nguyên code Consolas &amp; ký hiệu)</span>
                </label>
              </div>

              <label className="flex items-center gap-2 font-medium text-blue-700 dark:text-blue-400">
                <input
                  type="checkbox"
                  checked={includeAdminHeader}
                  onChange={(e) => setIncludeAdminHeader(e.target.checked)}
                />
                <span>Chèn Quốc hiệu & Tiêu ngữ NĐ 30 ở đầu văn bản</span>
              </label>

              {includeAdminHeader ? (
                <div className="grid grid-cols-1 gap-2 rounded-lg border border-slate-200 bg-white p-2.5 dark:border-slate-700 dark:bg-slate-900">
                  <input
                    type="text"
                    value={agencyParent}
                    onChange={(e) => setAgencyParent(e.target.value)}
                    placeholder="Cơ quan chủ quản"
                    className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                  />
                  <input
                    type="text"
                    value={agencyName}
                    onChange={(e) => setAgencyName(e.target.value)}
                    placeholder="Cơ quan ban hành"
                    className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                  />
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={documentNo}
                      onChange={(e) => setDocumentNo(e.target.value)}
                      placeholder="Số: 01/CV"
                      className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                    />
                    <input
                      type="text"
                      value={locationDate}
                      onChange={(e) => setLocationDate(e.target.value)}
                      placeholder="Địa danh, ngày..."
                      className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                    />
                  </div>
                </div>
              ) : null}

              <label className="flex items-center gap-2 font-medium text-blue-700 dark:text-blue-400">
                <input
                  type="checkbox"
                  checked={includeAdminFooter}
                  onChange={(e) => setIncludeAdminFooter(e.target.checked)}
                />
                <span>Chèn Khối Nơi nhận &amp; Ký tên 2 cột chuẩn NĐ 30 ở cuối văn bản</span>
              </label>

              {includeAdminFooter ? (
                <div className="grid grid-cols-1 gap-2 rounded-lg border border-slate-200 bg-white p-2.5 dark:border-slate-700 dark:bg-slate-900">
                  <textarea
                    rows={2}
                    value={footerRecipients}
                    onChange={(e) => setFooterRecipients(e.target.value)}
                    placeholder="Nơi nhận (mỗi dòng 1 mục, VD: Như trên; Lưu: VT)"
                    className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                  />
                  <div className="grid grid-cols-2 gap-2">
                    <input
                      type="text"
                      value={footerAuthority}
                      onChange={(e) => setFooterAuthority(e.target.value)}
                      placeholder="Thẩm quyền (VD: TM. / KT.)"
                      className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                    />
                    <input
                      type="text"
                      value={footerTitle}
                      onChange={(e) => setFooterTitle(e.target.value)}
                      placeholder="Chức danh (VD: GIÁM ĐỐC)"
                      className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                    />
                  </div>
                  <input
                    type="text"
                    value={footerSignerName}
                    onChange={(e) => setFooterSignerName(e.target.value)}
                    placeholder="Họ và tên người ký (tùy chọn)"
                    className="rounded border border-slate-200 px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                  />
                </div>
              ) : null}
            </div>
          </CollapsibleSection>

          <CollapsibleSection title="Kiểm tra & Chuẩn hóa nhanh văn phong đoạn văn">
            <div className="space-y-2.5 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <select
                  value={sampleStyle}
                  onChange={(e) => {
                    setSampleStyle(e.target.value);
                    setSelectedDocType('');
                  }}
                  className="flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                >
                  <option value="hanh_chinh">Hành chính Công vụ (NĐ30)</option>
                  <option value="hoc_thuat">Học thuật &amp; Nghiên cứu</option>
                  <option value="doanh_nghiep">Doanh nghiệp &amp; Điều hành</option>
                  <option value="phap_ly">Pháp lý &amp; Hợp đồng</option>
                  <option value="ky_thuat">Đặc tả Kỹ thuật</option>
                </select>
                <Button
                  size="sm"
                  variant="secondary"
                  loading={sampleLoading}
                  onClick={() => handleQuickStyle('analyze')}
                >
                  Phân tích
                </Button>
                <Button
                  size="sm"
                  accent="word"
                  loading={sampleLoading}
                  onClick={() => handleQuickStyle('refine')}
                >
                  Chuẩn hóa
                </Button>
              </div>
              {Object.keys(phraseTemplates[sampleStyle] || {}).length > 0 ? (
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={selectedDocType}
                    onChange={(e) => setSelectedDocType(e.target.value)}
                    className="flex-1 rounded-lg border border-slate-200 bg-white px-2.5 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-800"
                  >
                    <option value="">-- Chọn mẫu câu hành văn chuẩn để chèn --</option>
                    {Object.entries(phraseTemplates[sampleStyle] || {}).map(([docKey, tpl]) => (
                      <option key={docKey} value={docKey}>
                        {tpl.title || docKey}
                      </option>
                    ))}
                  </select>
                  <Button
                    size="sm"
                    variant="outline"
                    disabled={!selectedDocType}
                    onClick={() => {
                      const tpl = phraseTemplates[sampleStyle]?.[selectedDocType];
                      if (!tpl) return;
                      const snippet = [tpl.opening, tpl.basis, tpl.transition, tpl.closing]
                        .filter(Boolean)
                        .join('\n\n');
                      setSampleText((prev) => (prev.trim() ? `${prev.trim()}\n\n${snippet}` : snippet));
                      toast.success('Đã chèn mẫu câu chuẩn', tpl.title || selectedDocType);
                    }}
                  >
                    Chèn mẫu câu
                  </Button>
                </div>
              ) : null}
              <label className="flex items-center gap-2 text-[11px] text-slate-600 dark:text-slate-400">
                <input
                  type="checkbox"
                  checked={useAiRewrite}
                  onChange={(e) => setUseAiRewrite(e.target.checked)}
                />
                <span>Dùng AI Cục bộ (Ollama) biên tập lại câu chữ khi Chuẩn hóa (tự dự phòng ngoại tuyến)</span>
              </label>
              <textarea
                rows={4}
                value={sampleText}
                onChange={(e) => setSampleText(e.target.value)}
                placeholder="Dán đoạn văn bản tiếng Việt để kiểm tra khẩu ngữ, viết tắt, độ dài câu hoặc chuẩn hóa hành văn..."
                className="w-full rounded-lg border border-slate-200 bg-white p-2.5 text-xs text-slate-800 focus:border-blue-500 focus:outline-none dark:border-slate-700 dark:bg-slate-800 dark:text-slate-100"
              />
              {sampleResult ? (
                <div className="rounded-lg border border-slate-200 bg-slate-50 p-2.5 text-[11px] dark:border-slate-700 dark:bg-slate-900">
                  <div className="font-medium text-slate-800 dark:text-slate-200">
                    Điểm phù hợp: {sampleResult.analysis_after?.suitability_score ?? sampleResult.suitability_score ?? 100}/100
                    {typeof sampleResult.changes_count === 'number' ? ` · Đã chỉnh ${sampleResult.changes_count} mục` : ''}
                  </div>
                  {sampleResult.recommendations?.length ? (
                    <ul className="mt-1 list-disc space-y-0.5 pl-4 text-slate-600 dark:text-slate-400">
                      {sampleResult.recommendations.slice(0, 3).map((rec, i) => (
                        <li key={i}>{rec}</li>
                      ))}
                    </ul>
                  ) : null}
                </div>
              ) : null}
            </div>
          </CollapsibleSection>
        </div>
      }
      resultPanel={
        outputSession ? (
          <ResultPreviewCard
            title="Văn bản Word đã được chuẩn hóa"
            outputFile={outputSession}
            summaryItems={[
              { label: 'Quy chuẩn', value: preset.toUpperCase() },
              {
                label: 'Đánh số trang',
                value: addPageNumbers ? (preset === 'nd30' ? 'Giữa trên (NĐ30)' : 'Dưới phải Page X / Y') : 'Không đổi',
              },
              { label: 'Sửa bảng OpenXML', value: fixTables ? 'cantSplit + tblHeader' : 'Tắt' },
              ...(lastStyleReport
                ? [
                    {
                      label: 'Văn phong',
                      value: `${lastStyleReport.style_name || writingStyle} (${lastStyleReport.edits_count ?? 0} sửa · ${lastStyleReport.suitability_score ?? 100}/100)`,
                    },
                  ]
                : []),
            ]}
          />
        ) : undefined
      }
    />
  );
}
