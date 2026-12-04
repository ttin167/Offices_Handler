import { useCallback, useEffect, useState } from 'react';
import { AlertTriangle, CheckCircle2, Printer, RefreshCw } from 'lucide-react';
import {
  Badge,
  Button,
  CollapsibleSection,
  FileDropZone,
  Modal,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useToast } from '../../context/ToastContext';
import { apiGet, apiPost, buildDownloadUrl, buildPreviewUrl, getExtension } from '../../services/api';

interface PrinterItem {
  name: string;
  is_default?: boolean;
  is_virtual?: boolean;
  port?: string;
  status?: string;
  message?: string;
  c_jobs?: number;
  hardware_warning?: string | null;
}

interface PrintersResponse {
  success: boolean;
  default_printer?: string;
  printers?: Array<PrinterItem | string>;
}

interface PrinterStatusResponse {
  success?: boolean;
  printer: string;
  status: string;
  message?: string;
  is_virtual?: boolean;
  port?: string;
  c_jobs?: number;
  hardware_warning?: string | null;
  supports_duplex?: boolean;
}

interface PrintJobResponse {
  success: boolean;
  job_id?: string;
  printer?: string;
  mode?: string;
  status?: string;
  spooled_file?: string;
  hardware_warning?: string | null;
  printer_status?: string;
}

export function PrintStudioModal() {
  const { printModalOpen, closePrintModal, printTargetFile } = useWorkspace();
  const toast = useToast();

  const [selectedFile, setSelectedFile] = useState<SelectedFileInfo | null>(null);
  const [printers, setPrinters] = useState<PrinterItem[]>([]);
  const [printerName, setPrinterName] = useState('');
  const [printerStatus, setPrinterStatus] = useState<PrinterStatusResponse | null>(null);
  const [printerStatusMsg, setPrinterStatusMsg] = useState('');
  const [loadingPrinters, setLoadingPrinters] = useState(false);
  const [allowOffline, setAllowOffline] = useState(false);
  const [submitError, setSubmitError] = useState('');

  const [copies, setCopies] = useState(1);
  const [pageRange, setPageRange] = useState('');
  const [pageSize, setPageSize] = useState('a4');
  const [duplex, setDuplex] = useState('none');
  const [scaling, setScaling] = useState('fit');
  const [nUp, setNUp] = useState(1);
  const [grayscale, setGrayscale] = useState(false);
  const [booklet, setBooklet] = useState(false);
  const [creepCompensation, setCreepCompensation] = useState(true);
  const [paperThicknessPt, setPaperThicknessPt] = useState(0.28);
  const [watermark, setWatermark] = useState('');
  const [printing, setPrinting] = useState(false);

  const loadPrinters = useCallback(async () => {
    setLoadingPrinters(true);
    try {
      const res = await apiGet<PrintersResponse>('/api/print/printers');
      const normalized: PrinterItem[] = (res.printers || []).map((p) =>
        typeof p === 'string'
          ? { name: p, is_default: p === res.default_printer }
          : p,
      );
      setPrinters(normalized);
      const def = res.default_printer || normalized[0]?.name || '';
      setPrinterName((prev) => prev || def);
    } catch (err) {
      toast.error('Không tải được danh sách máy in', err instanceof Error ? err.message : String(err));
    } finally {
      setLoadingPrinters(false);
    }
  }, [toast]);

  const queryPrinterStatus = useCallback(async (targetPrinter: string) => {
    if (!targetPrinter) return;
    try {
      const res = await apiGet<PrinterStatusResponse>(
        `/api/print/status?printer=${encodeURIComponent(targetPrinter)}`,
      );
      setPrinterStatus(res);
      const queueCount = res.c_jobs ?? 0;
      const baseText = res.message || res.status || 'Sẵn sàng';
      const portText = res.port ? ` · Cổng: ${res.port}` : '';
      setPrinterStatusMsg(`${baseText}${portText} · Hàng đợi: ${queueCount} lệnh`);
    } catch (err) {
      setPrinterStatus(null);
      setPrinterStatusMsg(err instanceof Error ? err.message : 'Không kiểm tra được trạng thái');
    }
  }, []);

  useEffect(() => {
    if (!printModalOpen) return;
    setSubmitError('');
    setAllowOffline(false);
    loadPrinters();
    if (printTargetFile) {
      const ext = getExtension(printTargetFile.filename);
      setSelectedFile(
        sessionFileToSelected({
          id: `print-${Date.now()}`,
          filePath: printTargetFile.filePath,
          filename: printTargetFile.filename,
          ext,
          previewUrl: buildPreviewUrl(printTargetFile.filename),
          downloadUrl: buildDownloadUrl(printTargetFile.filename),
          sourceLabel: 'In ấn',
          addedAt: Date.now(),
        }),
      );
    }
  }, [printModalOpen, printTargetFile, loadPrinters]);

  useEffect(() => {
    if (!printModalOpen || !printerName) return;
    void queryPrinterStatus(printerName);
  }, [printModalOpen, printerName, queryPrinterStatus]);

  const checkPrinterStatus = async () => {
    if (!printerName) return;
    await queryPrinterStatus(printerName);
  };

  const handlePrint = async () => {
    if (!selectedFile) {
      toast.warning('Chưa chọn tệp tài liệu để in');
      return;
    }
    setPrinting(true);
    setSubmitError('');
    try {
      const res = await apiPost<PrintJobResponse>('/api/print/job', {
        file_path: selectedFile.filePath,
        printer_name: printerName || undefined,
        copies,
        page_range: pageRange.trim() || undefined,
        page_size: pageSize,
        duplex: duplex === 'none' ? undefined : duplex,
        scaling,
        n_up: nUp,
        grayscale,
        vector_grayscale: true,
        booklet,
        creep_compensation: booklet ? creepCompensation : false,
        paper_thickness_pt: booklet ? paperThicknessPt : undefined,
        watermark: watermark.trim() || undefined,
        allow_offline: allowOffline,
      });
      if (res.mode === 'VIRTUAL_SPOOL' || res.mode === 'VIRTUAL_SPOOL_FALLBACK') {
        toast.warning(
          'Đã xuất vào bộ đệm in PDF (chưa in ra giấy)',
          res.hardware_warning || res.spooled_file || res.printer,
        );
      } else if (res.hardware_warning) {
        toast.warning('Đã xếp hàng lệnh in kèm cảnh báo', res.hardware_warning);
      } else {
        toast.success('Đã gửi lệnh in tới máy in hệ thống', `${selectedFile.filename} (${copies} bản)`);
      }
      closePrintModal();
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      setSubmitError(msg);
      toast.error('Lỗi gửi lệnh in', msg);
    } finally {
      setPrinting(false);
    }
  };

  const hasPrinterIssue =
    printerStatus !== null &&
    ((!printerStatus.is_virtual && printerStatus.status !== 'READY') || Boolean(printerStatus.hardware_warning));

  return (
    <Modal
      open={printModalOpen}
      onClose={closePrintModal}
      title="Trung Tâm In Ấn Văn Phòng"
      subtitle="Hỗ trợ in im lặng chuẩn khổ A4, in 2 mặt (Duplex), đen trắng sắc nét /DeviceGray & dồn trang N-Up."
      size="lg"
    >
      <div className="space-y-4">
        <FileDropZone
          label="Tài liệu cần in (.pdf, .docx, .xlsx, ảnh)"
          accept=".pdf,.docx,.xlsx,.png,.jpg,.jpeg"
          selectedFile={selectedFile}
          onFileSelected={setSelectedFile}
          onClear={() => setSelectedFile(null)}
          sourceLabel="In ấn"
        />

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <div className="mb-1 flex items-center justify-between">
              <label className="text-xs font-medium text-slate-700 dark:text-slate-300">Máy in hệ thống</label>
              <button
                type="button"
                onClick={loadPrinters}
                className="inline-flex items-center gap-1 text-[11px] text-indigo-600 hover:underline dark:text-indigo-400"
              >
                <RefreshCw className={`h-3 w-3 ${loadingPrinters ? 'animate-spin' : ''}`} />
                <span>Làm mới</span>
              </button>
            </div>
            <select
              value={printerName}
              onChange={(e) => {
                setPrinterName(e.target.value);
                setPrinterStatus(null);
                setPrinterStatusMsg('');
                setSubmitError('');
              }}
              className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
            >
              {printers.length === 0 ? (
                <option value="">Máy in mặc định Windows</option>
              ) : (
                printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.name}
                    {p.is_default ? ' (Mặc định)' : ''}
                    {p.status && p.status !== 'READY' ? ` [${p.status}]` : ''}
                  </option>
                ))
              )}
            </select>
            {printerStatusMsg ? (
              <p
                className={`mt-1 text-[11px] ${hasPrinterIssue ? 'font-medium text-amber-600 dark:text-amber-400' : 'text-slate-500'
                  }`}
              >
                {printerStatusMsg}
              </p>
            ) : null}
          </div>

          <div className="grid grid-cols-2 gap-2">
            <div>
              <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">Số bản sao</label>
              <input
                type="number"
                min={1}
                max={999}
                value={copies}
                onChange={(e) => setCopies(Math.max(1, Number(e.target.value)))}
                className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
              />
            </div>
            <div>
              <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">Khổ giấy</label>
              <select
                value={pageSize}
                onChange={(e) => setPageSize(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
              >
                <option value="a4">A4 (Tiêu chuẩn VN)</option>
                <option value="a3">A3 (Bản vẽ / Bảng rộng)</option>
                <option value="letter">Letter</option>
              </select>
            </div>
          </div>
        </div>

        {printerStatus ? (
          <div
            className={`rounded-lg border px-3 py-2 text-xs ${hasPrinterIssue
                ? 'border-amber-200 bg-amber-50/80 text-amber-900 dark:border-amber-900/60 dark:bg-amber-950/30 dark:text-amber-200'
                : 'border-emerald-200 bg-emerald-50/60 text-emerald-800 dark:border-emerald-900/50 dark:bg-emerald-950/20 dark:text-emerald-300'
              }`}
          >
            <div className="flex items-start gap-2">
              {hasPrinterIssue ? (
                <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-600 dark:text-amber-400" />
              ) : (
                <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-600 dark:text-emerald-400" />
              )}
              <div className="min-w-0 flex-1 space-y-1">
                <div className="flex flex-wrap items-center gap-2 font-medium">
                  <span>{printerStatus.message || printerStatus.status}</span>
                  <Badge tone={hasPrinterIssue ? 'amber' : 'green'}>{printerStatus.status}</Badge>
                  {printerStatus.port ? (
                    <span className="font-mono text-[11px] opacity-80">Cổng: {printerStatus.port}</span>
                  ) : null}
                </div>
                {printerStatus.hardware_warning ? (
                  <p className="text-[11px] leading-relaxed opacity-90">{printerStatus.hardware_warning}</p>
                ) : null}
                {!printerStatus.is_virtual && printerStatus.status !== 'READY' ? (
                  <label className="flex items-center gap-2 pt-0.5 text-[11px] font-medium">
                    <input
                      type="checkbox"
                      checked={allowOffline}
                      onChange={(e) => setAllowOffline(e.target.checked)}
                    />
                    <span>Vẫn đưa vào hàng đợi Windows Spooler khi máy in đang ngoại tuyến</span>
                  </label>
                ) : null}
              </div>
            </div>
          </div>
        ) : null}

        {submitError ? (
          <div className="rounded-lg border border-red-200 bg-red-50/80 px-3 py-2 text-xs text-red-800 dark:border-red-900/60 dark:bg-red-950/30 dark:text-red-200">
            <span className="font-semibold">Không thể gửi lệnh in: </span>
            <span>{submitError}</span>
          </div>
        ) : null}

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">
              In hai mặt (Duplex)
            </label>
            <select
              value={duplex}
              onChange={(e) => setDuplex(e.target.value)}
              className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
            >
              <option value="none">In 1 mặt (Simplex)</option>
              <option value="vertical">In 2 mặt lật cạnh dài (Đóng gáy dọc)</option>
              <option value="horizontal">In 2 mặt lật cạnh ngắn (Ngang)</option>
            </select>
          </div>
          <div>
            <label className="mb-1 block text-xs font-medium text-slate-700 dark:text-slate-300">
              Khoảng trang in (tùy chọn)
            </label>
            <input
              type="text"
              value={pageRange}
              onChange={(e) => setPageRange(e.target.value)}
              placeholder="VD: 1-5, 8 (Để trống = in tất cả)"
              className="w-full rounded-lg border border-slate-200 bg-white px-2.5 py-2 text-xs dark:border-slate-700 dark:bg-slate-950"
            />
          </div>
        </div>

        <CollapsibleSection title="Tùy chọn nâng cao (Tiết kiệm mực, Dồn trang N-Up, Watermark)">
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-3">
            <div>
              <label className="mb-1 block text-[11px] text-slate-500">Tỉ lệ co trang</label>
              <select
                value={scaling}
                onChange={(e) => setScaling(e.target.value)}
                className="w-full rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              >
                <option value="fit">Fit vừa trang in (Khuyên dùng)</option>
                <option value="actual">Đúng kích thước 100%</option>
              </select>
            </div>
            <div>
              <label className="mb-1 block text-[11px] text-slate-500">Số trang / tờ (N-Up)</label>
              <select
                value={nUp}
                onChange={(e) => setNUp(Number(e.target.value))}
                className="w-full rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              >
                <option value={1}>1 trang / mặt</option>
                <option value={2}>2 trang / mặt</option>
                <option value={4}>4 trang / mặt</option>
              </select>
            </div>
            <div>
              <label className="mb-1 block text-[11px] text-slate-500">Đóng chữ mờ khi in</label>
              <input
                type="text"
                value={watermark}
                onChange={(e) => setWatermark(e.target.value)}
                placeholder="VD: BẢN NHÁP"
                className="w-full rounded-lg border border-slate-200 bg-white px-2 py-1.5 text-xs dark:border-slate-700 dark:bg-slate-950"
              />
            </div>
          </div>
          <div className="mt-2.5 space-y-2 border-t border-slate-200 pt-2.5 dark:border-slate-800">
            <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
              <input type="checkbox" checked={grayscale} onChange={(e) => setGrayscale(e.target.checked)} />
              <span>Ép chế độ In Đen Trắng (/DeviceGray) chống nhòe chữ nhỏ</span>
            </label>
            <div className="flex flex-wrap items-center gap-4">
              <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
                <input type="checkbox" checked={booklet} onChange={(e) => setBooklet(e.target.checked)} />
                <span>In đóng quyển (Booklet)</span>
              </label>
              {booklet ? (
                <>
                  <label className="flex items-center gap-2 text-xs text-slate-700 dark:text-slate-300">
                    <input
                      type="checkbox"
                      checked={creepCompensation}
                      onChange={(e) => setCreepCompensation(e.target.checked)}
                    />
                    <span>Bù trượt lề gáy (Creep)</span>
                  </label>
                  <div className="flex items-center gap-1.5 text-xs">
                    <span className="text-[11px] text-slate-500">Độ dày giấy (pt):</span>
                    <input
                      type="number"
                      step={0.02}
                      min={0.1}
                      max={1.5}
                      value={paperThicknessPt}
                      onChange={(e) => setPaperThicknessPt(Math.max(0.1, Number(e.target.value) || 0.28))}
                      className="w-20 rounded border border-slate-200 bg-white px-2 py-1 text-xs dark:border-slate-700 dark:bg-slate-950"
                    />
                  </div>
                </>
              ) : null}
            </div>
          </div>
        </CollapsibleSection>

        <div className="flex flex-wrap items-center justify-between gap-2 pt-2">
          <div className="flex items-center gap-2">
            <Button size="sm" variant="outline" onClick={checkPrinterStatus} disabled={!printerName}>
              Kiểm tra Spooler
            </Button>
            <Badge tone="slate">DEVMODE Guard</Badge>
          </div>
          <div className="flex items-center gap-2">
            <Button variant="ghost" onClick={closePrintModal}>
              Hủy
            </Button>
            <Button
              variant="primary"
              loading={printing}
              disabled={!selectedFile}
              icon={<Printer className="h-4 w-4" />}
              onClick={handlePrint}
            >
              Gửi lệnh in ngay
            </Button>
          </div>
        </div>
      </div>
    </Modal>
  );
}
