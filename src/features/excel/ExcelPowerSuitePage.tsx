import React, { useEffect, useState } from 'react';
import {
  BarChart3,
  Columns,
  FileCheck2,
  GitCompare,
  Languages,
  Layers,
  Link2,
  Play,
  Scale,
  Split,
  TableProperties,
  Ungroup,
  Wand2,
} from 'lucide-react';
import { SplitWorkspace } from '../../components/layout/SplitWorkspace';
import {
  Badge,
  Button,
  FileDropZone,
  ResultPreviewCard,
  sessionFileToSelected,
  type SelectedFileInfo,
} from '../../components/ui';
import { useWorkspace } from '../../context/WorkspaceContext';
import { useSessionFiles } from '../../context/SessionFilesContext';
import { useToast } from '../../context/ToastContext';
import { useExcelSchema } from '../../hooks/useExcelSchema';
import { apiPost, buildDownloadUrl, buildPreviewUrl } from '../../services/api';
import type { SessionFile } from '../../types/workspace';
import { CleanAndTransformPanels } from './power-panels/CleanAndTransformPanels';
import { AnalysisAndJoinPanels } from './power-panels/AnalysisAndJoinPanels';
import { SheetAndFinalizePanels } from './power-panels/SheetAndFinalizePanels';
import { EXCEL_ACTION_LABELS, type ExcelGroupId, type PowerToolTab } from './power-panels/types';

interface ToolItem {
  id: PowerToolTab;
  label: string;
  group: ExcelGroupId;
  icon: React.ReactNode;
}

const EXCEL_GROUPS: Array<{ id: ExcelGroupId; label: string }> = [
  { id: 'clean_standardize', label: '1. Làm sạch & Chuẩn hóa' },
  { id: 'analyze_reconcile', label: '2. Phân tích & Đối soát' },
  { id: 'sheet_finalize', label: '3. Quản lý Sheet & Chốt sổ' },
];

const EXCEL_TOOLS: ToolItem[] = [
  { id: 'power_clean', label: 'Làm sạch VN', group: 'clean_standardize', icon: <Wand2 className="h-3.5 w-3.5" /> },
  { id: 'unmerge_fill', label: 'Unmerge & Fill', group: 'clean_standardize', icon: <Ungroup className="h-3.5 w-3.5" /> },
  { id: 'transform_cols', label: 'Tách / Gộp cột', group: 'clean_standardize', icon: <Columns className="h-3.5 w-3.5" /> },
  { id: 'vn_enrich', label: 'Tiền chữ / Bỏ dấu', group: 'clean_standardize', icon: <Languages className="h-3.5 w-3.5" /> },
  { id: 'unpivot', label: 'Unpivot dọc', group: 'analyze_reconcile', icon: <TableProperties className="h-3.5 w-3.5" /> },
  { id: 'pivot_chart', label: 'Pivot & Biểu đồ', group: 'analyze_reconcile', icon: <BarChart3 className="h-3.5 w-3.5" /> },
  { id: 'xlookup_join', label: 'Nối XLOOKUP', group: 'analyze_reconcile', icon: <Link2 className="h-3.5 w-3.5" /> },
  { id: 'reconcile', label: 'Đối soát Key', group: 'analyze_reconcile', icon: <Scale className="h-3.5 w-3.5" /> },
  { id: 'diff', label: 'So sánh ô', group: 'analyze_reconcile', icon: <GitCompare className="h-3.5 w-3.5" /> },
  { id: 'sheet_ops', label: 'Gộp / Tách Sheet', group: 'sheet_finalize', icon: <Layers className="h-3.5 w-3.5" /> },
  { id: 'split_col', label: 'Tách Cột (.ZIP)', group: 'sheet_finalize', icon: <Split className="h-3.5 w-3.5" /> },
  { id: 'finalize', label: 'Dọn rác & Chốt', group: 'sheet_finalize', icon: <FileCheck2 className="h-3.5 w-3.5" /> },
];

interface XlsxActionResponse {
  success?: boolean;
  filename?: string;
  download_url?: string;
  output_path?: string;
  stats?: Record<string, unknown>;
  summary?: Record<string, unknown>;
}

export function ExcelPowerSuitePage() {
  const { consumeHandoffFile } = useWorkspace();
  const { addSessionFile } = useSessionFiles();
  const toast = useToast();

  const [group, setGroup] = useState<ExcelGroupId>('clean_standardize');
  const [tab, setTab] = useState<PowerToolTab>('power_clean');
  const [primaryFile, setPrimaryFile] = useState<SelectedFileInfo | null>(null);
  const [secondaryFile, setSecondaryFile] = useState<SelectedFileInfo | null>(null);

  const leftSchema = useExcelSchema(primaryFile?.filePath);
  const rightSchema = useExcelSchema(secondaryFile?.filePath);

  // Clean & Transform states
  const [trimWhitespace, setTrimWhitespace] = useState(true);
  const [normalizeDates, setNormalizeDates] = useState(true);
  const [normalizePhonesIds, setNormalizePhonesIds] = useState(true);
  const [caseMode, setCaseMode] = useState('preserve');
  const [dedupCols, setDedupCols] = useState('');
  const [cleanSheet, setCleanSheet] = useState('');
  const [unmergeAllSheets, setUnmergeAllSheets] = useState(false);

  const [colMode, setColMode] = useState<'split_vn_fullname' | 'split_delimiter' | 'merge_columns'>('split_vn_fullname');
  const [sourceCols, setSourceCols] = useState('HoVaTen');
  const [targetCols, setTargetCols] = useState('');
  const [delimiter, setDelimiter] = useState(' ');
  const [joiner, setJoiner] = useState(' ');
  const [newColName, setNewColName] = useState('');

  const [vnMode, setVnMode] = useState<'amount_to_vn_words' | 'strip_vietnamese_diacritics' | 'ascii_slug'>('amount_to_vn_words');
  const [vnSourceCol, setVnSourceCol] = useState('SoTien');
  const [vnTargetCol, setVnTargetCol] = useState('');
  const [vnCurrency, setVnCurrency] = useState('đồng');

  // Analysis & Join states
  const [unpivotIdCols, setUnpivotIdCols] = useState('');
  const [unpivotValCols, setUnpivotValCols] = useState('');
  const [unpivotAttrName, setUnpivotAttrName] = useState('Thang');
  const [unpivotValueName, setUnpivotValueName] = useState('GiaTri');
  const [unpivotDropEmpty, setUnpivotDropEmpty] = useState(true);

  const [groupByCol, setGroupByCol] = useState('');
  const [valueCols, setValueCols] = useState('');
  const [aggFunc, setAggFunc] = useState('SUM');
  const [chartType, setChartType] = useState('bar');
  const [pivotMode, setPivotMode] = useState<'formula' | 'native'>('formula');
  const [pivotSourceSheet, setPivotSourceSheet] = useState('');

  const [leftKey, setLeftKey] = useState('');
  const [rightKey, setRightKey] = useState('');
  const [returnCols, setReturnCols] = useState('');
  const [leftSheet, setLeftSheet] = useState('');
  const [rightSheet, setRightSheet] = useState('');
  const [notFoundVal, setNotFoundVal] = useState('N/A');

  const [recLeftKey, setRecLeftKey] = useState('');
  const [recRightKey, setRecRightKey] = useState('');
  const [recLeftAmt, setRecLeftAmt] = useState('');
  const [recRightAmt, setRecRightAmt] = useState('');
  const [recTolerance, setRecTolerance] = useState('0.01');
  const [diffSheets, setDiffSheets] = useState('');

  // Sheet & Finalize states
  const [sheetOpsMode, setSheetOpsMode] = useState<'merge_all_sheets' | 'split_each_sheet'>('merge_all_sheets');
  const [sheetOpsNames, setSheetOpsNames] = useState('');
  const [splitCol, setSplitCol] = useState('');
  const [splitSheet, setSplitSheet] = useState('');

  const [finBlankRows, setFinBlankRows] = useState(true);
  const [finBlankCols, setFinBlankCols] = useState(true);
  const [finPasteVals, setFinPasteVals] = useState(false);
  const [finStripComments, setFinStripComments] = useState(true);
  const [finProtectPwd, setFinProtectPwd] = useState('');
  const [finUnprotect, setFinUnprotect] = useState(false);
  const [finAllSheets, setFinAllSheets] = useState(true);
  const [fileOpenPwd, setFileOpenPwd] = useState('');

  const [running, setRunning] = useState(false);
  const [outputSession, setOutputSession] = useState<SessionFile | null>(null);
  const [lastTitle, setLastTitle] = useState('');
  const [summaryItems, setSummaryItems] = useState<Array<{ label: string; value: string | number }>>([]);

  useEffect(() => {
    const hf = consumeHandoffFile();
    if (hf && ['xlsx', 'xlsm', 'xls', 'xlsb', 'csv'].includes(hf.ext.toLowerCase())) {
      setPrimaryFile(sessionFileToSelected(hf));
    }
  }, [consumeHandoffFile]);

  const selectGroup = (nextGroup: ExcelGroupId) => {
    setGroup(nextGroup);
    const first = EXCEL_TOOLS.find((t) => t.group === nextGroup);
    if (first && !EXCEL_TOOLS.some((t) => t.group === nextGroup && t.id === tab)) {
      setTab(first.id);
    }
  };

  const executePower = async (endpoint: string, payload: Record<string, unknown>, title: string) => {
    setRunning(true);
    try {
      const res = await apiPost<XlsxActionResponse>(endpoint, payload);
      const outName = res.filename || 'result.xlsx';
      const sf = addSessionFile({
        filePath: res.output_path || outName,
        filename: outName,
        previewUrl: buildPreviewUrl(outName),
        downloadUrl: res.download_url || buildDownloadUrl(outName),
        sourceLabel: title,
      });
      setOutputSession(sf);
      setLastTitle(title);
      const statsObj = res.stats || res.summary;
      if (statsObj && typeof statsObj === 'object') {
        setSummaryItems(
          Object.entries(statsObj)
            .slice(0, 6)
            .map(([k, v]) => ({ label: k, value: String(v) })),
        );
      } else {
        setSummaryItems([{ label: 'Tệp xuất ra', value: outName }]);
      }
      toast.success(`${title} thành công`, outName);
    } catch (err) {
      toast.error(`Lỗi ${title}`, err instanceof Error ? err.message : String(err));
    } finally {
      setRunning(false);
    }
  };

  const handleRun = () => {
    if (!primaryFile) {
      toast.warning('Chưa có tệp Excel nguồn', 'Vui lòng tải lên tệp .xlsx để xử lý.');
      return;
    }

    switch (tab) {
      case 'power_clean':
        void executePower(
          '/api/xlsx/power-clean',
          {
            file_path: primaryFile.filePath,
            sheet_name: cleanSheet.trim() || undefined,
            dedup_columns: dedupCols.trim() || undefined,
            normalize_dates: normalizeDates,
            normalize_phones_and_ids: normalizePhonesIds,
            trim_whitespace: trimWhitespace,
            case_mode: caseMode,
          },
          'Chuẩn hóa dữ liệu Excel',
        );
        break;
      case 'unmerge_fill':
        void executePower(
          '/api/xlsx/unmerge-fill',
          {
            file_path: primaryFile.filePath,
            sheet_name: cleanSheet.trim() || undefined,
            all_sheets: unmergeAllSheets,
          },
          'Tách ô gộp & Điền lặp (Unmerge & Fill Down)',
        );
        break;
      case 'transform_cols':
        if (!sourceCols.trim()) {
          toast.warning('Thiếu tên cột nguồn');
          return;
        }
        void executePower(
          '/api/xlsx/transform-columns',
          {
            file_path: primaryFile.filePath,
            mode: colMode,
            source_columns: sourceCols.trim(),
            target_columns: targetCols.trim() || undefined,
            delimiter,
            joiner,
            new_column_name: newColName.trim() || undefined,
          },
          'Tách / Gộp cột Excel',
        );
        break;
      case 'vn_enrich':
        if (!vnSourceCol.trim()) {
          toast.warning('Thiếu cột nguồn xử lý tiếng Việt');
          return;
        }
        void executePower(
          '/api/xlsx/vn-enrich',
          {
            file_path: primaryFile.filePath,
            mode: vnMode,
            source_column: vnSourceCol.trim(),
            target_column: vnTargetCol.trim() || undefined,
            currency: vnCurrency.trim() || 'đồng',
            sheet_name: cleanSheet.trim() || undefined,
          },
          vnMode === 'amount_to_vn_words' ? 'Bổ sung cột Đọc tiền bằng chữ VNĐ' : 'Bổ sung cột Bỏ dấu / Slug',
        );
        break;
      case 'unpivot':
        if (!unpivotIdCols.trim()) {
          toast.warning('Thiếu cột định danh giữ nguyên (ID Columns)');
          return;
        }
        void executePower(
          '/api/xlsx/unpivot',
          {
            file_path: primaryFile.filePath,
            id_columns: unpivotIdCols.trim(),
            value_columns: unpivotValCols.trim() || undefined,
            attribute_name: unpivotAttrName.trim() || 'ThuocTinh',
            value_name: unpivotValueName.trim() || 'GiaTri',
            drop_empty: unpivotDropEmpty,
            sheet_name: cleanSheet.trim() || undefined,
          },
          'Xoay bảng ngang thành bảng dọc (Unpivot)',
        );
        break;
      case 'pivot_chart':
        if (!groupByCol.trim()) {
          toast.warning('Thiếu cột phân nhóm Pivot');
          return;
        }
        void executePower(
          '/api/xlsx/pivot-chart',
          {
            file_path: primaryFile.filePath,
            group_by_col: groupByCol.trim(),
            value_cols: valueCols.trim() || undefined,
            agg_func: aggFunc,
            chart_type: chartType,
            pivot_mode: pivotMode,
            source_sheet: pivotSourceSheet.trim() || undefined,
          },
          'Tạo Pivot & Biểu đồ Excel',
        );
        break;
      case 'xlookup_join':
        if (!leftKey.trim() || !returnCols.trim()) {
          toast.warning('Thiếu cột khóa hoặc cột cần lấy');
          return;
        }
        void executePower(
          '/api/xlsx/xlookup-join',
          {
            left_path: primaryFile.filePath,
            right_path: secondaryFile?.filePath || undefined,
            left_key: leftKey.trim(),
            right_key: rightKey.trim() || leftKey.trim(),
            return_cols: returnCols.trim(),
            left_sheet: leftSheet.trim() || undefined,
            right_sheet: rightSheet.trim() || undefined,
            not_found_value: notFoundVal,
          },
          'Nối bảng XLOOKUP Join',
        );
        break;
      case 'reconcile':
        if (!recLeftKey.trim()) {
          toast.warning('Thiếu tên cột khóa đối soát');
          return;
        }
        void executePower(
          '/api/xlsx/reconcile',
          {
            left_path: primaryFile.filePath,
            right_path: secondaryFile?.filePath || primaryFile.filePath,
            left_key: recLeftKey.trim(),
            right_key: recRightKey.trim() || undefined,
            left_amount_col: recLeftAmt.trim() || undefined,
            right_amount_col: recRightAmt.trim() || undefined,
            tolerance: Number(recTolerance) || 0.01,
          },
          'Đối soát 2 bảng theo Key',
        );
        break;
      case 'diff':
        if (!secondaryFile) {
          toast.warning('Cần chọn thêm Tệp Excel phiên bản V2 để đối chiếu');
          return;
        }
        void executePower(
          '/api/xlsx/diff',
          {
            v1_path: primaryFile.filePath,
            v2_path: secondaryFile.filePath,
            sheets: diffSheets.trim() || undefined,
          },
          'Đối chiếu Excel Visual Diff',
        );
        break;
      case 'sheet_ops':
        void executePower(
          '/api/xlsx/sheet-ops',
          {
            file_path: primaryFile.filePath,
            mode: sheetOpsMode,
            sheet_names: sheetOpsNames.trim() || undefined,
          },
          sheetOpsMode === 'split_each_sheet' ? 'Tách từng Sheet (.ZIP)' : 'Gộp tất cả Sheet',
        );
        break;
      case 'split_col':
        if (!splitCol.trim()) {
          toast.warning('Thiếu tên cột dùng để tách file');
          return;
        }
        void executePower(
          '/api/xlsx/split-by-column',
          {
            file_path: primaryFile.filePath,
            split_col: splitCol.trim(),
            sheet_name: splitSheet.trim() || undefined,
          },
          'Tách Workbook theo cột (.ZIP)',
        );
        break;
      case 'finalize':
        void executePower(
          '/api/xlsx/finalize',
          {
            file_path: primaryFile.filePath,
            remove_blank_rows: finBlankRows,
            remove_blank_cols: finBlankCols,
            paste_values: finPasteVals,
            strip_comments: finStripComments,
            protect_password: finUnprotect ? undefined : finProtectPwd.trim() || undefined,
            unprotect: finUnprotect,
            all_sheets: finAllSheets,
          },
          'Dọn rác & Chốt bảng tính Excel',
        );
        break;
    }
  };

  const sourcePreviewTarget = primaryFile
    ? {
        filePath: primaryFile.filePath,
        filename: primaryFile.filename,
        ext: primaryFile.ext,
        previewUrl: primaryFile.previewUrl,
        downloadUrl: primaryFile.downloadUrl,
      }
    : null;

  const previewTarget = outputSession
    ? {
        filePath: outputSession.filePath,
        filename: outputSession.filename,
        ext: outputSession.ext,
        previewUrl: outputSession.previewUrl,
        downloadUrl: outputSession.downloadUrl,
      }
    : sourcePreviewTarget;

  const groupTools = EXCEL_TOOLS.filter((t) => t.group === group);

  const topToolbar = (
    <div className="flex flex-col gap-2.5 rounded-2xl border border-slate-200/90 bg-white p-3 shadow-subtle dark:border-slate-800 dark:bg-slate-900">
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-100 pb-2 dark:border-slate-800">
        <div className="inline-flex flex-wrap items-center gap-1 rounded-xl bg-slate-100/90 p-1 dark:bg-slate-950">
          {EXCEL_GROUPS.map((g) => {
            const active = group === g.id;
            return (
              <button
                key={g.id}
                type="button"
                onClick={() => selectGroup(g.id)}
                className={`rounded-lg px-3 py-1.5 text-xs font-semibold transition-all ${
                  active
                    ? 'bg-white text-emerald-700 shadow-subtle dark:bg-slate-800 dark:text-emerald-300'
                    : 'text-slate-600 hover:text-slate-900 dark:text-slate-400 dark:hover:text-slate-200'
                }`}
              >
                {g.label}
              </button>
            );
          })}
        </div>
        {leftSchema.sheets.length > 0 ? (
          <span className="text-[11.5px] font-medium text-emerald-700 dark:text-emerald-400">
            Đã nhận diện {leftSchema.sheets.length} Sheet · {leftSchema.getColumns().length} cột tiêu đề
          </span>
        ) : null}
      </div>

      <div className="flex flex-wrap items-center gap-1.5">
        {groupTools.map((t) => {
          const active = tab === t.id;
          return (
            <button
              key={t.id}
              type="button"
              onClick={() => setTab(t.id)}
              className={`inline-flex items-center gap-1.5 rounded-xl border px-3 py-1.5 text-[12.5px] font-medium transition-all ${
                active
                  ? 'border-emerald-600 bg-emerald-600 text-white shadow-subtle'
                  : 'border-slate-200/80 bg-slate-50/70 text-slate-700 hover:border-emerald-300 hover:bg-emerald-50/60 hover:text-emerald-800 dark:border-slate-800 dark:bg-slate-950/60 dark:text-slate-300 dark:hover:border-emerald-800'
              }`}
            >
              {t.icon}
              <span>{t.label}</span>
            </button>
          );
        })}
      </div>
    </div>
  );

  const leftPanel = (
    <div className="space-y-4">
      <FileDropZone
        label={
          tab === 'diff'
            ? 'Tệp Excel gốc (Phiên bản 1)'
            : tab === 'xlookup_join' || tab === 'reconcile'
              ? 'Bảng tính chính (Bảng Trái)'
              : 'Tệp Excel nguồn (.xlsx / .xls / .xlsm / .xlsb)'
        }
        accept=".xlsx,.xlsm,.xls,.xlsb"
        selectedFile={primaryFile}
        onFileSelected={(f) => {
          setPrimaryFile(f);
          setOutputSession(null);
        }}
        onClear={() => setPrimaryFile(null)}
        sourceLabel="Excel Power"
      />

      <CleanAndTransformPanels
        tab={tab}
        schema={leftSchema}
        state={{
          trimWhitespace,
          setTrimWhitespace,
          normalizeDates,
          setNormalizeDates,
          normalizePhonesIds,
          setNormalizePhonesIds,
          caseMode,
          setCaseMode,
          dedupCols,
          setDedupCols,
          cleanSheet,
          setCleanSheet,
          unmergeAllSheets,
          setUnmergeAllSheets,
          colMode,
          setColMode,
          sourceCols,
          setSourceCols,
          targetCols,
          setTargetCols,
          delimiter,
          setDelimiter,
          joiner,
          setJoiner,
          newColName,
          setNewColName,
          vnMode,
          setVnMode,
          vnSourceCol,
          setVnSourceCol,
          vnTargetCol,
          setVnTargetCol,
          vnCurrency,
          setVnCurrency,
        }}
      />

      <AnalysisAndJoinPanels
        tab={tab}
        leftSchema={leftSchema}
        rightSchema={rightSchema}
        state={{
          secondaryFile,
          setSecondaryFile,
          cleanSheet,
          setCleanSheet,
          unpivotIdCols,
          setUnpivotIdCols,
          unpivotValCols,
          setUnpivotValCols,
          unpivotAttrName,
          setUnpivotAttrName,
          unpivotValueName,
          setUnpivotValueName,
          unpivotDropEmpty,
          setUnpivotDropEmpty,
          groupByCol,
          setGroupByCol,
          valueCols,
          setValueCols,
          aggFunc,
          setAggFunc,
          chartType,
          setChartType,
          pivotMode,
          setPivotMode,
          pivotSourceSheet,
          setPivotSourceSheet,
          leftKey,
          setLeftKey,
          rightKey,
          setRightKey,
          returnCols,
          setReturnCols,
          leftSheet,
          setLeftSheet,
          rightSheet,
          setRightSheet,
          notFoundVal,
          setNotFoundVal,
          recLeftKey,
          setRecLeftKey,
          recRightKey,
          setRecRightKey,
          recLeftAmt,
          setRecLeftAmt,
          recRightAmt,
          setRecRightAmt,
          recTolerance,
          setRecTolerance,
          diffSheets,
          setDiffSheets,
        }}
      />

      <SheetAndFinalizePanels
        tab={tab}
        schema={leftSchema}
        state={{
          sheetOpsMode,
          setSheetOpsMode,
          sheetOpsNames,
          setSheetOpsNames,
          splitCol,
          setSplitCol,
          splitSheet,
          setSplitSheet,
          finBlankRows,
          setFinBlankRows,
          finBlankCols,
          setFinBlankCols,
          finPasteVals,
          setFinPasteVals,
          finStripComments,
          setFinStripComments,
          finProtectPwd,
          setFinProtectPwd,
          finUnprotect,
          setFinUnprotect,
          finAllSheets,
          setFinAllSheets,
          fileOpenPwd,
          setFileOpenPwd,
          lockRunning: running,
          onUnlockOpenFile: () => {
            if (!primaryFile || !fileOpenPwd.trim()) {
              toast.warning('Thiếu tệp hoặc mật khẩu mở khóa');
              return;
            }
            void executePower(
              '/api/xlsx/unlock',
              { file_path: primaryFile.filePath, password: fileOpenPwd },
              'Mở khóa tệp Excel mã hóa',
            );
          },
          onLockOpenFile: () => {
            if (!primaryFile || !fileOpenPwd.trim()) {
              toast.warning('Thiếu tệp hoặc mật khẩu khóa tệp');
              return;
            }
            void executePower(
              '/api/xlsx/protect-open',
              { file_path: primaryFile.filePath, password: fileOpenPwd },
              'Khóa mật khẩu mở tệp Excel',
            );
          },
        }}
      />
    </div>
  );

  return (
    <SplitWorkspace
      title="Excel Power Suite — 12 Công cụ Kế toán & Dữ liệu"
      subtitle="Tự động nhận diện Sheet & Cột tiêu đề từ tệp thật: Làm sạch, Unmerge, Tách Họ/Tên, Đọc tiền VNĐ, Pivot, XLOOKUP, Đối soát Key & Chốt sổ."
      badgeText="Schema-Aware 12-in-1"
      accent="excel"
      topToolbar={topToolbar}
      leftPanel={leftPanel}
      stickyFooter={
        <Button
          variant="primary"
          accent="excel"
          loading={running}
          disabled={!primaryFile || (tab === 'diff' && !secondaryFile)}
          icon={<Play className="h-3.5 w-3.5" />}
          onClick={handleRun}
          className="w-full"
        >
          {EXCEL_ACTION_LABELS[tab]}
        </Button>
      }
      resultPanel={
        outputSession ? (
          <ResultPreviewCard
            title={lastTitle || 'Xử lý Excel hoàn tất'}
            outputFile={outputSession}
            summaryItems={summaryItems}
          />
        ) : undefined
      }
      previewTarget={previewTarget}
      compareSourceTarget={sourcePreviewTarget}
      rightHeaderExtra={<Badge tone="green">Giữ nguyên định dạng @</Badge>}
    />
  );
}
