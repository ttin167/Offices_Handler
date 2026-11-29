import { ExcelColumnPicker, ExcelSheetPicker } from '../../../components/ui';
import type { UseExcelSchemaResult } from '../../../hooks/useExcelSchema';
import type { PowerToolTab } from './types';

export interface SheetFinalizeState {
  sheetOpsMode: 'merge_all_sheets' | 'split_each_sheet';
  setSheetOpsMode: (v: 'merge_all_sheets' | 'split_each_sheet') => void;
  sheetOpsNames: string;
  setSheetOpsNames: (v: string) => void;
  splitCol: string;
  setSplitCol: (v: string) => void;
  splitSheet: string;
  setSplitSheet: (v: string) => void;
  finBlankRows: boolean;
  setFinBlankRows: (v: boolean) => void;
  finBlankCols: boolean;
  setFinBlankCols: (v: boolean) => void;
  finPasteVals: boolean;
  setFinPasteVals: (v: boolean) => void;
  finStripComments: boolean;
  setFinStripComments: (v: boolean) => void;
  finProtectPwd: string;
  setFinProtectPwd: (v: string) => void;
  finUnprotect: boolean;
  setFinUnprotect: (v: boolean) => void;
  finAllSheets: boolean;
  setFinAllSheets: (v: boolean) => void;
  fileOpenPwd: string;
  setFileOpenPwd: (v: string) => void;
  onUnlockOpenFile?: () => void;
  onLockOpenFile?: () => void;
  lockRunning?: boolean;
}

export function SheetAndFinalizePanels({
  tab,
  schema,
  state,
}: {
  tab: PowerToolTab;
  schema: UseExcelSchemaResult;
  state: SheetFinalizeState;
}) {
  if (tab === 'sheet_ops') {
    return (
      <div className="office-subcard">
        <div>
          <label className="office-label">Thao tác tổ chức Sheet trong Workbook</label>
          <select
            value={state.sheetOpsMode}
            onChange={(e) =>
              state.setSheetOpsMode(e.target.value as 'merge_all_sheets' | 'split_each_sheet')
            }
            className="office-select"
          >
            <option value="merge_all_sheets">
              Gộp các Sheet thành 1 bảng tổng hợp (kèm cột Source_Sheet)
            </option>
            <option value="split_each_sheet">
              Tách mỗi Sheet thành 1 tệp Excel riêng biệt (.ZIP)
            </option>
          </select>
        </div>

        <ExcelSheetPicker
          label="Chọn các Sheet áp dụng (để trống = toàn bộ)"
          value={state.sheetOpsNames}
          onChange={state.setSheetOpsNames}
          sheets={schema.sheets}
          mode="multi"
          placeholder="Tất cả các Sheet trong tệp"
        />
      </div>
    );
  }

  if (tab === 'split_col') {
    const cols = schema.getColumns(state.splitSheet);
    return (
      <div className="office-subcard">
        <ExcelSheetPicker
          label="Sheet nguồn cần tách"
          value={state.splitSheet}
          onChange={state.setSplitSheet}
          sheets={schema.sheets}
        />
        <ExcelColumnPicker
          label="Chọn cột tiêu chí để chia thành nhiều tệp .xlsx (.ZIP)"
          value={state.splitCol}
          onChange={state.setSplitCol}
          columns={cols}
          loading={schema.loading}
          mode="single"
          placeholder="VD: PhongBan hoặc ChiNhanh"
        />
      </div>
    );
  }

  if (tab === 'finalize') {
    return (
      <div className="office-subcard">
        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.finBlankRows}
              onChange={(e) => state.setFinBlankRows(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Xóa dòng trống thừa (Ghost rows)</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.finBlankCols}
              onChange={(e) => state.setFinBlankCols(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Xóa cột trống thừa (Ghost cols)</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.finPasteVals}
              onChange={(e) => state.setFinPasteVals(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Đóng băng công thức sang Giá trị (AST)</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.finStripComments}
              onChange={(e) => state.setFinStripComments(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Xóa toàn bộ Comments / Ghi chú ô</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.finAllSheets}
              onChange={(e) => state.setFinAllSheets(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Áp dụng toàn bộ các Sheet</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.finUnprotect}
              onChange={(e) => state.setFinUnprotect(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Gỡ khóa bảo vệ Sheet (Unprotect)</span>
          </label>
        </div>

        {!state.finUnprotect ? (
          <div>
            <label className="office-label">Mật khẩu khóa bảo vệ Sheet (tùy chọn)</label>
            <input
              type="password"
              value={state.finProtectPwd}
              onChange={(e) => state.setFinProtectPwd(e.target.value)}
              placeholder="Để trống nếu không đặt khóa Sheet"
              className="office-input"
            />
          </div>
        ) : null}

        <div className="rounded-xl border border-emerald-200/80 bg-emerald-50/40 p-3 space-y-2.5 dark:border-emerald-900/60 dark:bg-emerald-950/20">
          <div className="text-[12px] font-semibold text-emerald-900 dark:text-emerald-200">
            Mã hóa / Mở khóa mật khẩu mở tệp (.xlsx / .xlsm / .xlsb)
          </div>
          <input
            type="password"
            value={state.fileOpenPwd}
            onChange={(e) => state.setFileOpenPwd(e.target.value)}
            placeholder="Nhập mật khẩu mở tệp Excel..."
            className="office-input"
          />
          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              disabled={state.lockRunning || !state.fileOpenPwd.trim()}
              onClick={state.onUnlockOpenFile}
              className="rounded-lg border border-emerald-600 bg-white px-3 py-1.5 text-[12px] font-semibold text-emerald-700 transition hover:bg-emerald-50 disabled:opacity-50 dark:bg-slate-900 dark:text-emerald-300"
            >
              Mở khóa tệp (Decrypt)
            </button>
            <button
              type="button"
              disabled={state.lockRunning || !state.fileOpenPwd.trim()}
              onClick={state.onLockOpenFile}
              className="rounded-lg bg-emerald-700 px-3 py-1.5 text-[12px] font-semibold text-white transition hover:bg-emerald-800 disabled:opacity-50"
            >
              Khóa mật khẩu mở tệp (AES Encrypt)
            </button>
          </div>
        </div>
      </div>
    );
  }

  return null;
}
