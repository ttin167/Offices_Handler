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
      </div>
    );
  }

  return null;
}
