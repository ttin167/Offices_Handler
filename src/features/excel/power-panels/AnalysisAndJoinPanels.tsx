import {
  CollapsibleSection,
  ExcelColumnPicker,
  ExcelSheetPicker,
  FileDropZone,
  type SelectedFileInfo,
} from '../../../components/ui';
import type { UseExcelSchemaResult } from '../../../hooks/useExcelSchema';
import type { PowerToolTab } from './types';

export interface AnalysisJoinState {
  secondaryFile: SelectedFileInfo | null;
  setSecondaryFile: (f: SelectedFileInfo | null) => void;
  cleanSheet: string;
  setCleanSheet: (v: string) => void;
  unpivotIdCols: string;
  setUnpivotIdCols: (v: string) => void;
  unpivotValCols: string;
  setUnpivotValCols: (v: string) => void;
  unpivotAttrName: string;
  setUnpivotAttrName: (v: string) => void;
  unpivotValueName: string;
  setUnpivotValueName: (v: string) => void;
  unpivotDropEmpty: boolean;
  setUnpivotDropEmpty: (v: boolean) => void;
  groupByCol: string;
  setGroupByCol: (v: string) => void;
  valueCols: string;
  setValueCols: (v: string) => void;
  aggFunc: string;
  setAggFunc: (v: string) => void;
  chartType: string;
  setChartType: (v: string) => void;
  pivotMode: 'formula' | 'native';
  setPivotMode: (v: 'formula' | 'native') => void;
  pivotSourceSheet: string;
  setPivotSourceSheet: (v: string) => void;
  leftKey: string;
  setLeftKey: (v: string) => void;
  rightKey: string;
  setRightKey: (v: string) => void;
  returnCols: string;
  setReturnCols: (v: string) => void;
  leftSheet: string;
  setLeftSheet: (v: string) => void;
  rightSheet: string;
  setRightSheet: (v: string) => void;
  notFoundVal: string;
  setNotFoundVal: (v: string) => void;
  recLeftKey: string;
  setRecLeftKey: (v: string) => void;
  recRightKey: string;
  setRecRightKey: (v: string) => void;
  recLeftAmt: string;
  setRecLeftAmt: (v: string) => void;
  recRightAmt: string;
  setRecRightAmt: (v: string) => void;
  recTolerance: string;
  setRecTolerance: (v: string) => void;
  diffSheets: string;
  setDiffSheets: (v: string) => void;
}

export function AnalysisAndJoinPanels({
  tab,
  leftSchema,
  rightSchema,
  state,
}: {
  tab: PowerToolTab;
  leftSchema: UseExcelSchemaResult;
  rightSchema: UseExcelSchemaResult;
  state: AnalysisJoinState;
}) {
  const effectiveRightSchema = state.secondaryFile ? rightSchema : leftSchema;

  if (tab === 'unpivot') {
    const cols = leftSchema.getColumns(state.cleanSheet);
    return (
      <div className="office-subcard">
        <ExcelColumnPicker
          label="Cột định danh giữ nguyên (ID Columns)"
          value={state.unpivotIdCols}
          onChange={state.setUnpivotIdCols}
          columns={cols}
          loading={leftSchema.loading}
          mode="multi"
          placeholder="VD: MaNV, HoTen"
        />
        <ExcelColumnPicker
          label="Cột cần xoay dọc (để trống = tự lấy các cột còn lại)"
          value={state.unpivotValCols}
          onChange={state.setUnpivotValCols}
          columns={cols}
          loading={leftSchema.loading}
          mode="multi"
          placeholder="VD: T1, T2, T3..."
        />
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="office-label">Tên cột Thuộc tính mới</label>
            <input
              type="text"
              value={state.unpivotAttrName}
              onChange={(e) => state.setUnpivotAttrName(e.target.value)}
              className="office-input"
            />
          </div>
          <div>
            <label className="office-label">Tên cột Giá trị mới</label>
            <input
              type="text"
              value={state.unpivotValueName}
              onChange={(e) => state.setUnpivotValueName(e.target.value)}
              className="office-input"
            />
          </div>
        </div>
        <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
          <input
            type="checkbox"
            checked={state.unpivotDropEmpty}
            onChange={(e) => state.setUnpivotDropEmpty(e.target.checked)}
            className="rounded border-slate-300"
          />
          <span>Bỏ qua các ô không có dữ liệu</span>
        </label>
      </div>
    );
  }

  if (tab === 'pivot_chart') {
    const cols = leftSchema.getColumns(state.pivotSourceSheet);
    return (
      <div className="office-subcard">
        <ExcelSheetPicker
          label="Sheet nguồn tổng hợp"
          value={state.pivotSourceSheet}
          onChange={state.setPivotSourceSheet}
          sheets={leftSchema.sheets}
        />
        <ExcelColumnPicker
          label="Cột phân nhóm (Group By)"
          value={state.groupByCol}
          onChange={state.setGroupByCol}
          columns={cols}
          loading={leftSchema.loading}
          mode="single"
          placeholder="VD: PhongBan"
        />
        <ExcelColumnPicker
          label="Cột số liệu cần tính tổng / trung bình"
          value={state.valueCols}
          onChange={state.setValueCols}
          columns={cols}
          loading={leftSchema.loading}
          mode="multi"
          placeholder="VD: Luong, Thuong"
        />
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="office-label">Hàm tổng hợp</label>
            <select
              value={state.aggFunc}
              onChange={(e) => state.setAggFunc(e.target.value)}
              className="office-select"
            >
              <option value="SUM">Tổng cộng (SUM)</option>
              <option value="AVERAGE">Trung bình (AVERAGE)</option>
              <option value="COUNT">Đếm số lượng (COUNT)</option>
              <option value="MAX">Lớn nhất (MAX)</option>
              <option value="MIN">Nhỏ nhất (MIN)</option>
            </select>
          </div>
          <div>
            <label className="office-label">Loại biểu đồ nhúng</label>
            <select
              value={state.chartType}
              onChange={(e) => state.setChartType(e.target.value)}
              className="office-select"
            >
              <option value="bar">Biểu đồ Cột (Bar Chart)</option>
              <option value="line">Biểu đồ Đường (Line Chart)</option>
              <option value="pie">Biểu đồ Tròn (Pie Chart)</option>
            </select>
          </div>
        </div>
        <div>
          <label className="office-label">Chế độ tạo bảng Pivot</label>
          <select
            value={state.pivotMode}
            onChange={(e) => state.setPivotMode(e.target.value as 'formula' | 'native')}
            className="office-select"
          >
            <option value="formula">Công thức động (SUMIFS / MAXIFS / Chart OpenXML)</option>
            <option value="native">Microsoft Excel Native PivotTable (Tương tác kéo-thả)</option>
          </select>
        </div>
      </div>
    );
  }

  if (tab === 'xlookup_join') {
    const leftCols = leftSchema.getColumns(state.leftSheet);
    const rightCols = effectiveRightSchema.getColumns(state.rightSheet);

    return (
      <div className="office-subcard">
        <FileDropZone
          label="Bảng tra cứu phụ (Để trống nếu tra ở Sheet khác trong cùng tệp)"
          accept=".xlsx,.xlsm,.xls"
          selectedFile={state.secondaryFile}
          onFileSelected={state.setSecondaryFile}
          onClear={() => state.setSecondaryFile(null)}
          sourceLabel="XLOOKUP Right"
        />

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <ExcelSheetPicker
            label="Sheet bảng chính"
            value={state.leftSheet}
            onChange={state.setLeftSheet}
            sheets={leftSchema.sheets}
          />
          <ExcelSheetPicker
            label="Sheet bảng tra cứu"
            value={state.rightSheet}
            onChange={state.setRightSheet}
            sheets={effectiveRightSchema.sheets}
          />
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <ExcelColumnPicker
            label="Cột khóa bảng chính"
            value={state.leftKey}
            onChange={state.setLeftKey}
            columns={leftCols}
            loading={leftSchema.loading}
            mode="single"
          />
          <ExcelColumnPicker
            label="Cột khóa bảng tra cứu"
            value={state.rightKey}
            onChange={state.setRightKey}
            columns={rightCols}
            loading={effectiveRightSchema.loading}
            mode="single"
            placeholder="Mặc định giống khóa chính"
          />
        </div>

        <ExcelColumnPicker
          label="Các cột cần lấy về bảng chính"
          value={state.returnCols}
          onChange={state.setReturnCols}
          columns={rightCols}
          loading={effectiveRightSchema.loading}
          mode="multi"
          placeholder="VD: HoTen, PhongBan, Luong"
        />

        <CollapsibleSection title="Giá trị mặc định khi không tìm thấy">
          <input
            type="text"
            value={state.notFoundVal}
            onChange={(e) => state.setNotFoundVal(e.target.value)}
            placeholder="VD: N/A hoặc 0"
            className="office-input"
          />
        </CollapsibleSection>
      </div>
    );
  }

  if (tab === 'reconcile') {
    const leftCols = leftSchema.getColumns();
    const rightCols = effectiveRightSchema.getColumns();

    return (
      <div className="office-subcard">
        <FileDropZone
          label="Bảng đối chiếu Phải (VD: Sao kê ngân hàng / Sổ công nợ đối tác)"
          accept=".xlsx,.xlsm,.xls"
          selectedFile={state.secondaryFile}
          onFileSelected={state.setSecondaryFile}
          onClear={() => state.setSecondaryFile(null)}
          sourceLabel="Đối soát Phải"
        />

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <ExcelColumnPicker
            label="Cột Khóa bảng Trái"
            value={state.recLeftKey}
            onChange={state.setRecLeftKey}
            columns={leftCols}
            loading={leftSchema.loading}
            mode="single"
            placeholder="VD: SoHoaDon, MaNV"
          />
          <ExcelColumnPicker
            label="Cột Khóa bảng Phải"
            value={state.recRightKey}
            onChange={state.setRecRightKey}
            columns={rightCols}
            loading={effectiveRightSchema.loading}
            mode="single"
            placeholder="Để trống nếu trùng tên"
          />
          <ExcelColumnPicker
            label="Cột Số tiền Trái (tùy chọn)"
            value={state.recLeftAmt}
            onChange={state.setRecLeftAmt}
            columns={leftCols}
            loading={leftSchema.loading}
            mode="single"
            placeholder="VD: SoTien"
          />
          <ExcelColumnPicker
            label="Cột Số tiền Phải (tùy chọn)"
            value={state.recRightAmt}
            onChange={state.setRecRightAmt}
            columns={rightCols}
            loading={effectiveRightSchema.loading}
            mode="single"
            placeholder="Giống cột Trái"
          />
        </div>

        <div>
          <label className="office-label">Dung sai chênh lệch số tiền cho phép</label>
          <input
            type="text"
            value={state.recTolerance}
            onChange={(e) => state.setRecTolerance(e.target.value)}
            placeholder="0.01"
            className="office-input"
          />
        </div>
      </div>
    );
  }

  if (tab === 'diff') {
    return (
      <div className="office-subcard">
        <FileDropZone
          label="Tệp Excel mới cần đối chiếu (Phiên bản 2)"
          accept=".xlsx,.xlsm,.xls"
          selectedFile={state.secondaryFile}
          onFileSelected={state.setSecondaryFile}
          onClear={() => state.setSecondaryFile(null)}
          sourceLabel="Excel Diff V2"
        />
        <ExcelSheetPicker
          label="Giới hạn các Sheet đối chiếu (để trống = đối chiếu toàn bộ)"
          value={state.diffSheets}
          onChange={state.setDiffSheets}
          sheets={leftSchema.sheets}
          mode="multi"
          placeholder="Tất cả các Sheet chung"
        />
      </div>
    );
  }

  return null;
}
