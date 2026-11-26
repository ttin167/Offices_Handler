import {
  CollapsibleSection,
  ExcelColumnPicker,
  ExcelSheetPicker,
} from '../../../components/ui';
import type { UseExcelSchemaResult } from '../../../hooks/useExcelSchema';
import type { PowerToolTab } from './types';

export interface CleanTransformState {
  trimWhitespace: boolean;
  setTrimWhitespace: (v: boolean) => void;
  normalizeDates: boolean;
  setNormalizeDates: (v: boolean) => void;
  normalizePhonesIds: boolean;
  setNormalizePhonesIds: (v: boolean) => void;
  caseMode: string;
  setCaseMode: (v: string) => void;
  dedupCols: string;
  setDedupCols: (v: string) => void;
  cleanSheet: string;
  setCleanSheet: (v: string) => void;
  unmergeAllSheets: boolean;
  setUnmergeAllSheets: (v: boolean) => void;
  colMode: 'split_vn_fullname' | 'split_delimiter' | 'merge_columns';
  setColMode: (v: 'split_vn_fullname' | 'split_delimiter' | 'merge_columns') => void;
  sourceCols: string;
  setSourceCols: (v: string) => void;
  targetCols: string;
  setTargetCols: (v: string) => void;
  delimiter: string;
  setDelimiter: (v: string) => void;
  joiner: string;
  setJoiner: (v: string) => void;
  newColName: string;
  setNewColName: (v: string) => void;
  vnMode: 'amount_to_vn_words' | 'strip_vietnamese_diacritics' | 'ascii_slug';
  setVnMode: (v: 'amount_to_vn_words' | 'strip_vietnamese_diacritics' | 'ascii_slug') => void;
  vnSourceCol: string;
  setVnSourceCol: (v: string) => void;
  vnTargetCol: string;
  setVnTargetCol: (v: string) => void;
  vnCurrency: string;
  setVnCurrency: (v: string) => void;
}

export function CleanAndTransformPanels({
  tab,
  schema,
  state,
}: {
  tab: PowerToolTab;
  schema: UseExcelSchemaResult;
  state: CleanTransformState;
}) {
  const activeCols = schema.getColumns(state.cleanSheet);

  if (tab === 'power_clean') {
    return (
      <div className="office-subcard">
        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2">
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.trimWhitespace}
              onChange={(e) => state.setTrimWhitespace(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Cắt khoảng trắng thừa</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300">
            <input
              type="checkbox"
              checked={state.normalizeDates}
              onChange={(e) => state.setNormalizeDates(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Chuẩn hóa ngày DD/MM/YYYY</span>
          </label>
          <label className="flex items-center gap-2 text-[12.5px] text-slate-700 dark:text-slate-300 sm:col-span-2">
            <input
              type="checkbox"
              checked={state.normalizePhonesIds}
              onChange={(e) => state.setNormalizePhonesIds(e.target.checked)}
              className="rounded border-slate-300"
            />
            <span>Ép định dạng @ giữ số 0 đầu cho SĐT, CCCD &amp; Mã nhân viên</span>
          </label>
        </div>

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="office-label">Kiểu viết hoa / thường</label>
            <select
              value={state.caseMode}
              onChange={(e) => state.setCaseMode(e.target.value)}
              className="office-select"
            >
              <option value="preserve">Giữ nguyên gốc</option>
              <option value="title">Viết Hoa Chữ Đầu Mỗi Từ</option>
              <option value="upper">CHỮ IN HOA TOÀN BỘ</option>
              <option value="lower">chữ thường toàn bộ</option>
            </select>
          </div>
          <ExcelSheetPicker
            label="Sheet xử lý"
            value={state.cleanSheet}
            onChange={state.setCleanSheet}
            sheets={schema.sheets}
          />
        </div>

        <ExcelColumnPicker
          label="Cột kiểm tra lọc trùng lặp (tùy chọn)"
          value={state.dedupCols}
          onChange={state.setDedupCols}
          columns={activeCols}
          loading={schema.loading}
          mode="multi"
          placeholder="Để trống nếu không xóa dòng trùng"
        />
      </div>
    );
  }

  if (tab === 'unmerge_fill') {
    return (
      <div className="office-subcard">
        <p className="text-[12.5px] leading-relaxed text-slate-600 dark:text-slate-300">
          Tách toàn bộ ô gộp (merged cells) từ báo cáo ERP / MISA / SAP và tự điền giá trị + định dạng xuống từng ô con để lọc AutoFilter hoặc chạy Pivot không bị hụt dòng.
        </p>
        <label className="flex items-center gap-2 text-[12.5px] font-medium text-slate-700 dark:text-slate-200">
          <input
            type="checkbox"
            checked={state.unmergeAllSheets}
            onChange={(e) => state.setUnmergeAllSheets(e.target.checked)}
            className="rounded border-slate-300"
          />
          <span>Áp dụng cho tất cả các Sheet trong sổ tính</span>
        </label>
        {!state.unmergeAllSheets ? (
          <ExcelSheetPicker
            label="Chọn Sheet cần tách ô gộp"
            value={state.cleanSheet}
            onChange={state.setCleanSheet}
            sheets={schema.sheets}
          />
        ) : null}
      </div>
    );
  }

  if (tab === 'transform_cols') {
    return (
      <div className="office-subcard">
        <div>
          <label className="office-label">Chế độ tách / gộp cột</label>
          <select
            value={state.colMode}
            onChange={(e) =>
              state.setColMode(
                e.target.value as 'split_vn_fullname' | 'split_delimiter' | 'merge_columns',
              )
            }
            className="office-select"
          >
            <option value="split_vn_fullname">Tách Họ &amp; Tên đệm + Tên (Chuẩn Tiếng Việt)</option>
            <option value="split_delimiter">Tách 1 cột theo ký tự phân cách</option>
            <option value="merge_columns">Gộp nhiều cột thành 1 cột mới</option>
          </select>
        </div>

        <ExcelColumnPicker
          label={state.colMode === 'merge_columns' ? 'Chọn các cột cần gộp' : 'Chọn cột nguồn'}
          value={state.sourceCols}
          onChange={state.setSourceCols}
          columns={activeCols}
          loading={schema.loading}
          mode={state.colMode === 'merge_columns' ? 'multi' : 'single'}
          placeholder={state.colMode === 'merge_columns' ? 'VD: HoLot, Ten' : 'VD: HoVaTen'}
        />

        <CollapsibleSection title="Tùy chọn nâng cao (Ký tự phân cách & Tên cột đích)">
          <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-3">
            <div>
              <label className="office-label">Dấu tách</label>
              <input
                type="text"
                value={state.delimiter}
                onChange={(e) => state.setDelimiter(e.target.value)}
                placeholder="VD: -"
                className="office-input"
              />
            </div>
            <div>
              <label className="office-label">Dấu nối khi gộp</label>
              <input
                type="text"
                value={state.joiner}
                onChange={(e) => state.setJoiner(e.target.value)}
                placeholder="Khoảng trắng"
                className="office-input"
              />
            </div>
            <div>
              <label className="office-label">Tên cột mới</label>
              <input
                type="text"
                value={state.newColName || state.targetCols}
                onChange={(e) => {
                  state.setNewColName(e.target.value);
                  state.setTargetCols(e.target.value);
                }}
                placeholder="Tự động nếu trống"
                className="office-input"
              />
            </div>
          </div>
        </CollapsibleSection>
      </div>
    );
  }

  if (tab === 'vn_enrich') {
    return (
      <div className="office-subcard">
        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="office-label">Kiểu cột bổ sung</label>
            <select
              value={state.vnMode}
              onChange={(e) =>
                state.setVnMode(
                  e.target.value as
                    | 'amount_to_vn_words'
                    | 'strip_vietnamese_diacritics'
                    | 'ascii_slug',
                )
              }
              className="office-select"
            >
              <option value="amount_to_vn_words">Đọc số tiền bằng chữ tiếng Việt (VNĐ)</option>
              <option value="strip_vietnamese_diacritics">Bỏ dấu tiếng Việt (Nguyen Van A)</option>
              <option value="ascii_slug">Tạo mã ASCII Slug (nguyen_van_a)</option>
            </select>
          </div>
          <ExcelSheetPicker
            label="Sheet áp dụng"
            value={state.cleanSheet}
            onChange={state.setCleanSheet}
            sheets={schema.sheets}
          />
        </div>

        <ExcelColumnPicker
          label="Cột nguồn cần chuyển đổi"
          value={state.vnSourceCol}
          onChange={state.setVnSourceCol}
          columns={activeCols}
          loading={schema.loading}
          mode="single"
          placeholder="VD: SoTien hoặc HoVaTen"
        />

        <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
          <div>
            <label className="office-label">Tên cột kết quả mới (tùy chọn)</label>
            <input
              type="text"
              value={state.vnTargetCol}
              onChange={(e) => state.setVnTargetCol(e.target.value)}
              placeholder="Tự động đặt tên nếu để trống"
              className="office-input"
            />
          </div>
          {state.vnMode === 'amount_to_vn_words' ? (
            <div>
              <label className="office-label">Đơn vị tiền tệ</label>
              <input
                type="text"
                value={state.vnCurrency}
                onChange={(e) => state.setVnCurrency(e.target.value)}
                placeholder="đồng"
                className="office-input"
              />
            </div>
          ) : null}
        </div>
      </div>
    );
  }

  return null;
}
