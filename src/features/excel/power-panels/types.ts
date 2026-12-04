export type PowerToolTab =
  | 'power_clean'
  | 'unmerge_fill'
  | 'transform_cols'
  | 'vn_enrich'
  | 'unpivot'
  | 'pivot_chart'
  | 'xlookup_join'
  | 'reconcile'
  | 'diff'
  | 'sheet_ops'
  | 'split_col'
  | 'finalize';

export type ExcelGroupId = 'clean_standardize' | 'analyze_reconcile' | 'sheet_finalize';

export const EXCEL_ACTION_LABELS: Record<PowerToolTab, string> = {
  power_clean: 'Chạy Làm sạch & Chuẩn hóa Dữ liệu',
  unmerge_fill: 'Tách Ô Gộp & Điền Lặp (Unmerge & Fill)',
  transform_cols: 'Thực hiện Tách / Gộp Cột',
  vn_enrich: 'Bổ sung Cột Đọc Tiền VNĐ / Bỏ Dấu',
  unpivot: 'Xoay Bảng Ngang sang Dọc (Unpivot)',
  pivot_chart: 'Tạo Bảng Tổng hợp Pivot & Biểu đồ',
  xlookup_join: 'Nối Bảng Dữ liệu XLOOKUP',
  reconcile: 'Chạy Đối Soát 2 Bảng theo Key',
  diff: 'Đối chiếu Khác biệt Từng Ô (Visual Diff)',
  sheet_ops: 'Thực hiện Gộp / Tách Sheet',
  split_col: 'Tách Workbook theo Cột (.ZIP)',
  finalize: 'Dọn Rác & Chốt Bảng Tính',
};
